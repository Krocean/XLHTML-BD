"""Tests of scripts/portable_xlsm.py, the builder for a computer without Excel for Windows. They need no
Excel and no browser (the builds here run with --no-browser), so they run on Windows, macOS and Linux.

    python3 tests/test_portable_xlsm.py

What only a real Excel can show (does Excel take the file without a question, do the macros compile, does the
page run) is checked by tests\\run-tests.ps1 on Windows and by the Mac lab (branch mac-lab).
"""
import base64
import hashlib
import importlib.util
import io
import contextlib
import os
import re
import shutil
import struct
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree

ROOT = Path(__file__).resolve().parent.parent
spec = importlib.util.spec_from_file_location('portable_xlsm', ROOT / 'scripts' / 'portable_xlsm.py')
px = importlib.util.module_from_spec(spec)
spec.loader.exec_module(px)
px.load_text('en')

MAIN = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
FIXTURE = ROOT / 'tests' / 'fixtures' / 'cells.xlsx'


def read_compound(data):
    """The streams of a compound file {path: bytes} (enough of MS-CFB to read back what the builder wrote)."""
    assert data[:8] == bytes.fromhex('D0CF11E0A1B11AE1')
    n_fat, dir_at, _sig, cutoff, mini_fat_at, _n_mini_fat, difat_at, n_difat = struct.unpack_from('<IIIIIIII', data, 44)
    assert n_difat == 0 and struct.unpack_from('<HH', data, 30) == (9, 6)

    def sector(i):
        return data[512 + i * 512:1024 + i * 512]

    fat = []
    for i in struct.unpack_from(f'<{n_fat}I', data, 76):
        fat += struct.unpack('<128I', sector(i))

    def chain(start, table, get):
        out = b''
        seen = set()
        while start < 0xFFFFFFFE:
            assert start not in seen
            seen.add(start)
            out += get(start)
            start = table[start]
        return out

    directory = chain(dir_at, fat, sector)
    entries = []
    for i in range(0, len(directory), 128):
        e = directory[i:i + 128]
        size = struct.unpack_from('<H', e, 64)[0]
        kind, colour = e[66], e[67]
        left, right, child = struct.unpack_from('<III', e, 68)
        start, length = struct.unpack_from('<IQ', e, 116)
        entries.append({'name': e[:max(size - 2, 0)].decode('utf-16-le'), 'kind': kind, 'red': colour == 0, 'left': left, 'right': right,
                        'child': child, 'start': start, 'size': length})
    mini = chain(entries[0]['start'], fat, sector)
    mini_fat = []
    if mini_fat_at < 0xFFFFFFFE:
        raw = chain(mini_fat_at, fat, sector)
        mini_fat = list(struct.unpack(f'<{len(raw) // 4}I', raw))
    out = {}

    def walk(i, prefix, names, depth):
        # the names of one storage, in the order of its search tree; returns the number of black entries on
        # the way down (the same on every way, or the tree is not the red-black tree the format asks for)
        if i == 0xFFFFFFFF:
            return 1
        e = entries[i]
        black_left = walk(e['left'], prefix, names, depth + 1)
        names.append(e['name'])
        if e['kind'] == 2:
            if e['size'] < cutoff:
                body = chain(e['start'], mini_fat, lambda k: mini[k * 64:k * 64 + 64]) if e['size'] else b''
            else:
                body = chain(e['start'], fat, sector)
            out[prefix + e['name']] = body[:e['size']]
        else:
            inner = []
            walk(e['child'], prefix + e['name'] + '/', inner, 0)
            keys = [(len(n), n.upper()) for n in inner]
            assert keys == sorted(keys), inner
        black_right = walk(e['right'], prefix, names, depth + 1)
        assert black_left == black_right, 'not a red-black tree'
        if e['red']:
            for side in (e['left'], e['right']):
                assert side == 0xFFFFFFFF or not entries[side]['red']
        return black_left + (0 if e['red'] else 1)

    top = []
    assert entries[0]['kind'] == 5 and not entries[0]['red']
    walk(entries[0]['child'], '', top, 0)
    return out


def run(*argv):
    """Runs the builder like the command line does; returns (exit code, what it printed)."""
    old, out = sys.argv, io.StringIO()
    sys.argv = ['portable_xlsm.py', *map(str, argv), '--lang', 'en', '--no-browser']
    try:
        with contextlib.redirect_stdout(out):
            code = px.main()
    finally:
        sys.argv = old
    return code, out.getvalue()


def parts(path):
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist()}


def data_rows(p):
    """The rows of the data sheet as lists of texts."""
    book = px.Book(_package(p))
    part = book.sheets[book.sheet_index('xlhtml_data')]['part']
    rows = []
    for row in ElementTree.fromstring(p[part]).iter(MAIN + 'row'):
        cells = {}
        for c in row.iter(MAIN + 'c'):
            col = px.col_number(re.match(r'[A-Z]+', c.get('r')).group(0))
            cells[col] = ''.join(t.text or '' for t in c.iter(MAIN + 't'))
        rows.append([cells.get(i, '') for i in range(1, max(cells) + 1)])
    return rows


def _package(p):
    pack = px.Package()
    pack.parts = dict(p)
    return pack


class Build(unittest.TestCase):
    def setUp(self):
        self.dir = Path(tempfile.mkdtemp(prefix='xlhtml-test-'))
        self.addCleanup(shutil.rmtree, self.dir, True)

    def check_package(self, p):
        for name, data in p.items():
            if name.endswith(('.xml', '.rels')):
                ElementTree.fromstring(data)          # well-formed
        types = p['[Content_Types].xml'].decode()
        self.assertIn('/xl/workbook.xml" ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"', types)
        self.assertIn('/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"', types)
        self.check_macro_project(p)
        self.assertIn('relationships/vbaProject" Target="vbaProject.bin"', p['xl/_rels/workbook.xml.rels'].decode())
        # every part a relationship names is there, and every part has a content type
        pack = _package(p)
        for name in p:
            if name.endswith('.rels'):
                owner = name.replace('_rels/', '').rsplit('.rels', 1)[0]
                for _rid, _kind, target, external in pack.rels(owner):
                    self.assertTrue(external or target in p, f'{name} names {target}')
            ext = name.rsplit('.', 1)[-1]
            self.assertTrue(f'PartName="/{name}"' in types or re.search(f'Extension="{ext}"', types, re.I) or name == '[Content_Types].xml', name)

    def check_macro_project(self, p):
        """The macro project has the code of scripts/vba, and a module for the workbook and for every sheet under
        the code name that part carries - all in plain letters (Excel for Mac reads no others)."""
        streams = read_compound(p['xl/vbaProject.bin'])
        project = streams['PROJECT'].decode('ascii')
        for name in ('modXlHtml.bas', 'modXlWv2.bas', 'clsXlEvents.cls'):
            stem = name.split('.')[0]
            source = px.ovba_decompress(streams['VBA/' + stem]).decode('ascii')
            code = (ROOT / 'scripts' / 'vba' / name).read_bytes().decode('ascii').replace('\r\n', '\n').replace('\n', '\r\n')
            self.assertTrue(source.startswith(f'Attribute VB_Name = "{stem}"\r\n'))
            self.assertTrue(source.endswith(code), name)
            self.assertIn(('Module=' if name.endswith('.bas') else 'Class=') + stem + '\r\n', project)
        book = p['xl/workbook.xml'].decode()
        self.assertEqual(re.findall(r'<workbookPr\b[^>]*\scodeName="([^"]*)"', book), ['ThisWorkbook'])
        names = ['ThisWorkbook']
        pack = _package(p)
        for s in px.Book(pack).sheets:
            xml = p[s['part']].decode()
            found = re.findall(r'<sheetPr\b[^>]*\scodeName="([^"]*)"', xml)
            self.assertEqual(len(found), 1, s['part'])
            self.assertRegex(xml, r'^(<\?xml[^>]*\?>\s*)?<worksheet\b[^>]*>\s*<sheetPr\b')
            names.append(found[0])
        self.assertEqual(len({n.lower() for n in names}), len(names))
        self.assertEqual(re.findall(r'^Document=(\w+)/&H00000000\r$', project, re.M), names)
        for n in names:
            self.assertRegex(n, r'^[A-Za-z][A-Za-z0-9_]*$')
            source = px.ovba_decompress(streams['VBA/' + n]).decode('ascii')
            self.assertTrue(source.startswith(f'Attribute VB_Name = "{n}"\r\nAttribute VB_Base = "0{{0002081' if n == 'ThisWorkbook'
                                              else f'Attribute VB_Name = "{n}"\r\nAttribute VB_Base = "0{{0002082'), source[:90])
        self.assertEqual(sorted(k for k in streams if k.startswith('VBA/') and k not in ('VBA/dir', 'VBA/_VBA_PROJECT')),
                         sorted('VBA/' + n for n in names + ['modXlHtml', 'modXlWv2', 'clsXlEvents']))
        directory = px.ovba_decompress(streams['VBA/dir'])
        for n in names:
            self.assertIn(n.encode('utf-16-le'), directory)

    def test_new_workbook(self):
        out = self.dir / 'sales.xlsm'
        code, text = run(ROOT / 'examples' / 'sales-dashboard.html', '--out', out)
        self.assertEqual(code, 0, text)
        p = parts(out)
        self.check_package(p)
        book = px.Book(_package(p))
        self.assertEqual([s['name'] for s in book.sheets], ['HTML', 'xlhtml_data'])
        self.assertRegex(p['xl/workbook.xml'].decode(), r'<sheet name="xlhtml_data"[^>]*state="veryHidden"')
        rows = data_rows(p)
        self.assertEqual(rows[0][:3], ['xl-html', '1', '1'])
        self.assertRegex(rows[0][3], r'^[0-9a-f]{8}$')
        self.assertEqual(rows[1][:2], ['asset', 'bridge'])
        self.assertEqual(''.join(rows[1][2:]), px.bridge_text())
        self.assertEqual(rows[2][:2], ['page', '1'])
        self.assertRegex(rows[2][3], r'^cw=1280;ch=720;bg=#[0-9a-f]{6};kind=bundle;hash=[0-9a-f]{16}$')
        self.assertEqual(rows[3][0], 'file')
        source = (ROOT / 'examples' / 'sales-dashboard.html').read_bytes()
        self.assertEqual(int(rows[3][3]), len(source))
        self.assertEqual(int(rows[3][4]), len(rows[3]) - 5)
        self.assertEqual(base64.b64decode(''.join(rows[3][5:])), source)
        drawing = p['xl/drawings/drawing1.xml'].decode()
        self.assertIn('name="htmlArea1"', drawing)
        self.assertIn('name="htmlPic1"', drawing)
        self.assertIn('name="htmlHint1"', drawing)
        self.assertEqual(drawing.count('macro="XlHtml_Click"'), 2)
        self.assertIn('<xdr:col>1</xdr:col>', drawing)       # B2
        self.assertIn(f'cx="{720 * 12700}" cy="{405 * 12700}"', drawing)
        png = p['xl/media/xlhtml1.png']
        self.assertTrue(png.startswith(px.PNG))
        self.assertEqual(struct.unpack('>II', png[16:24]), (1440, 810))
        self.assertIn('stand-in picture', text)

    def test_existing_workbook_keeps_its_content(self):
        out = self.dir / 'cells.xlsm'
        code, text = run(ROOT / 'examples' / 'live-cells' / 'index.html', '--workbook', FIXTURE, '--cell', 'E2',
                         '--width', 560, '--canvas', '820x600', '--out', out)
        self.assertEqual(code, 0, text)
        before, p = parts(FIXTURE), parts(out)
        self.check_package(p)
        for name in ('xl/sharedStrings.xml', 'xl/tables/table1.xml', 'xl/theme/theme1.xml', 'xl/calcChain.xml'):
            self.assertEqual(p[name], before[name], name)
        sheet, old = p['xl/worksheets/sheet1.xml'].decode(), before['xl/worksheets/sheet1.xml'].decode()
        cut = lambda s: re.search(r'<sheetData>.*</sheetData>', s, re.S).group(0)
        self.assertEqual(cut(sheet), cut(old))
        # the drawing comes where the file format wants it: before the list of tables
        self.assertRegex(sheet, r'<drawing [^>]*/><tableParts')
        self.assertEqual(re.findall(r'<definedName.*?</definedName>', p['xl/workbook.xml'].decode()),
                         re.findall(r'<definedName.*?</definedName>', before['xl/workbook.xml'].decode()))
        drawing = p['xl/drawings/drawing1.xml'].decode()
        self.assertIn('<xdr:col>4</xdr:col>', drawing)       # E2
        self.assertIn('<xdr:row>1</xdr:row>', drawing)
        rows = data_rows(p)
        files = {r[2]: r for r in rows if r[0] == 'file'}
        self.assertEqual(sorted(files), ['index.html', 'xl-bridge.js', 'xl-snapshot.js'])
        page = base64.b64decode(''.join(files['index.html'][5:])).decode('utf-8')
        self.assertIn('<script src="xl-snapshot.js"></script><script src="xl-bridge.js"></script>', page)
        snap = [r for r in rows if r[0] == 'snap']
        self.assertTrue(snap and snap[0][1] == '1')
        self.assertTrue(all(re.match(r'^[a-z]+\|.+', k) for k in snap[0][2:]), snap[0][2:])
        # the text format of the data sheet is a new entry at the end; the formats of the workbook keep their numbers
        styles = p['xl/styles.xml'].decode()
        old_xfs = re.search(r'<cellXfs[^>]*>(.*?)</cellXfs>', before['xl/styles.xml'].decode(), re.S).group(1)
        self.assertIn(old_xfs + '<xf numFmtId="49"', styles)
        self.assertIn('linked with the cells', text)

    def test_pages_without_a_cell_get_a_sheet_of_their_own(self):
        out = self.dir / 'two.xlsm'
        code, text = run(ROOT / 'examples' / 'multi-file', ROOT / 'examples' / 'sales-dashboard.html',
                         '--workbook', FIXTURE, '--out', out)
        self.assertEqual(code, 0, text)
        p = parts(out)
        self.check_package(p)
        book = px.Book(_package(p))
        self.assertEqual([s['name'] for s in book.sheets][1:], ['HTML', 'xlhtml_data'])
        self.assertEqual(book.active_index(), 1)
        self.assertNotIn('tabSelected', p['xl/worksheets/sheet1.xml'].decode())
        self.assertIn('tabSelected="1"', p[book.sheets[1]['part']].decode())
        drawing = next(v for k, v in p.items() if k.startswith('xl/drawings/drawing')).decode()
        self.assertIn('name="htmlArea1"', drawing)
        self.assertIn('name="htmlArea2"', drawing)
        self.assertIn('<xdr:row>30</xdr:row>', drawing)      # page 2: two rows below page 1 (B31)
        ids = re.findall(r'<xdr:cNvPr id="(\d+)"', drawing)
        self.assertEqual(len(ids), len(set(ids)))
        rows = data_rows(p)
        self.assertEqual(rows[0][2], '2')
        self.assertEqual([r[1] for r in rows if r[0] == 'page'], ['1', '2'])
        self.assertEqual(len([r for r in rows if r[0] == 'file' and r[1] == '1']), 6)

    def test_refusals(self):
        out = self.dir / 'a.xlsm'
        self.assertEqual(run(ROOT / 'examples' / 'sales-dashboard.html', '--out', out)[0], 0)
        code, text = run(ROOT / 'examples' / 'sales-dashboard.html', '--workbook', out, '--out', self.dir / 'b.xlsm')
        self.assertEqual(code, 1)
        self.assertIn('already holds HTML pages', text)
        code, text = run(self.dir / 'nothing.html')
        self.assertEqual(code, 1)
        self.assertIn('File not found', text)
        bad = self.dir / 'old.xlsx'
        bad.write_bytes(b'\xd0\xcf\x11\xe0 not a zip')
        code, text = run(ROOT / 'examples' / 'sales-dashboard.html', '--workbook', bad)
        self.assertEqual(code, 1)
        self.assertIn('Save it as .xlsx', text)
        code, text = run(ROOT / 'examples' / 'sales-dashboard.html', '--workbook', FIXTURE, '--cell', 'Nowhere!B2')
        self.assertEqual(code, 1)
        self.assertIn("no sheet 'Nowhere'", text)

    def test_an_existing_result_is_kept(self):
        out = self.dir / 'again.xlsm'
        self.assertEqual(run(ROOT / 'examples' / 'sales-dashboard.html', '--out', out)[0], 0)
        first = out.read_bytes()
        code, text = run(ROOT / 'examples' / 'sales-dashboard.html', '--out', out)
        self.assertEqual(code, 0)
        kept = [f for f in self.dir.iterdir() if '(before ' in f.name]
        self.assertEqual(len(kept), 1)
        self.assertEqual(kept[0].read_bytes(), first)


class Pieces(unittest.TestCase):
    def test_cell_texts(self):
        import random
        random.seed(7)
        text = ''.join(random.choice('ABCxyz019+/=-@') for _ in range(400000))
        for limit, step in ((32000, 4), (30000, 1)):
            pieces = px.split_cell_text(text, limit, step)
            self.assertEqual(''.join(pieces), text)
            for piece in pieces:
                self.assertLessEqual(len(piece), limit)
                # Excel takes no long text that starts like a formula
                self.assertTrue(piece[0] not in '+=-@' or len(piece) <= 8000)
            self.assertTrue(all(len(piece) % step == 0 for piece in pieces[:-1]))

    def test_text_for_cells(self):
        self.assertEqual(px.xml_text('a<b&c>\x1e_x0041_'), 'a&lt;b&amp;c&gt;_x001E__x005F_x0041_')
        ElementTree.fromstring('<t>' + px.xml_text(px.bridge_text()) + '</t>')

    def test_children_in_order(self):
        xml = '<w:worksheet xmlns:w="m"><w:sheetData><w:row/></w:sheetData><!-- x --><w:pageMargins a=">"/><w:tableParts/></w:worksheet>'
        root, kids, end = px.top_children(xml)
        self.assertEqual([k[0] for k in kids], ['sheetData', 'pageMargins', 'tableParts'])
        self.assertEqual(px.prefix_of(root), 'w:')
        new = px.insert_child(xml, '<w:drawing/>', px.AFTER_DRAWING)
        self.assertIn('<w:pageMargins a=">"/><w:drawing/><w:tableParts/>', new)
        self.assertTrue(px.insert_child('<a><b/></a>', '<d/>', {'zz'}).endswith('<b/><d/></a>'))

    def test_a_sheet_put_between_others(self):
        pack = px.new_package('One')
        book = px.Book(pack)
        book.add_sheet('Three', px.empty_sheet(), 'xl/worksheets/s{}.xml')
        book.xml = book.xml.replace('</workbook>', '<definedNames><definedName name="a" localSheetId="0">One!$A$1</definedName>'
                                    '<definedName name="b" localSheetId="1">Three!$A$1</definedName></definedNames></workbook>')
        index = book.add_sheet('Two', px.empty_sheet(), 'xl/worksheets/s{}.xml', after=0)
        self.assertEqual(index, 1)
        self.assertEqual([s['name'] for s in book.sheets], ['One', 'Two', 'Three'])
        self.assertIn('name="a" localSheetId="0"', book.xml)
        self.assertIn('name="b" localSheetId="2"', book.xml)
        book.save()
        again = px.Book(pack)
        self.assertEqual([s['name'] for s in again.sheets], ['One', 'Two', 'Three'])
        self.assertTrue(all(s['part'] in pack.parts for s in again.sheets))
        self.assertEqual(len({s['id'] for s in again.sheets}), 3)

    def test_code_names_in_plain_letters(self):
        """A workbook saved by a Korean Excel carries the code name of the workbook in Korean letters; a sheet may
        have none, or one twice. Afterwards: plain names, each once, and the ones that were plain kept."""
        pack = px.new_package('One')
        book = px.Book(pack)
        book.xml = book.xml.replace('codeName="ThisWorkbook"', 'codeName="\ud604\uc7ac_\ud1b5\ud569_\ubb38\uc11c" date1904="0"')
        book.add_sheet('Two', px.empty_sheet(True).replace('<sheetData', '<sheetPr codeName="Data"><pageSetUpPr fitToPage="1"/></sheetPr><sheetData'), 'xl/worksheets/sheet{}.xml')
        book.add_sheet('Three', px.empty_sheet(True).replace('<sheetData', '<sheetPr codeName="\uc2dc\ud2b81"/><sheetData'), 'xl/worksheets/sheet{}.xml')
        book.add_sheet('Four', px.empty_sheet(True).replace('<sheetData', '<sheetPr codeName="data"/><sheetData'), 'xl/worksheets/sheet{}.xml')
        docs = px.code_names(book)
        self.assertIn('<workbookPr codeName="ThisWorkbook" date1904="0"/>', book.xml)
        self.assertEqual(docs, [('ThisWorkbook', 'wb'), ('Sheet1', 'ws'), ('Data', 'ws'), ('Sheet2', 'ws'), ('Sheet3', 'ws')])
        texts = [pack.text(s['part']) for s in book.sheets]
        self.assertIn('<sheetPr codeName="Sheet1"/>', texts[0])
        self.assertIn('<sheetPr codeName="Data"><pageSetUpPr fitToPage="1"/></sheetPr>', texts[1])
        self.assertIn('<sheetPr codeName="Sheet2"/>', texts[2])
        self.assertIn('<sheetPr codeName="Sheet3"/>', texts[3])
        for t in texts:
            ElementTree.fromstring(t)

    def test_compound_file(self):
        """The container of the macro project: streams small and large come back as they went in, the names of a
        storage stand in a red-black tree in the order the format asks for (read_compound checks both)."""
        entries = [('VBA', None)]
        want = {}
        for i, size in enumerate([0, 1, 63, 64, 65, 4095, 4096, 4097, 70000, 300000]):
            name = 'VBA/' + ('s' * (i % 3 + 1)) + str(i)
            want[name] = bytes((i * 7 + k) % 251 for k in range(size))
            entries.append((name, want[name]))
        for i in range(23):
            want[f'Top{i}'] = bytes([i]) * (i * 37)
            entries.append((f'Top{i}', want[f'Top{i}']))
        got = read_compound(px.cfb_bytes(entries))
        self.assertEqual(got, want)

    def test_compression_of_the_macro_project(self):
        for raw in (b'', b'a', b'abcabcabcabcabcabc' * 900, bytes(range(256)) * 40, b'Attribute VB_Name = "x"\r\n' + b'    Dim i As Long\r\n' * 700,
                    bytes((k * k) % 256 for k in range(9000))):
            packed = px.ovba_compress(raw)
            self.assertEqual(px.ovba_decompress(packed)[:len(raw)], raw)
            self.assertTrue(len(raw) < 4096 or len(px.ovba_decompress(packed)) == len(raw) or raw[-1:] != b'\0')
        # the example of the format description (MS-OVBA 3.2.2): "#aaabcdefaaaaghijaaaaaklaaamnopqaaaaaaaaaaaarstuvwxyzaaa"
        text = b'#aaabcdefaaaaghijaaaaaklaaamnopqaaaaaaaaaaaarstuvwxyzaaa'
        spec = bytes.fromhex('012FB0002361616162636465826600706167686 96A01380861 6B6C00306D6E6F7006710270041072737475761077 78797A003C'.replace(' ', ''))
        self.assertEqual(px.ovba_decompress(spec), text)
        # (the builder may choose another earlier place of the same length: both forms are right)
        self.assertEqual(px.ovba_decompress(px.ovba_compress(text)), text)

    def test_cells_read_from_the_text_of_a_page(self):
        b = px.read_bundle(str(ROOT / 'examples' / 'live-cells' / 'index.html'))
        self.assertTrue(b.cells)
        keys = px.static_keys(b)
        self.assertTrue(any(k.startswith('t|') for k in keys))
        self.assertTrue(any(k.startswith('bm') for k in keys), keys)

    def test_page_files(self):
        b = px.read_bundle(str(ROOT / 'examples' / 'multi-file'))
        self.assertEqual(b.entry, 'index.html')
        self.assertEqual(len(b.files), 6)
        self.assertFalse(b.cells)
        self.assertEqual(b.hash, px.read_bundle(str(ROOT / 'examples' / 'multi-file')).hash)
        folder = Path(tempfile.mkdtemp(prefix='xlhtml-test-'))
        self.addCleanup(shutil.rmtree, folder, True)
        (folder / '\ud398\uc774\uc9c0.html').write_text('<title>T &amp; t</title><img src="a.png"><img src="gone.png"><script src="https://cdn.example/x.js"></script>', encoding='utf-8')
        (folder / 'a.png').write_bytes(px.placeholder_png(20, 20))
        b = px.read_bundle(str(folder / '\ud398\uc774\uc9c0.html'))
        self.assertEqual((b.entry, b.title), ('index.html', 'T & t'))
        self.assertEqual([f['rel'] for f in b.files], ['index.html', 'a.png'])
        self.assertEqual((b.missing, b.remote), (['gone.png'], ['https://cdn.example/x.js']))

    def test_cells_for_the_picture(self):
        """The values a page gets for its still picture are the ones the workbook file holds, written the way
        the code of the workbook writes them."""
        pack = px.Package(str(FIXTURE))
        cells = px.Cells(pack, px.Book(pack))
        US, RS, GS = '', '', ''
        won = '원'
        self.assertEqual(cells.code('v|B2', 0), f'1{US}1{RS}n12000')
        self.assertEqual(cells.code('t|B2', 0), f'1{US}1{RS}s12,000{won}')
        self.assertEqual(cells.code('t|B4', 0), f'1{US}1{RS}s10%')
        self.assertEqual(cells.code('t|B7', 0), f'1{US}1{RS}s81.0%')
        self.assertEqual(cells.code('v|B4', 0), f'1{US}1{RS}n0.1')
        # a name of the workbook, a sheet written out, a range
        name = next(k[0] for k in cells.names)
        self.assertRegex(cells.code('v|' + name, 0), f'^1{US}1{RS}')
        sheet = cells.book.sheets[0]['name']
        self.assertEqual(cells.code(f'v|{sheet}!B2:B3', 0), f'2{US}1{RS}n12000{RS}n150')
        self.assertEqual(cells.code('v|Z99', 0), f'1{US}1{RS}e')
        self.assertIsNone(cells.code('v|NoSuchName', 0))
        # the table around a cell, with its place: values, then the texts as shown
        table = next(iter(cells.tables[0]['names']))
        code = cells.code('bmrf|' + table, 0)
        values, texts = code.split(GS)
        self.assertEqual(values.split(RS)[0], f'7{US}3{US}A10:C16{US}{sheet}{US}10{US}')
        self.assertEqual(values.split(RS)[2].split(US)[1], 'n1250000')
        self.assertEqual(texts.split(RS)[2].split(US)[1], 's1,250,000')
        self.assertEqual(cells.code('bmrf|A12', 0), code)
        snap = cells.snapshot(['v|B2', 't|B2', 'v|NoSuchName'], 0).decode('ascii')
        self.assertTrue(snap.startswith(r'window.__xlSnapshot={"v|B2":"1\u001f1\u001en12000"'), snap)
        self.assertNotIn('NoSuchName', snap)

    def test_numbers_as_shown(self):
        f = px.format_number
        self.assertEqual(f(1234567, '#,##0'), '1,234,567')
        self.assertEqual(f(0.8123, '0.0%'), '81.2%')
        self.assertEqual(f(12000, '#,##0"원"'), '12,000원')
        self.assertEqual(f(-1234.5, '#,##0.00'), '-1,234.50')
        self.assertEqual(f(-5, '#,##0;[Red](#,##0)'), '(5)')
        self.assertEqual(f(1234.5, '[$$-409]#,##0.00'), '$1,234.50')
        self.assertEqual(f(0.5, '0.##'), '0.5')
        self.assertEqual(f(7, '000'), '007')
        self.assertEqual(f(1500000, '#,##0,"k"'), '1,500k')
        self.assertEqual(f(3.14159, 'General'), '3.14159')
        self.assertEqual(f(42.0, ''), '42')
        self.assertIsNone(f(1.5, '0.00E+00'))
        self.assertIsNone(f(1.5, '# ?/?'))

    def test_texts_of_both_languages(self):
        import json
        en = json.loads((ROOT / 'assets' / 'strings.en.json').read_text(encoding='utf-8'))
        ko = json.loads((ROOT / 'assets' / 'strings.ko.json').read_text(encoding='utf-8'))
        used = set(re.findall(r"T\('(\w+)'", (ROOT / 'scripts' / 'portable_xlsm.py').read_text(encoding='utf-8')))
        self.assertTrue(used)
        for key in used:
            self.assertIn(key, en)
            self.assertIn(key, ko)
            self.assertEqual(sorted(set(re.findall(r'\{\d\}', en[key]))), sorted(set(re.findall(r'\{\d\}', ko[key]))), key)


if __name__ == '__main__':
    unittest.main(verbosity=1)
