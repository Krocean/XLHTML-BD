#!/usr/bin/env python3
"""Puts HTML pages into an Excel workbook (.xlsm) on a computer without Excel for Windows: a Mac, Linux.

    python3 portable_xlsm.py dashboard.html
    python3 portable_xlsm.py dashboard.html --workbook report.xlsx --cell "Sheet1!H2"

The result is the same kind of file html2xl.ps1 makes on Windows: the pages travel inside the workbook, run on
the sheet in Excel on Windows and open with one click in the browser in Excel for Mac. This builder does not
start Excel. It writes the workbook file directly (the data sheet, the picture on the sheet, the macro project
from the sources in scripts/vba); Excel compiles the macros when the workbook is opened. When Chrome or Edge is on
the computer the pages are loaded there once, without a window, for their picture, their background colour
and the cells they use. Python 3.9 or later, nothing to install.
"""
import argparse
import base64
import contextlib
import datetime
import hashlib
import html as htmllib
import json
import locale
import os
import re
import shutil
import signal
import struct
import subprocess
import sys
import tempfile
import uuid
import zipfile
import zlib
from pathlib import Path
from urllib.parse import unquote
from xml.etree import ElementTree

HOME = Path(__file__).resolve().parent.parent
DATA_SHEET = 'xlhtml_data'
NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
NS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
NS_PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships'
NS_XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
CT_SHEET = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'
CT_DRAWING = 'application/vnd.openxmlformats-officedocument.drawing+xml'
CT_BOOK_MACRO = 'application/vnd.ms-excel.sheet.macroEnabled.main+xml'
CT_VBA = 'application/vnd.ms-office.vbaProject'
REL_SHEET = NS_REL + '/worksheet'
REL_DRAWING = NS_REL + '/drawing'
REL_IMAGE = NS_REL + '/image'
REL_VBA = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject'
PNG = b'\x89PNG\r\n\x1a\n'
TEXT = {}


class UserError(Exception):
    """Something the person can put right; shown without a trace."""


def T(key, *args):
    s = TEXT.get(key, key)
    return s.format(*args) if args else s


def load_text(lang):
    if not lang:
        lang = 'en'
        names = [os.environ.get(k, '') for k in ('LC_ALL', 'LC_MESSAGES', 'LANG')]
        with contextlib.suppress(Exception):
            names.append(locale.getlocale()[0] or '')
        if sys.platform == 'darwin':
            with contextlib.suppress(Exception):
                names.append(subprocess.run(['defaults', 'read', '-g', 'AppleLocale'], capture_output=True,
                                            text=True, timeout=5).stdout)
        if any(n.strip().lower().startswith('ko') for n in names):
            lang = 'ko'
    file = HOME / 'assets' / f'strings.{lang}.json'
    if not file.is_file():
        file = HOME / 'assets' / 'strings.en.json'
    TEXT.update(json.loads(file.read_text(encoding='utf-8')))


def say(text=''):
    try:
        print(text, flush=True)
    except UnicodeEncodeError:
        print(text.encode(sys.stdout.encoding or 'ascii', 'replace').decode(sys.stdout.encoding or 'ascii'), flush=True)


def size_text(n):
    if n >= 1048576:
        return f'{n / 1048576:.1f} MB'
    if n >= 1024:
        return f'{n / 1024:.0f} KB'
    return f'{n} B'


# ---- the page files (the same rules as scripts/lib/bundle.ps1) --------------------------------------------
TEXT_EXT = {'.html', '.htm', '.css', '.js', '.mjs', '.svg'}
ASSET_RX = ('json|jsonl|ndjson|geojson|topojson|webmanifest|csv|tsv|txt|xml|md|yaml|yml|vtt|srt|'
            'png|apng|jpe?g|jfif|gif|svg|webp|avif|ico|cur|bmp|tiff?|mp4|m4v|webm|ogv|mov|mp3|wav|ogg|oga|opus|flac|aac|m4a|'
            'woff2?|ttf|otf|eot|js|mjs|cjs|css|html?|wasm|glb|gltf|obj|mtl|stl|ply|hdr|ktx2?|basis|glsl|frag|vert|wgsl|'
            'bin|dat|data|pdf|map|zip|gz')
BRIDGE_FILE = HOME / 'scripts' / 'js' / 'xl-bridge.js'
BRIDGE_TAGS = b'<script src="xl-snapshot.js"></script><script src="xl-bridge.js"></script>'
RX_ATTR = re.compile(r'''[\s"'](?:src|href|poster|data-src|data|xlink:href)\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s"'>]+))''', re.I | re.S)
RX_SRCSET = re.compile(r'''[\s"']srcset\s*=\s*(?:"([^"]*)"|'([^']*)')''', re.I | re.S)
RX_URL = re.compile(r'''url\(\s*(?:"([^"]*)"|'([^']*)'|([^)\s"']+))\s*\)''', re.I)
RX_IMPORT_CSS = re.compile(r'''@import\s+(?:"([^"]+)"|'([^']+)')''', re.I)
RX_IMPORT_JS = re.compile(r'''(?:\bfrom|\bimport)\s*\(?\s*(?:"(\.{0,2}/[^"\r\n]+)"|'(\.{0,2}/[^'\r\n]+)')''')
RX_NAME_JS = re.compile(r'''["'`]((?:\.{0,2}/)?[\w\-.~%@ /]{1,200}\.(?:''' + ASSET_RX + r'''))(?:[?#][^"'`\r\n]*)?["'`]''', re.I)
RX_LOADS = re.compile(r'\bfetch\s*\(|XMLHttpRequest|new\s+(Shared)?Worker\s*\(|importScripts\s*\(|\bimport\s*\(')
RX_MODULE = re.compile(r'''<script[^>]*\btype\s*=\s*["']?module[^>]*\bsrc\s*=|<script[^>]*\bsrc\s*=[^>]*\btype\s*=\s*["']?module''', re.I | re.S)
RX_USES = re.compile(r'''[\s"']data-xl(-table|-var|-class|-show)?\s*=|(?<![\w.$])xl\.(get|set|text|watch|table|append|goalSeek|onSelect|select|bind|live)\b|\bwindow\.xl\b''', re.I)
SKIP_DIR = re.compile(r'(^|/)(\.git|node_modules|\.svn|__pycache__)/')
SKIP_NAME = re.compile(r'^(~\$|\.DS_Store$|Thumbs\.db$|desktop\.ini$)|\.(xlsx|xlsm|xlsb|xls|pptx|pptm|docx|docm|lnk|tmp)$', re.I)


def bridge_text():
    return BRIDGE_FILE.read_text(encoding='utf-8-sig').replace('\r\n', '\n').replace('\r', '\n')


def sha1(data):
    return hashlib.sha1(data).hexdigest()


def find_refs(text, ext):
    """The references in a text: (name, found in script text and so only a guess)."""
    out = []

    def add(match, guess):
        value = next((g for g in match.groups() if g is not None), None)
        if value:
            out.append((value, guess))

    if ext not in ('.css', '.js', '.mjs'):
        for m in RX_ATTR.finditer(text):
            add(m, False)
        for m in RX_SRCSET.finditer(text):
            for part in (m.group(1) or m.group(2) or '').split(','):
                words = part.split()
                if words:
                    out.append((words[0], False))
    if ext not in ('.js', '.mjs'):
        for m in RX_URL.finditer(text):
            add(m, False)
        for m in RX_IMPORT_CSS.finditer(text):
            add(m, False)
    if ext != '.css':
        for m in RX_IMPORT_JS.finditer(text):
            add(m, True)
        for m in RX_NAME_JS.finditer(text):
            out.append((m.group(1), True))
    return out


class Bundle:
    def __init__(self, source):
        self.kind = 'bundle'
        self.source = source
        self.entry = ''
        self.title = ''
        self.root = ''
        self.hash = ''
        self.bytes = 0
        self.cells = False          # the page uses the cells of the workbook
        self.files = []             # {'rel', 'data'}
        self.remote = []            # addresses on the internet the page uses
        self.missing = []           # local files the page names that are not there
        self.outside = []           # local files outside the page's folder (not taken)
        self.non_ascii = []         # file names a Mac may not be able to write
        self.needs_server = False   # the page loads local files by script


def inside(full, root):
    a, b = os.path.normcase(full), os.path.normcase(root)
    return a.startswith(b.rstrip(os.sep) + os.sep)


def read_bundle(path, whole_folder=False, link=False):
    b = Bundle(path)
    if re.match(r'https?://', path, re.I):
        b.kind = 'url'
        b.entry = b.title = path
        b.hash = sha1(path.encode('utf-8'))[:16]
        return b
    entry_full = None
    if os.path.isdir(path):
        root = os.path.abspath(path)
        whole_folder = True
        for name in ('index.html', 'index.htm'):
            if not entry_full and os.path.isfile(os.path.join(root, name)):
                entry_full = os.path.join(root, name)
        if not entry_full:
            pages = [f for f in sorted(os.listdir(root)) if re.search(r'\.html?$', f, re.I) and os.path.isfile(os.path.join(root, f))]
            if len(pages) != 1:
                raise UserError(T('noEntry', root))
            entry_full = os.path.join(root, pages[0])
    else:
        entry_full = os.path.abspath(path)
        root = os.path.dirname(entry_full)
    b.root = root
    seen = {}
    queue = []

    def rel_of(full):
        return os.path.relpath(full, root).replace(os.sep, '/')

    def take(full, rel):
        key = os.path.normcase(full)
        if key in seen:
            return
        data = Path(full).read_bytes()
        item = {'rel': rel, 'data': data, 'full': full}
        seen[key] = item
        b.files.append(item)
        b.bytes += len(data)
        if os.path.splitext(full)[1].lower() in TEXT_EXT:
            queue.append(item)

    take(entry_full, rel_of(entry_full))
    b.entry = b.files[0]['rel']
    if whole_folder:
        for folder, _dirs, names in os.walk(root):
            for name in sorted(names):
                full = os.path.join(folder, name)
                rel = rel_of(full)
                if SKIP_DIR.search(rel) or SKIP_NAME.search(name):
                    continue
                take(full, rel)
    loads = modules = False
    script_files = 0
    while queue:
        item = queue.pop(0)
        ext = os.path.splitext(item['full'])[1].lower()
        text = item['data'].decode('utf-8', 'replace')
        if ext != '.css':
            if RX_LOADS.search(text):
                loads = True
            if RX_MODULE.search(text):
                modules = True
        from_dir = os.path.dirname(item['full'])
        for ref, guess in find_refs(text, ext):
            ref = ref.strip()
            if not ref or ref.startswith('#') or '{' in ref or '$' in ref:
                continue
            if re.match(r'(https?:)?//', ref, re.I):
                if not guess and ref not in b.remote:
                    b.remote.append(ref)
                continue
            if re.match(r'[a-z][a-z0-9+.\-]*:', ref, re.I):
                continue
            ref = re.split(r'[?#]', ref)[0]
            if not ref:
                continue
            with contextlib.suppress(Exception):
                ref = unquote(ref)
            if re.search(r'[<>|*"\x00-\x1f]', ref):
                continue
            # A name in a style sheet or an import counts from that file; a name a script hands to fetch() and
            # the like counts from the page. A name found in script text is tried both ways.
            bases = [from_dir]
            if ref.startswith('/'):
                bases = [root]
            elif guess and os.path.normcase(from_dir) != os.path.normcase(root):
                bases = [from_dir, root]
            found = False
            for base in bases:
                full = os.path.normpath(os.path.join(base, ref.lstrip('/').replace('/', os.sep)))
                if not inside(full, root):
                    if not guess and os.path.isfile(full) and full not in b.outside:
                        b.outside.append(full)
                    found = True
                    continue
                if os.path.isfile(full):
                    if guess:
                        script_files += 1
                    take(full, rel_of(full))
                    found = True
                    break
                if os.path.exists(full):
                    found = True
            if not found and not guess and ref not in b.missing:
                b.missing.append(ref)
    b.needs_server = modules or (loads and (script_files > 0 or (whole_folder and len(b.files) > 1)))
    # The cells of the workbook. On the sheet (Windows) every page gets the "xl" object from the workbook
    # itself. A page that uses it also carries the script as a file, and loads it first: that is how it gets
    # the values of the cells when it is opened in a browser (Excel for Mac).
    uses = bool(link)
    if not uses:
        for f in b.files:
            if os.path.splitext(f['rel'])[1].lower() in ('.html', '.htm', '.js', '.mjs') and RX_USES.search(f['data'].decode('utf-8', 'replace')):
                uses = True
                break
    if uses:
        b.cells = True
        folder = b.entry[:b.entry.rfind('/') + 1]
        have = {f['rel'].lower() for f in b.files}
        if (folder + 'xl-bridge.js').lower() not in have:
            data = bridge_text().encode('utf-8')
            b.files.append({'rel': folder + 'xl-bridge.js', 'data': data, 'full': str(BRIDGE_FILE)})
            b.bytes += len(data)
        if (folder + 'xl-snapshot.js').lower() not in have:
            # the place of the cell values; the workbook writes them here when the page is opened in a browser
            data = b'window.__xlSnapshot=window.__xlSnapshot||{};'
            b.files.append({'rel': folder + 'xl-snapshot.js', 'data': data, 'full': ''})
            b.bytes += len(data)
        eb = b.files[0]['data']
        utf16 = eb[:2] in (b'\xff\xfe', b'\xfe\xff')
        # one character per byte, so that a place in the text is a place in the file
        latin = eb.decode('latin-1')
        if not utf16 and not re.search(r'''<script[^>]*\bsrc\s*=\s*["']?[^"'>]*xl-bridge\.js''', latin, re.I):
            scan = re.sub(r'<!--.*?-->', lambda m: ' ' * len(m.group(0)), latin, flags=re.S)
            m = re.search(r'<script[\s>]', scan, re.I)
            if m:
                pos = m.start()
            else:
                m = re.search(r'</head\s*>', scan, re.I)
                if m:
                    pos = m.start()
                else:
                    m = re.search(r'<body(\s[^>]*)?>', scan, re.I)
                    pos = m.end() if m else len(eb)
            b.files[0]['data'] = eb[:pos] + BRIDGE_TAGS + eb[pos:]
            b.bytes += len(BRIDGE_TAGS)
    page = b.files[0]['data'].decode('utf-8', 'replace')
    m = re.search(r'<title[^>]*>(.*?)</title>', page, re.I | re.S)
    if m:
        b.title = re.sub(r'\s+', ' ', htmllib.unescape(m.group(1))).strip()
    if not b.title:
        b.title = os.path.splitext(os.path.basename(entry_full))[0]
    b.title = b.title[:120]
    # A Mac writes file names through an older interface: the page file itself gets a plain name when it has
    # other letters; other files keep their names (the page refers to them) and are reported.
    if re.search(r'[^\x20-\x7e]', b.entry):
        folder = b.entry[:b.entry.rfind('/') + 1]
        new, n = folder + 'index.html', 1
        while any(f['rel'].lower() == new.lower() for f in b.files):
            n += 1
            new = f'{folder}index{n}.html'
        b.files[0]['rel'] = b.entry = new
    b.non_ascii = [f['rel'] for f in b.files if re.search(r'[^\x20-\x7e]', f['rel'])]
    # fingerprint of the files (the name of the folder they are written to on the viewer's computer)
    mark = bytearray()
    for f in sorted(b.files, key=lambda f: (f['rel'].lower(), f['rel'])):
        mark += f"{f['rel']}\n{len(f['data'])}\n".encode('utf-8') + sha1(f['data']).encode('ascii')
    b.hash = sha1(bytes(mark))[:16]
    return b


# ---- the cells a page uses, read from its text (when no browser is there to ask the page) -----------------
def static_keys(bundle):
    keys = []

    def add(key):
        if 3 <= len(key) <= 500 and key not in keys:
            keys.append(key)

    def table_key(addr, all_rows):
        return 'bm' + ('r' if ':' not in addr else '') + ('' if all_rows else 'f') + '|' + addr

    for f in bundle.files:
        ext = os.path.splitext(f['rel'])[1].lower()
        if ext not in ('.html', '.htm', '.js', '.mjs') or f['rel'].endswith('xl-bridge.js'):
            continue
        text = f['data'].decode('utf-8', 'replace')
        for m in re.finditer(r'''<[a-zA-Z][^<>]*?[\s"']data-xl\s*=\s*(?:"([^"]*)"|'([^']*)')[^<>]*>''', text):
            addr = (m.group(1) or m.group(2) or '').strip()
            if addr:
                add('v|' + addr)
                add('t|' + addr)
        for m in re.finditer(r'''<[a-zA-Z][^<>]*?[\s"']data-xl-table\s*=\s*(?:"([^"]*)"|'([^']*)')[^<>]*>''', text):
            addr = (m.group(1) or m.group(2) or '').strip()
            if addr:
                add(table_key(addr, re.search(r'''data-xl-filter\s*=\s*["']?off''', m.group(0), re.I) is not None))
        for m in re.finditer(r'''[\s"']data-xl-(?:var|class)\s*=\s*(?:"([^"]*)"|'([^']*)')''', text):
            for part in (m.group(1) or m.group(2) or '').split(';'):
                if ':' in part:
                    add('v|' + part.split(':', 1)[1].strip())
        for m in re.finditer(r'''[\s"']data-xl-show\s*=\s*(?:"([^"]*)"|'([^']*)')''', text):
            add('v|' + (m.group(1) or m.group(2) or '').strip())
        for m in re.finditer(r'''(?<![\w.$])xl\.(get|text|watch|table)\s*\(\s*(?:"([^"\r\n]+)"|'([^'\r\n]+)')''', text):
            addr = (m.group(2) or m.group(3)).strip()
            if m.group(1) == 'table':
                add(table_key(addr, False))
            else:
                add(('t|' if m.group(1) == 'text' else 'v|') + addr)
    return keys


# ---- a browser without a window (Chrome or Edge), when the computer has one -------------------------------
def chrome_path():
    candidates = [
        '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
        '/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge',
        '/Applications/Chromium.app/Contents/MacOS/Chromium',
        Path(os.environ.get('PROGRAMFILES(X86)', '')) / 'Microsoft/Edge/Application/msedge.exe',
        Path(os.environ.get('PROGRAMFILES', '')) / 'Microsoft/Edge/Application/msedge.exe',
        Path(os.environ.get('PROGRAMFILES', '')) / 'Google/Chrome/Application/chrome.exe',
        Path(os.environ.get('PROGRAMFILES(X86)', '')) / 'Google/Chrome/Application/chrome.exe',
        shutil.which('chromium'), shutil.which('google-chrome'), shutil.which('chromium-browser'),
        shutil.which('microsoft-edge'),
    ]
    return next((str(p) for p in candidates if p and Path(p).is_file()), None)


def run_browser(args, output=False):
    """Runs one browser without a window. Returns its output (output=True), b'' otherwise, or None when it
    could not start or ran out of time."""
    try:
        with subprocess.Popen(args, stdin=subprocess.DEVNULL, stdout=subprocess.PIPE if output else subprocess.DEVNULL,
                              stderr=subprocess.DEVNULL, start_new_session=os.name != 'nt') as process:
            try:
                if output:
                    return process.communicate(timeout=90)[0]
                process.wait(timeout=90)
                return b''
            except subprocess.TimeoutExpired:
                try:
                    if os.name == 'nt':
                        subprocess.run(['taskkill.exe', '/PID', str(process.pid), '/T', '/F'], stdout=subprocess.DEVNULL,
                                       stderr=subprocess.DEVNULL, timeout=10, check=False)
                    else:
                        os.killpg(process.pid, signal.SIGKILL)
                except (OSError, subprocess.TimeoutExpired):
                    pass
                finally:
                    process.kill()
                return None
    except OSError:
        return None


def browser_args(browser, profile, width, height, settle, *extra):
    return [browser, '--headless=new', '--disable-gpu', '--disable-extensions', '--disable-background-networking',
            '--no-first-run', '--no-default-browser-check', '--hide-scrollbars', '--mute-audio',
            # the page on the sheet (Windows) may load its own files by script; so may its picture
            '--allow-file-access-from-files', f'--window-size={width},{height}',
            f'--virtual-time-budget={settle}', '--timeout=30000', '--user-data-dir=' + str(profile), *extra]


# Runs last in the copy of a page that is loaded for its picture: tells the background colour, the cells the
# page asked for (window.xl.__used) and its script errors, as attributes of <html>.
PROBE = ('<script>/* xl-html build */(function(){var d=document.documentElement,errs=[];function col(c){'
         'var m=/rgba?\\((\\d+),\\s*(\\d+),\\s*(\\d+)(?:,\\s*([\\d.]+))?\\)/.exec(c||"");'
         'if(!m||(m[4]!==undefined&&parseFloat(m[4])<0.5))return null;var h="#";for(var i=1;i<4;i++){'
         'h+=("0"+parseInt(m[i],10).toString(16)).slice(-2)}return h}function put(){try{'
         'd.setAttribute("data-xlhtml-bg",col(getComputedStyle(document.body).backgroundColor)||'
         'col(getComputedStyle(d).backgroundColor)||"#ffffff");d.setAttribute("data-xlhtml-used",'
         'JSON.stringify((window.xl&&window.xl.__used)?window.xl.__used():[]));'
         'if(errs.length){d.setAttribute("data-xlhtml-err",errs.slice(0,5).join(" | "))}}catch(e){}}'
         'window.addEventListener("error",function(e){if(e&&e.message){errs.push(String(e.message).slice(0,160))}});'
         'if(document.readyState==="complete"){put()}else{window.addEventListener("load",put)}setInterval(put,150);'
         '})();</script>')


def html_attr(tag, name):
    m = re.search(r'\s' + re.escape(name) + r'="([^"]*)"', tag)
    return htmllib.unescape(m.group(1)) if m else None


def look_at_page(browser, bundle, work, n, css_w, css_h, settle, values=None):
    """Loads the page once without a window. Returns {'png', 'bg', 'keys', 'err'}; 'png' is None when the
    picture could not be taken. values(keys) gives the file with the values of the cells for the picture."""
    out = {'png': None, 'bg': None, 'keys': None, 'err': ''}
    folder = Path(tempfile.mkdtemp(prefix=f'page{n}-', dir=work))
    if bundle.kind == 'url':
        address = bundle.entry
    else:
        site = folder / 'site'
        for i, f in enumerate(bundle.files):
            target = site.joinpath(*f['rel'].split('/'))
            target.parent.mkdir(parents=True, exist_ok=True)
            data = f['data']
            if i == 0 and data[:2] not in (b'\xff\xfe', b'\xfe\xff'):
                data = data + PROBE.encode('ascii')
            target.write_bytes(data)
        address = site.joinpath(*bundle.entry.split('/')).as_uri()
        dom = run_browser(browser_args(browser, folder / 'profile1', css_w, css_h, settle, '--dump-dom', address), output=True)
        tag = re.search(rb'<html\b[^>]*>', dom or b'', re.I)
        if tag:
            tag = tag.group(0).decode('utf-8', 'replace')
            bg = html_attr(tag, 'data-xlhtml-bg')
            if bg and re.fullmatch(r'#[0-9a-fA-F]{6}', bg):
                out['bg'] = bg.lower()
            used = html_attr(tag, 'data-xlhtml-used')
            if used is not None:
                with contextlib.suppress(ValueError):
                    out['keys'] = [k for k in json.loads(used) if isinstance(k, str) and 3 <= len(k) <= 500]
            out['err'] = html_attr(tag, 'data-xlhtml-err') or ''
        # the picture shows the cells as the workbook holds them
        snapshot = values(out['keys']) if values and out['keys'] else None
        if snapshot:
            for f in bundle.files:
                if f['rel'].rsplit('/', 1)[-1] == 'xl-snapshot.js' and not f['full']:
                    site.joinpath(*f['rel'].split('/')).write_bytes(snapshot)
    shot = folder / 'page.png'
    run_browser(browser_args(browser, folder / 'profile2', css_w, css_h, settle, '--force-device-scale-factor=2',
                             '--screenshot=' + str(shot), address))
    if shot.is_file():
        data = shot.read_bytes()
        if data.startswith(PNG) and data.endswith(b'IEND\xaeB\x60\x82'):
            out['png'] = data
    return out


# ---- a plain picture for a page whose real picture could not be taken -------------------------------------
GLYPHS = {'H': ('10001', '10001', '10001', '11111', '10001', '10001', '10001'),
          'T': ('11111', '00100', '00100', '00100', '00100', '00100', '00100'),
          'M': ('10001', '11011', '10101', '10101', '10001', '10001', '10001'),
          'L': ('10000', '10000', '10000', '10000', '10000', '10000', '11111')}


def placeholder_png(width, height):
    width, height = max(16, int(width)), max(16, int(height))
    back, edge, ink = (245, 247, 250), (203, 213, 225), (100, 116, 139)
    unit = max(2, min(width // 40, height // 14))
    word = 'HTML'
    word_w = (len(word) * 6 - 1) * unit
    left, top = (width - word_w) // 2, (height - 7 * unit) // 2
    rows = []
    for y in range(height):
        row = bytearray(back * width)
        if y < 2 or y >= height - 2:
            row = bytearray(edge * width)
        else:
            row[0:6] = edge * 2
            row[-6:] = edge * 2
            gy = (y - top) // unit
            if 0 <= y - top and gy < 7:
                for i, ch in enumerate(word):
                    for gx, bit in enumerate(GLYPHS[ch][gy]):
                        if bit == '1':
                            x0 = left + (i * 6 + gx) * unit
                            if 0 <= x0 and x0 + unit <= width:
                                row[x0 * 3:(x0 + unit) * 3] = ink * unit
        rows.append(b'\x00' + bytes(row))

    def chunk(kind, data):
        return struct.pack('>I', len(data)) + kind + data + struct.pack('>I', zlib.crc32(kind + data) & 0xffffffff)

    return (PNG + chunk(b'IHDR', struct.pack('>IIBBBBB', width, height, 8, 2, 0, 0, 0))
            + chunk(b'IDAT', zlib.compress(b''.join(rows), 9)) + chunk(b'IEND', b''))


# ---- the workbook package ----------------------------------------------------------------------------------
def xml_text(s):
    """Text for a cell: the characters XML cannot carry are written the way Excel writes them (_x001E_)."""
    s = re.sub(r'_(?=x[0-9A-Fa-f]{4}_)', '_x005F_', s)
    s = s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
    return re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f\r￾￿]', lambda m: f'_x{ord(m.group(0)):04X}_', s)


def xml_attr(s):
    s = s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;').replace('"', '&quot;')
    return re.sub(r'[\x00-\x1f]', ' ', s)


def col_name(n):
    s = ''
    while n > 0:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def col_number(letters):
    n = 0
    for ch in letters.upper():
        n = n * 26 + ord(ch) - 64
    return n


def split_cell_text(s, limit, step):
    """Cuts a long text into pieces for the cells of the data sheet (see Split-CellText in html2xl.ps1: Excel
    does not take a long text that starts like a formula)."""
    out, bad, pos = [], '+=-@', 0
    while pos < len(s):
        lim = min(limit, 8000) if s[pos] in bad else limit
        length = min(lim, len(s) - pos)
        if pos + length < len(s):
            tryout = length
            for _ in range(64):
                if not (tryout > step and s[pos + tryout] in bad):
                    break
                tryout -= step
            if s[pos + tryout] not in bad:
                length = tryout
        out.append(s[pos:pos + length])
        pos += length
    return out


TAG = re.compile(r'''<!--.*?-->|<!\[CDATA\[.*?\]\]>|<\?.*?\?>|<![^>]*>|<(/?)([^\s<>/]+)((?:[^>"']|"[^"]*"|'[^']*')*?)(/?)>''', re.S)


def top_children(xml):
    """The parts of an XML text one level below its root: (root tag match, [(name without prefix, start, end)],
    place of the closing tag of the root)."""
    depth, root, kids, start, name = 0, None, [], 0, ''
    for m in TAG.finditer(xml):
        if m.group(2) is None:
            continue
        closing, selfclosing = m.group(1) == '/', m.group(4) == '/'
        if root is None:
            root = m
            if selfclosing:
                return root, [], m.end()
            depth = 1
            continue
        if closing:
            depth -= 1
            if depth == 1:
                kids.append((name, start, m.end()))
            elif depth == 0:
                return root, kids, m.start()
            continue
        if depth == 1:
            name, start = m.group(2).split(':')[-1], m.start()
            if selfclosing:
                kids.append((name, start, m.end()))
                continue
        if not selfclosing:
            depth += 1
    raise UserError('The workbook holds a part that is not well-formed XML.')


def prefix_of(root):
    """The prefix the root element uses for its own namespace ('' or 'x:')."""
    name = root.group(2)
    return name.split(':')[0] + ':' if ':' in name else ''


def insert_child(xml, element, before):
    """Puts an element below the root, in front of the first child whose name is in `before` (the order the
    file format asks for), or at the end."""
    _root, kids, end = top_children(xml)
    for name, start, _stop in kids:
        if name in before:
            return xml[:start] + element + xml[start:]
    return xml[:end] + element + xml[end:]


# what may come after <drawing> in a worksheet, and after <sheetViews>
AFTER_DRAWING = {'legacyDrawing', 'legacyDrawingHF', 'drawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems',
                 'tableParts', 'extLst', 'AlternateContent'}
AFTER_VIEWS = {'sheetFormatPr', 'cols', 'sheetData', 'sheetCalcPr', 'sheetProtection', 'protectedRanges', 'scenarios',
               'autoFilter', 'sortState', 'dataConsolidate', 'customSheetViews', 'mergeCells', 'phoneticPr',
               'conditionalFormatting', 'dataValidations', 'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup',
               'headerFooter', 'rowBreaks', 'colBreaks', 'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags',
               'drawing'} | AFTER_DRAWING


class Package:
    def __init__(self, path=None):
        self.parts = {}     # name -> bytes, in the order of the file
        if path:
            try:
                with zipfile.ZipFile(path) as z:
                    for info in z.infolist():
                        if not info.is_dir():
                            self.parts[info.filename] = z.read(info)
            except (zipfile.BadZipFile, OSError):
                raise UserError(T('pyNotXlsx', os.path.basename(path)))
            if '[Content_Types].xml' not in self.parts or 'xl/workbook.xml' not in self.names_lower():
                raise UserError(T('pyNotXlsx', os.path.basename(path)))

    def names_lower(self):
        return {n.lower() for n in self.parts}

    def text(self, name):
        data = self.parts[name]
        if data[:2] in (b'\xff\xfe', b'\xfe\xff'):
            return re.sub(r'(<\?xml[^>]*encoding=)["\'][^"\']*["\']', r'\1"UTF-8"', data.decode('utf-16'), count=1)
        return data.decode('utf-8-sig')

    def put(self, name, text):
        self.parts[name] = text.encode('utf-8') if isinstance(text, str) else text

    def find(self, name):
        """The name of a part as the file spells it (part names do not depend on case)."""
        low = name.lower()
        return next((n for n in self.parts if n.lower() == low), None)

    def free_name(self, pattern):
        n = 1
        names = self.names_lower()
        while pattern.format(n).lower() in names:
            n += 1
        return pattern.format(n)

    # relationships
    def rels_name(self, part):
        folder, _, name = part.rpartition('/')
        return (folder + '/' if folder else '') + '_rels/' + name + '.rels'

    def rels(self, part):
        """[(id, type, target part name or address, external)] of a part."""
        name = self.find(self.rels_name(part))
        if not name:
            return []
        out = []
        for m in re.finditer(r'<(?:\w+:)?Relationship\b([^>]*)/?>', self.text(name)):
            a = dict((k, htmllib.unescape(v1 if v1 is not None else v2))
                     for k, v1, v2 in re.findall(r'''([\w:]+)\s*=\s*(?:"([^"]*)"|'([^']*)')''', m.group(1)))
            target, external = a.get('Target', ''), a.get('TargetMode', '') == 'External'
            if not external:
                if target.startswith('/'):
                    target = target.lstrip('/')
                else:
                    target = os.path.normpath(os.path.join(os.path.dirname(part), target)).replace(os.sep, '/')
            out.append((a.get('Id', ''), a.get('Type', ''), target, external))
        return out

    def add_rel(self, part, kind, target):
        name = self.find(self.rels_name(part)) or self.rels_name(part)
        text = self.text(name) if name in self.parts else (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="' + NS_PKG_REL + '"></Relationships>')
        used = set(re.findall(r'''\bId\s*=\s*["']([^"']*)["']''', text))
        n = 1
        while f'rIdXh{n}' in used:
            n += 1
        rid = f'rIdXh{n}'
        rel = f'<Relationship Id="{rid}" Type="{kind}" Target="{xml_attr(target)}"/>'
        text = re.sub(r'<(\w+:)?Relationships\b([^>]*)/>', r'<\1Relationships\2></\1Relationships>', text, count=1)
        m = re.search(r'</(\w+:)?Relationships\s*>', text)
        if not m:
            raise UserError('The workbook holds a list of relationships that could not be read.')
        if m.group(1):
            rel = rel.replace('<Relationship ', f'<{m.group(1)}Relationship ')
        self.put(name, text[:m.start()] + rel + text[m.start():])
        return rid

    # content types
    def types(self):
        return self.text('[Content_Types].xml')

    def add_type(self, part=None, kind='', extension=None):
        text = self.types()
        if extension:
            if re.search(r'<Default\b[^>]*Extension\s*=\s*["\']' + re.escape(extension) + r'["\']', text, re.I):
                return
            item = f'<Default Extension="{extension}" ContentType="{kind}"/>'
            m = re.search(r'<Types\b[^>]*>', text)
            self.put('[Content_Types].xml', text[:m.end()] + item + text[m.end():])
            return
        text = re.sub(r'<Override\b[^>]*PartName\s*=\s*["\']/' + re.escape(part) + r'["\'][^>]*/>', '', text, flags=re.I)
        item = f'<Override PartName="/{xml_attr(part)}" ContentType="{kind}"/>'
        self.put('[Content_Types].xml', text.replace('</Types>', item + '</Types>'))

    def save(self, path):
        names = ['[Content_Types].xml'] + [n for n in self.parts if n != '[Content_Types].xml']
        with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED, compresslevel=6) as z:
            for name in names:
                z.writestr(zipfile.ZipInfo(name, date_time=datetime.datetime.now().timetuple()[:6]), self.parts[name],
                           compress_type=zipfile.ZIP_STORED if name.lower().endswith(('.png', '.jpg', '.jpeg')) else zipfile.ZIP_DEFLATED)


def new_package(sheet_name):
    p = Package()
    p.put('[Content_Types].xml',
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
          f'<Override PartName="/xl/worksheets/sheet1.xml" ContentType="{CT_SHEET}"/>'
          '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
          '</Types>')
    p.put('_rels/.rels',
          f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="{NS_PKG_REL}">'
          f'<Relationship Id="rId1" Type="{NS_REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>')
    p.put('xl/workbook.xml',
          f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="{NS_MAIN}" xmlns:r="{NS_REL}">'
          '<workbookPr codeName="ThisWorkbook"/><bookViews><workbookView/></bookViews>'
          f'<sheets><sheet name="{xml_attr(sheet_name)}" sheetId="1" r:id="rId1"/></sheets></workbook>')
    p.put('xl/_rels/workbook.xml.rels',
          f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="{NS_PKG_REL}">'
          f'<Relationship Id="rId1" Type="{REL_SHEET}" Target="worksheets/sheet1.xml"/>'
          f'<Relationship Id="rId2" Type="{NS_REL}/styles" Target="styles.xml"/></Relationships>')
    p.put('xl/worksheets/sheet1.xml', empty_sheet(gridlines=False))
    p.put('xl/styles.xml',
          f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="{NS_MAIN}">'
          '<fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts>'
          '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
          '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
          '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
          '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>'
          '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>')
    return p


def empty_sheet(gridlines=True):
    return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="{NS_MAIN}" xmlns:r="{NS_REL}">'
            '<sheetViews><sheetView' + ('' if gridlines else ' showGridLines="0"') + ' workbookViewId="0"/></sheetViews>'
            '<sheetFormatPr defaultRowHeight="15"/><sheetData/></worksheet>')


class Book:
    """The workbook of a package: its sheets and the few places this builder changes."""

    def __init__(self, package):
        self.p = package
        self.name = package.find('xl/workbook.xml')
        self.xml = package.text(self.name)
        if 'purl.oclc.org/ooxml' in self.xml[:2000]:
            raise UserError(T('pyStrict'))
        rels = {rid: (kind, target) for rid, kind, target, _ext in package.rels(self.name)}
        self.sheets = []    # {'name', 'part', 'kind'} in the order of the tabs
        m = re.search(r'<(\w+:)?sheets\b[^>]*>(.*?)</(\w+:)?sheets\s*>', self.xml, re.S)
        if not m:
            raise UserError(T('pyNotXlsx', 'this file'))
        self.pre = m.group(1) or ''
        for tag in re.finditer(r'<(?:\w+:)?sheet\b([^>]*)/?>', m.group(2)):
            a = dict((k.split(':')[-1], htmllib.unescape(v1 if v1 is not None else v2))
                     for k, v1, v2 in re.findall(r'''([\w:]+)\s*=\s*(?:"([^"]*)"|'([^']*)')''', tag.group(1)))
            kind, target = rels.get(a.get('id', ''), ('', ''))
            self.sheets.append({'name': a.get('name', ''), 'part': package.find(target) or target, 'kind': kind,
                                'id': int(a.get('sheetId', '0') or 0)})

    def active_index(self):
        m = re.search(r'<(?:\w+:)?workbookView\b[^>]*?\bactiveTab\s*=\s*["\'](\d+)["\']', self.xml)
        i = int(m.group(1)) if m else 0
        if i >= len(self.sheets) or self.sheets[i]['kind'] != REL_SHEET:
            i = next((k for k, s in enumerate(self.sheets) if s['kind'] == REL_SHEET), 0)
        return i

    def sheet_index(self, name):
        low = name.lower()
        return next((i for i, s in enumerate(self.sheets) if s['name'].lower() == low), -1)

    def unique_name(self, base):
        name, i = base, 1
        while self.sheet_index(name) >= 0:
            i += 1
            name = f'{base} {i}'
        return name

    def add_sheet(self, name, xml, part_pattern, after=None, state=''):
        """Adds a worksheet; after = the index of the tab it follows (None: last)."""
        part = self.p.free_name(part_pattern)
        self.p.put(part, xml)
        self.p.add_type(part, CT_SHEET)
        rid = self.p.add_rel(self.name, REL_SHEET, os.path.relpath(part, os.path.dirname(self.name)).replace(os.sep, '/'))
        sid = max([s['id'] for s in self.sheets] + [0]) + 1
        tag = (f'<{self.pre}sheet name="{xml_attr(name)}" sheetId="{sid}"' + (f' state="{state}"' if state else '')
               + f' xmlns:r="{NS_REL}" r:id="{rid}"/>')
        m = re.search(r'<(\w+:)?sheets\b[^>]*>(.*?)</(\w+:)?sheets\s*>', self.xml, re.S)
        tags = list(re.finditer(r'<(?:\w+:)?sheet\b[^>]*/?>(?:\s*</(?:\w+:)?sheet\s*>)?', m.group(2)))
        index = len(self.sheets) if after is None else after + 1
        at = m.start(2) + (tags[index].start() if index < len(tags) else len(m.group(2)))
        self.xml = self.xml[:at] + tag + self.xml[at:]
        if index < len(self.sheets):
            # names that belong to one sheet point at it by its place in the list of tabs
            self.xml = re.sub(r'(\blocalSheetId\s*=\s*["\'])(\d+)(["\'])',
                              lambda k: k.group(1) + str(int(k.group(2)) + (1 if int(k.group(2)) >= index else 0)) + k.group(3), self.xml)
        self.sheets.insert(index, {'name': name, 'part': part, 'kind': REL_SHEET, 'id': sid})
        return index

    def activate(self, index):
        """The sheet the workbook opens with."""
        m = re.search(r'<(\w+:)?workbookView\b[^>]*?/?>', self.xml)
        if m:
            tag = re.sub(r'\s+activeTab\s*=\s*["\']\d+["\']', '', m.group(0))
            tag = re.sub(r'(<(?:\w+:)?workbookView)', rf'\1 activeTab="{index}"', tag, count=1)
            self.xml = self.xml[:m.start()] + tag + self.xml[m.end():]
        else:
            views = f'<{self.pre}bookViews><{self.pre}workbookView activeTab="{index}"/></{self.pre}bookViews>'
            self.xml = insert_child(self.xml, views, {'sheets'})
        for i, s in enumerate(self.sheets):
            if s['kind'] != REL_SHEET or s['part'] not in self.p.parts:
                continue
            xml = self.p.text(s['part'])
            new = re.sub(r'(<(?:\w+:)?sheetView\b[^>]*?)\s+tabSelected\s*=\s*["\'][^"\']*["\']', r'\1', xml)
            if i == index:
                if re.search(r'<(?:\w+:)?sheetView\b', new):
                    new = re.sub(r'(<(?:\w+:)?sheetView)\b', r'\1 tabSelected="1"', new, count=1)
                else:
                    pre = prefix_of(top_children(new)[0])
                    new = insert_child(new, f'<{pre}sheetViews><{pre}sheetView tabSelected="1" workbookViewId="0"/></{pre}sheetViews>', AFTER_VIEWS)
            if new != xml:
                self.p.put(s['part'], new)

    def save(self):
        self.p.put(self.name, self.xml)


# ---- the macro project ----------------------------------------------------------------------------------------
# A compound file (the container of older Office files) with the sources of scripts/vba, as html2xl.ps1 writes
# it on Windows (scripts/cs/VbaKit.cs): source only, Excel compiles it when the workbook is opened.
# It also carries the module of the workbook and of every sheet, under the code names the parts of the workbook
# are given here, in plain letters. Without them Excel makes these modules itself and names them in its own
# language (a Korean Excel: the workbook in Korean letters), and Excel for Mac, which reads such a name in
# another code page, stops at the workbook with "Compile error: Syntax error".

VBA_MODULES = ('modXlHtml.bas', 'modXlWv2.bas', 'clsXlEvents.cls')
VBA_REFS = (
    ('VBA', '*\\G{000204EF-0000-0000-C000-000000000046}#4.2#9#C:\\Program Files\\Common Files\\Microsoft Shared\\VBA\\VBA7.1\\VBE7.DLL#Visual Basic For Applications'),
    ('Excel', '*\\G{00020813-0000-0000-C000-000000000046}#1.9#0#C:\\Program Files\\Microsoft Office\\root\\Office16\\EXCEL.EXE#Microsoft Excel 16.0 Object Library'),
    ('stdole', '*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\\Windows\\System32\\stdole2.tlb#OLE Automation'),
    ('Office', '*\\G{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}#2.0#0#C:\\Program Files\\Common Files\\Microsoft Shared\\OFFICE16\\MSO.DLL#Microsoft Office 16.0 Object Library'),
)
VBA_DOC_BASE = {'wb': '0{00020819-0000-0000-C000-000000000046}', 'ws': '0{00020820-0000-0000-C000-000000000046}',
                'cs': '0{00020821-0000-0000-C000-000000000046}'}
PLAIN_NAME = re.compile(r'[A-Za-z][A-Za-z0-9_]{0,30}')


def ovba_compress(data):
    """The compression of a stream of a macro project (MS-OVBA 2.4.1)."""
    out = bytearray(b'\x01')
    for start in range(0, len(data), 4096):
        d = data[start:start + 4096]
        n = len(d)
        body = bytearray()
        pos = 0
        while pos < n:
            flag_at = len(body)
            body.append(0)
            flags = 0
            for bit in range(8):
                if pos >= n:
                    break
                best = 0
                at = -1
                if pos > 0:
                    bits = 4
                    while (1 << bits) < pos:
                        bits += 1
                    longest = min((0xFFFF >> bits) + 3, n - pos)
                    size = 3
                    while size <= longest:
                        k = d.rfind(d[pos:pos + size], 0, pos + size - 1)
                        if k < 0:
                            break
                        at = k
                        best = size
                        size += 1
                if best >= 3:
                    token = ((pos - at - 1) << (16 - bits)) | (best - 3)
                    body += struct.pack('<H', token)
                    flags |= 1 << bit
                    pos += best
                else:
                    body.append(d[pos])
                    pos += 1
            body[flag_at] = flags
        if len(body) > 4096:
            out += struct.pack('<H', 0x3FFF) + d.ljust(4096, b'\0')
        else:
            out += struct.pack('<H', 0xB000 | (len(body) - 1)) + body
    return bytes(out)


def ovba_decompress(data):
    """The other way round (used to check what ovba_compress wrote)."""
    if not data or data[0] != 1:
        raise ValueError('not a compressed stream of a macro project')
    out = bytearray()
    p = 1
    while p + 1 < len(data):
        head = struct.unpack_from('<H', data, p)[0]
        start = p
        p += 2
        end = min(len(data), start + (head & 0x0FFF) + 3)
        if not head & 0x8000:
            out += data[p:p + 4096]
            p += 4096
            continue
        buf = bytearray()
        while p < end:
            flags = data[p]
            p += 1
            for bit in range(8):
                if p >= end:
                    break
                if not flags & (1 << bit):
                    buf.append(data[p])
                    p += 1
                    continue
                token = struct.unpack_from('<H', data, p)[0]
                p += 2
                bits = 4
                while (1 << bits) < len(buf):
                    bits += 1
                size = (token & (0xFFFF >> bits)) + 3
                back = (token >> (16 - bits)) + 1
                for _ in range(size):
                    buf.append(buf[-back])
        out += buf
    return bytes(out)


def ovba_encrypt(data, project_id, seed):
    """MS-OVBA 2.4.3.2: the form of the three protection values of the PROJECT stream."""
    key = sum(project_id.encode('ascii')) & 0xFF
    out = [seed, seed ^ 2, seed ^ key]
    plain_before, enc_before, enc_before2 = key, seed ^ key, seed ^ 2
    body = bytes(0x51 + i * 7 for i in range((seed & 6) // 2)) + struct.pack('<I', len(data)) + data
    for b in body:
        e = b ^ ((enc_before2 + plain_before) & 0xFF)
        out.append(e)
        enc_before2, enc_before, plain_before = enc_before, e, b
    return ''.join(f'{b:02X}' for b in out)


def cfb_bytes(entries):
    """A compound file (MS-CFB, version 3) of the entries [(path, data)], data None for a storage; a storage
    stands before what is in it, path parts are joined with '/'."""
    FREE, END, FATSECT, NONE = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD, 0xFFFFFFFF
    nodes = [{'name': 'Root Entry', 'kind': 5, 'data': None, 'kids': [], 'left': NONE, 'right': NONE, 'child': NONE, 'red': False}]
    by_path = {'': 0}
    for path, data in entries:
        parent, _, name = path.rpartition('/')
        if len(name) > 31 or parent not in by_path or path in by_path:
            raise ValueError('compound file: bad entry ' + path)
        by_path[path] = len(nodes)
        nodes[by_path[parent]]['kids'].append(len(nodes))
        nodes.append({'name': name, 'kind': 1 if data is None else 2, 'data': data, 'kids': [], 'left': NONE, 'right': NONE,
                      'child': NONE, 'red': False})

    def tree(ids, depth, deepest):
        # the names of one storage as a search tree; the lowest, incomplete level is red (a red-black tree)
        if not ids:
            return NONE
        mid = len(ids) // 2
        me = nodes[ids[mid]]
        me['left'] = tree(ids[:mid], depth + 1, deepest)
        me['right'] = tree(ids[mid + 1:], depth + 1, deepest)
        me['red'] = depth == deepest
        return ids[mid]

    for node in nodes:
        if node['kids']:
            # shorter names first, then by their capital letters
            ids = sorted(node['kids'], key=lambda i: (len(nodes[i]['name'].encode('utf-16-le')), nodes[i]['name'].upper().encode('utf-16-be')))
            count = len(ids)
            height = count.bit_length() - 1
            node['child'] = tree(ids, 0, height if count != (1 << (height + 1)) - 1 else -1)

    mini = bytearray()
    mini_fat = []
    big = []
    for node in nodes:
        data = node['data']
        if node['kind'] != 2:
            continue
        node['size'] = len(data)
        if not data:
            node['start'] = END
        elif len(data) < 4096:
            node['start'] = len(mini) // 64
            count = -(-len(data) // 64)
            mini_fat += [node['start'] + i + 1 for i in range(count - 1)] + [END]
            mini += data.ljust(count * 64, b'\0')
        else:
            big.append(node)
    n_dir = -(-len(nodes) // 4)
    n_mini_fat = -(-len(mini_fat) // 128)
    n_mini = -(-len(mini) // 512)
    n_big = sum(-(-n['size'] // 512) for n in big)
    n_fat = 1
    while n_fat * 128 < n_fat + n_dir + n_mini_fat + n_mini + n_big:
        n_fat += 1
    if n_fat > 109:
        raise ValueError('compound file: too large')
    fat = [FATSECT] * n_fat
    sectors = []

    def chain(data, count):
        first = len(fat)
        fat.extend([first + i + 1 for i in range(count - 1)] + [END])
        sectors.append(bytes(data).ljust(count * 512, b'\0'))
        return first

    dir_at = chain(b'', n_dir)                    # filled in below, once every start is known
    mini_fat_at = chain(b''.join(struct.pack('<I', v) for v in mini_fat).ljust(n_mini_fat * 512, b'\xff'), n_mini_fat) if n_mini_fat else END
    nodes[0]['start'] = chain(mini, n_mini) if n_mini else END
    nodes[0]['size'] = len(mini)
    for node in big:
        node['start'] = chain(node['data'], -(-node['size'] // 512))
    directory = bytearray()
    for node in nodes:
        name = node['name'].encode('utf-16-le')
        directory += name.ljust(64, b'\0') + struct.pack('<HBB', len(name) + 2, node['kind'], 0 if node['red'] else 1)
        directory += struct.pack('<III', node['left'], node['right'], node['child']) + bytes(16 + 4 + 8 + 8)
        directory += struct.pack('<IQ', node.get('start', 0), node.get('size', 0))
    while len(directory) % 512:
        directory += bytes(64) + struct.pack('<HBB', 0, 0, 0) + struct.pack('<III', NONE, NONE, NONE) + bytes(16 + 4 + 8 + 8 + 4 + 8)
    sectors[0] = bytes(directory)
    head = bytes.fromhex('D0CF11E0A1B11AE1') + bytes(16) + struct.pack('<HHHHH', 0x3E, 3, 0xFFFE, 9, 6) + bytes(6)
    head += struct.pack('<IIIIIIIII', 0, n_fat, dir_at, 0, 4096, mini_fat_at, n_mini_fat, END, 0)
    head += b''.join(struct.pack('<I', i) for i in range(n_fat)) + b'\xff' * (4 * (109 - n_fat))
    fat += [FREE] * (n_fat * 128 - len(fat))
    return head + b''.join(struct.pack('<I', v) for v in fat) + b''.join(sectors)


def vba_project(docs, source_dir=None):
    """The macro project for a workbook whose parts have the code names of docs: [(name, 'wb' | 'ws' | 'cs')]."""
    source_dir = Path(source_dir) if source_dir else HOME / 'scripts' / 'vba'
    modules = []                                   # (name, kind, source): kind 0 module, 1 class, 3 workbook or sheet
    for name, what in docs:
        if not PLAIN_NAME.fullmatch(name):
            raise ValueError('module name not in plain letters: ' + name)
        modules.append((name, 3, f'Attribute VB_Name = "{name}"\r\nAttribute VB_Base = "{VBA_DOC_BASE[what]}"\r\n'
                        'Attribute VB_GlobalNameSpace = False\r\nAttribute VB_Creatable = False\r\n'
                        'Attribute VB_PredeclaredId = True\r\nAttribute VB_Exposed = True\r\n'
                        'Attribute VB_TemplateDerived = False\r\nAttribute VB_Customizable = True\r\n'))
    for file in VBA_MODULES:
        path = source_dir / file
        if not path.is_file():
            raise UserError(T('pyNoVba', str(path)))
        code = path.read_bytes().decode('ascii').replace('\r\n', '\n').replace('\n', '\r\n')
        name = path.stem
        if path.suffix == '.bas':
            modules.append((name, 0, f'Attribute VB_Name = "{name}"\r\n' + code))
        else:
            modules.append((name, 1, f'Attribute VB_Name = "{name}"\r\nAttribute VB_Base = "0{{FCFB3D2A-A0FA-1068-A738-08002B3371B5}}"\r\n'
                            'Attribute VB_GlobalNameSpace = False\r\nAttribute VB_Creatable = False\r\n'
                            'Attribute VB_PredeclaredId = False\r\nAttribute VB_Exposed = False\r\n'
                            'Attribute VB_TemplateDerived = False\r\nAttribute VB_Customizable = False\r\n' + code))

    def rec(kind, data=b''):
        return struct.pack('<HI', kind, len(data)) + data

    def wide(s):
        return s.encode('utf-16-le')

    d = rec(0x01, struct.pack('<I', 3)) + rec(0x02, struct.pack('<I', 0x0409)) + rec(0x14, struct.pack('<I', 0x0409))
    d += rec(0x03, struct.pack('<H', 1252)) + rec(0x04, b'VBAProject') + rec(0x05) + rec(0x40) + rec(0x06) + rec(0x3D)
    d += rec(0x07, struct.pack('<I', 0)) + rec(0x08, struct.pack('<I', 0))
    d += struct.pack('<HIIH', 0x09, 4, 0x6532A1B4, 0x0C) + rec(0x0C) + rec(0x3C)
    for name, lib in VBA_REFS:
        n, l = name.encode('ascii'), lib.encode('ascii')
        d += rec(0x16, n) + rec(0x3E, wide(name)) + struct.pack('<HII', 0x0D, 4 + len(l) + 6, len(l)) + l + struct.pack('<IH', 0, 0)
    d += rec(0x0F, struct.pack('<H', len(modules))) + rec(0x13, struct.pack('<H', 0xFFFF))
    for name, kind, _source in modules:
        n = name.encode('ascii')
        d += rec(0x19, n) + rec(0x47, wide(name)) + rec(0x1A, n) + rec(0x32, wide(name)) + rec(0x1C) + rec(0x48)
        d += rec(0x31, struct.pack('<I', 0)) + rec(0x1E, struct.pack('<I', 0)) + rec(0x2C, struct.pack('<H', 0xFFFF))
        d += rec(0x21 if kind == 0 else 0x22) + (rec(0x28) if kind == 1 else b'') + rec(0x2B)
    d += struct.pack('<HI', 0x10, 0)

    project_id = '{' + str(uuid.uuid4()).upper() + '}'
    p = f'ID="{project_id}"\r\n'
    for name, kind, _source in modules:
        p += {0: f'Module={name}\r\n', 1: f'Class={name}\r\n', 3: f'Document={name}/&H00000000\r\n'}[kind]
    p += 'Name="VBAProject"\r\nHelpContextID="0"\r\nVersionCompatible32="393222000"\r\n'
    p += f'CMG="{ovba_encrypt(bytes(4), project_id, 0x3A)}"\r\nDPB="{ovba_encrypt(bytes(1), project_id, 0x74)}"\r\n'
    p += f'GC="{ovba_encrypt(bytes([0xFF]), project_id, 0xAE)}"\r\n'
    p += '\r\n[Host Extender Info]\r\n&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000\r\n\r\n[Workspace]\r\n'
    p += ''.join(f'{name}=0, 0, 0, 0, C\r\n' for name, _kind, _source in modules)
    names = b''.join(name.encode('ascii') + b'\0' + wide(name) + b'\0\0' for name, _kind, _source in modules) + b'\0\0'

    entries = [('VBA', None), ('VBA/dir', ovba_compress(d)), ('VBA/_VBA_PROJECT', bytes([0xCC, 0x61, 0xFF, 0xFF, 0, 0, 0]))]
    for name, _kind, source in modules:
        raw = source.encode('ascii')
        packed = ovba_compress(raw)
        if ovba_decompress(packed) != raw:
            raise ValueError('macro project: the source of ' + name + ' does not come back as it went in')
        entries.append(('VBA/' + name, packed))
    entries += [('PROJECT', p.encode('ascii')), ('PROJECTwm', names)]
    return cfb_bytes(entries)


def code_names(book):
    """Gives the workbook and every sheet a code name in plain letters (one it has in plain letters stays) and
    returns them for vba_project. A workbook without macros loses nothing: nothing refers to these names."""
    def with_name(xml, tag, name, before):
        m = re.search(r'<((?:\w+:)?)' + tag + r'\b([^>]*?)(/?)>', xml)
        if m:
            attrs = re.sub(r'\scodeName\s*=\s*(?:"[^"]*"|\'[^\']*\')', '', m.group(2))
            return xml[:m.start()] + f'<{m.group(1)}{tag} codeName="{name}"{attrs}{m.group(3)}>' + xml[m.end():]
        root = re.search(r'<((?:\w+:)?)(?:workbook|worksheet|chartsheet)\b[^>]*>', xml)
        at = root.end()
        if before:
            nxt = re.search(r'<(?:\w+:)?(?:' + '|'.join(before) + r')\b', xml[at:])
            if nxt:
                at += nxt.start()
        return xml[:at] + f'<{root.group(1)}{tag} codeName="{name}"/>' + xml[at:]

    book.xml = with_name(book.xml, 'workbookPr', 'ThisWorkbook', ('workbookProtection', 'bookViews', 'sheets'))
    docs = [('ThisWorkbook', 'wb')]
    used = {'thisworkbook'}
    found = []
    for s in book.sheets:
        what = 'ws' if s['kind'] == REL_SHEET else ('cs' if s['kind'].endswith('/chartsheet') else '')
        if not what or s['part'] not in book.p.parts:
            continue
        xml = book.p.text(s['part'])
        m = re.search(r'<(?:\w+:)?sheetPr\b[^>]*?\scodeName\s*=\s*["\']([^"\']*)["\']', xml)
        name = m.group(1) if m else ''
        if not PLAIN_NAME.fullmatch(name) or name.lower() in used:
            name = ''
        used.add(name.lower())
        found.append([s, xml, name, what])
    n = 0
    for item in found:
        s, xml, name, what = item
        while not name:
            n += 1
            name = ('Chart' if what == 'cs' else 'Sheet') + str(n)
            if name.lower() in used:
                name = ''
        used.add(name.lower())
        new = with_name(xml, 'sheetPr', name, None)
        if new != xml:
            book.p.put(s['part'], new)
        docs.append((name, what))
    return docs


def text_style(package):
    """The number of a cell format "text" in the styles of the workbook (added when it is not there)."""
    name = package.find('xl/styles.xml')
    if not name:
        return 0
    xml = package.text(name)
    m = re.search(r'<(\w+:)?cellXfs\b([^>]*)>(.*?)</(\w+:)?cellXfs\s*>', xml, re.S)
    if not m:
        return 0
    pre = m.group(1) or ''
    count = len(re.findall(r'<(?:\w+:)?xf\b', m.group(3)))
    attrs = re.sub(r'\scount\s*=\s*["\']\d+["\']', '', m.group(2))
    body = m.group(3) + f'<{pre}xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
    package.put(name, xml[:m.start()] + f'<{pre}cellXfs count="{count + 1}"{attrs}>{body}</{pre}cellXfs>' + xml[m.end():])
    return count


def data_sheet_xml(rows, style):
    """The data sheet: rows = [[text, ...]]; every cell is a text."""
    out = [f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="{NS_MAIN}">'
           '<sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/>'
           f'<cols><col min="1" max="16384" width="9" style="{style}"/></cols><sheetData>']
    for r, row in enumerate(rows, 1):
        if not row:
            continue
        out.append(f'<row r="{r}">')
        for c, value in enumerate(row, 1):
            if value is None or value == '':
                continue
            out.append(f'<c r="{col_name(c)}{r}" s="{style}" t="inlineStr"><is><t xml:space="preserve">{xml_text(value)}</t></is></c>')
        out.append('</row>')
    out.append('</sheetData></worksheet>')
    return ''.join(out)


def row_heights(xml):
    """(default height of a row in points, {row: height}) of a worksheet."""
    m = re.search(r'<(?:\w+:)?sheetFormatPr\b[^>]*?\bdefaultRowHeight\s*=\s*["\']([\d.]+)["\']', xml)
    default = float(m.group(1)) if m else 15.0
    rows = {}
    for m in re.finditer(r'<(?:\w+:)?row\b([^>]*)>', xml):
        r = re.search(r'\br\s*=\s*["\'](\d+)["\']', m.group(1))
        h = re.search(r'\bht\s*=\s*["\']([\d.]+)["\']', m.group(1))
        if r and h:
            rows[int(r.group(1))] = 0.0 if re.search(r'\bhidden\s*=\s*["\'](1|true)["\']', m.group(1)) else float(h.group(1))
    return default if default > 0 else 15.0, rows


def text_width(s, size):
    """About how wide a text is, in points (wide letters such as Korean count a full square)."""
    return sum(size * (1.0 if ord(ch) >= 0x1100 else 0.56) for ch in s)


def area_xml(n, title, w_pt, h_pt, col, row, rid, first_id, hint):
    """The picture of a page on the sheet: a rectangle filled with the picture and, on it, the hint label, as
    one group "htmlArea<n>" that calls XlHtml_Click (the same shapes html2xl.ps1 makes)."""
    emu = lambda pt: int(round(pt * 12700))
    w, h = emu(w_pt), emu(h_pt)
    anchor = (f'<xdr:oneCellAnchor><xdr:from><xdr:col>{col - 1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row - 1}</xdr:row>'
              f'<xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="{w}" cy="{h}"/>')
    descr = xml_attr('HTML: ' + title)

    def picture(sid, name, with_descr):
        return (f'<xdr:sp macro="XlHtml_Click" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{sid}" name="{name}"'
                + (f' descr="{descr}"' if with_descr else '') + '/><xdr:cNvSpPr>'
                + ('<a:spLocks noChangeAspect="1"/>' if with_descr else '') + '</xdr:cNvSpPr></xdr:nvSpPr>'
                f'<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{w}" cy="{h}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
                f'<a:blipFill><a:blip xmlns:r="{NS_REL}" r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>'
                '<a:ln><a:noFill/></a:ln></xdr:spPr><xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip" rtlCol="0" anchor="t"/>'
                '<a:lstStyle/><a:p><a:endParaRPr lang="en-US" sz="1100"/></a:p></xdr:txBody></xdr:sp>')

    if not hint or w_pt < 260 or h_pt < 60:
        return anchor + picture(first_id, f'htmlArea{n}', True) + '<xdr:clientData/></xdr:oneCellAnchor>', first_id + 1
    lw, lh, wrap = text_width(hint, 9) + 20, 18.0, 'none'
    if lw > w_pt - 16:
        lines = int(lw // (w_pt - 36)) + 1
        lw, lh, wrap = w_pt - 16, 6 + 12.5 * lines, 'square'
    lx, ly = w_pt - lw - 8, h_pt - lh - 8
    label = (f'<xdr:sp macro="XlHtml_Click" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{first_id + 2}" name="htmlHint{n}"/><xdr:cNvSpPr/></xdr:nvSpPr>'
             f'<xdr:spPr><a:xfrm><a:off x="{emu(lx)}" y="{emu(ly)}"/><a:ext cx="{emu(lw)}" cy="{emu(lh)}"/></a:xfrm>'
             '<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 50000"/></a:avLst></a:prstGeom>'
             '<a:solidFill><a:srgbClr val="111827"><a:alpha val="82000"/></a:srgbClr></a:solidFill><a:ln><a:noFill/></a:ln></xdr:spPr>'
             f'<xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip" wrap="{wrap}" lIns="114300" tIns="38100" rIns="114300" bIns="38100" rtlCol="0" anchor="ctr"/>'
             '<a:lstStyle/><a:p><a:pPr algn="l"/><a:r><a:rPr lang="en-US" sz="900"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr>'
             f'<a:t>{xml_text(hint)}</a:t></a:r></a:p></xdr:txBody></xdr:sp>')
    group = (f'<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="{first_id}" name="htmlArea{n}" descr="{descr}"/><xdr:cNvGrpSpPr>'
             '<a:grpSpLocks noChangeAspect="1"/></xdr:cNvGrpSpPr></xdr:nvGrpSpPr>'
             f'<xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{w}" cy="{h}"/><a:chOff x="0" y="0"/><a:chExt cx="{w}" cy="{h}"/></a:xfrm></xdr:grpSpPr>'
             + picture(first_id + 1, f'htmlPic{n}', False) + label + '</xdr:grpSp>')
    return anchor + group + '<xdr:clientData/></xdr:oneCellAnchor>', first_id + 3


def add_area(package, sheet_part, n, title, png, w_pt, h_pt, col, row, hint, fluid):
    """Puts the picture of page n on a sheet (into its drawing, which is made when the sheet has none)."""
    image = package.free_name('xl/media/xlhtml{}.png')
    package.put(image, png)
    package.add_type(extension='png', kind='image/png')
    drawing = next((t for _i, kind, t, ext in package.rels(sheet_part) if kind == REL_DRAWING and not ext), None)
    drawing = package.find(drawing) if drawing else None
    if drawing:
        xml = package.text(drawing)
    else:
        drawing = package.free_name('xl/drawings/drawing{}.xml')
        xml = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="{NS_XDR}" xmlns:a="{NS_A}"></xdr:wsDr>'
        package.add_type(drawing, CT_DRAWING)
        rid = package.add_rel(sheet_part, REL_DRAWING, os.path.relpath(drawing, os.path.dirname(sheet_part)).replace(os.sep, '/'))
        sheet = package.text(sheet_part)
        pre = prefix_of(top_children(sheet)[0])
        package.put(sheet_part, insert_child(sheet, f'<{pre}drawing xmlns:r="{NS_REL}" r:id="{rid}"/>', AFTER_DRAWING))
    rid = package.add_rel(drawing, REL_IMAGE, os.path.relpath(image, os.path.dirname(drawing)).replace(os.sep, '/'))
    ids = [int(i) for i in re.findall(r'<(?:\w+:)?cNvPr\b[^>]*?\bid\s*=\s*["\'](\d+)["\']', xml)]
    area, _next = area_xml(n, title, w_pt, h_pt, col, row, rid, max(ids + [1]) + 1, hint)
    if fluid:
        area = area.replace('<a:grpSpLocks noChangeAspect="1"/>', '<a:grpSpLocks/>').replace('<a:spLocks noChangeAspect="1"/>', '')
    # the drawing of another program may use other prefixes: this piece names its own
    area = area.replace('<xdr:oneCellAnchor>', f'<xdr:oneCellAnchor xmlns:xdr="{NS_XDR}" xmlns:a="{NS_A}">', 1)
    root, _kids, end = top_children(xml)
    if root.group(4) == '/':
        name = root.group(2)
        xml = xml[:root.end() - 2].rstrip() + '>' + f'</{name}>'
        root, _kids, end = top_children(xml)
    package.put(drawing, xml[:end] + area + xml[end:])


# ---- the cells as the workbook holds them (for the picture of a page linked with cells) -------------------
# On the sheet (Windows) and in the browser (Mac) the workbook itself tells the page the values of the cells.
# This builder has no Excel to ask: for the still picture it reads the values the workbook file holds (what
# Excel last calculated) and writes them the way the code of the workbook would (see ReadCode in modXlHtml.bas).
# Shown texts follow the usual number formats; an unusual format shows the plain number in the picture only.
RS, US, GS = '\x1e', '\x1f', '\x1d'
BUILTIN_FORMATS = {0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 9: '0%', 10: '0.00%', 11: '0.00E+00',
                   12: '# ?/?', 13: '# ??/??', 14: 'yyyy-mm-dd', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM',
                   19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss', 22: 'yyyy-mm-dd h:mm', 37: '#,##0 ;(#,##0)', 38: '#,##0 ;(#,##0)',
                   39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;(#,##0.00)', 41: '#,##0', 42: '#,##0', 43: '#,##0.00', 44: '#,##0.00',
                   45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mm:ss.0', 48: '##0.0E+0', 49: '@'}
DATE_IDS = set(range(14, 23)) | set(range(27, 37)) | set(range(45, 48)) | set(range(50, 59))


def xml_value(s):
    s = htmllib.unescape(s)
    return re.sub(r'_x([0-9A-Fa-f]{4})_', lambda m: chr(int(m.group(1), 16)), s)


def clean_text(s):
    return re.sub('[\x1d\x1e\x1f\t]', ' ', str(s))


def format_sections(fmt):
    out, cur, i = [], '', 0
    while i < len(fmt):
        ch = fmt[i]
        if ch == '"':
            j = fmt.find('"', i + 1)
            j = len(fmt) - 1 if j < 0 else j
            cur += fmt[i:j + 1]
            i = j + 1
            continue
        if ch == '\\' and i + 1 < len(fmt):
            cur += fmt[i:i + 2]
            i += 2
            continue
        if ch == ';':
            out.append(cur)
            cur = ''
        else:
            cur += ch
        i += 1
    out.append(cur)
    return out


def is_date_format(fmt):
    bare = re.sub(r'"[^"]*"|\\.|\[[^\]]*\]', '', fmt)
    return re.search(r'[ymdhs]', bare, re.I) is not None and 'General' not in fmt


def general_text(v):
    if v == int(v) and abs(v) < 1e11:
        return str(int(v))
    s = f'{v:.10g}'
    return s.upper() if 'e' in s else s


def format_number(v, fmt):
    """A number the way Excel shows it, for the formats most sheets use. None: not one of them."""
    if not fmt or fmt == 'General':
        return general_text(v)
    sections = format_sections(fmt)
    sec, neg = sections[0], v < 0
    if v < 0 and len(sections) > 1:
        sec, v, neg = sections[1], -v, False
    elif v == 0 and len(sections) > 2:
        sec = sections[2]
    before, after, digits, i, seen = '', '', '', 0, False
    while i < len(sec):
        ch = sec[i]
        lit = None
        if ch == '"':
            j = sec.find('"', i + 1)
            j = len(sec) if j < 0 else j
            lit, i = sec[i + 1:j], j + 1
        elif ch == '\\' and i + 1 < len(sec):
            lit, i = sec[i + 1], i + 2
        elif ch == '_' and i + 1 < len(sec):
            lit, i = ' ', i + 2
        elif ch == '*' and i + 1 < len(sec):
            lit, i = '', i + 2
        elif ch == '[':
            j = sec.find(']', i)
            j = len(sec) - 1 if j < 0 else j
            m = re.match(r'\[\$([^\-\]]*)', sec[i:j + 1])
            lit, i = (m.group(1) if m else ''), j + 1
        elif ch in '0#?.,':
            digits += ch
            seen = True
            i += 1
            continue
        elif ch == '%':
            lit, i = '%', i + 1
            v *= 100
        elif ch in 'Ee@' or ch == '/':
            return None
        else:
            lit, i = ch, i + 1
        if seen:
            after += lit
        else:
            before += lit
    if not digits:
        return (before + after) or None
    while digits.endswith(','):
        digits, v = digits[:-1], v / 1000
    whole, _, frac = digits.partition('.')
    places = len(re.sub(r'[^0#?]', '', frac))
    text = f'{abs(v):.{places}f}'
    ipart, _, fpart = text.partition('.')
    if frac and fpart:
        keep = len(frac.replace(',', '').rstrip('#'))
        fpart = fpart[:keep] + fpart[keep:].rstrip('0')
    need = whole.count('0')
    ipart = ipart.lstrip('0').rjust(need, '0') if need or ipart.strip('0') else ''
    if ',' in whole and ipart:
        ipart = f'{int(ipart):,}'.rjust(0)
        if len(ipart.replace(',', '')) < need:
            ipart = ipart.replace(',', '').rjust(need, '0')
    number = ipart + ('.' + fpart if fpart else '')
    if neg or (v < 0 and len(sections) == 1):
        number = '-' + number
    return before + number + after


def serial_date(v):
    whole = int(v // 1)
    seconds = int(round((v - whole) * 86400))
    if seconds >= 86400:
        whole, seconds = whole + 1, 0
    # the calendar of Excel counts a 29 February 1900 that never was
    day = datetime.datetime(1899, 12, 30) + datetime.timedelta(days=whole if whole >= 61 else whole + 1, seconds=seconds)
    return day


class Cells:
    def __init__(self, package, book):
        self.p, self.book = package, book
        self.strings = self.formats = self.xfs = self.names = self.tables = None
        self.sheets = {}

    def load(self):
        p = self.p
        self.strings, self.formats, self.xfs, self.names, self.tables = [], dict(BUILTIN_FORMATS), [], {}, []
        name = p.find('xl/sharedStrings.xml')
        if name:
            for si in re.findall(r'<(?:\w+:)?si\b[^>]*>(.*?)</(?:\w+:)?si\s*>|<(?:\w+:)?si\b[^>]*/>', p.text(name), re.S):
                si = re.sub(r'<(?:\w+:)?rPh\b.*?</(?:\w+:)?rPh\s*>', '', si, flags=re.S)
                self.strings.append(''.join(xml_value(t) for t in re.findall(r'<(?:\w+:)?t\b[^>]*>(.*?)</(?:\w+:)?t\s*>', si, re.S)))
        name = p.find('xl/styles.xml')
        if name:
            xml = p.text(name)
            for m in re.finditer(r'<(?:\w+:)?numFmt\b([^>]*)/?>', xml):
                i = re.search(r'\bnumFmtId\s*=\s*"(\d+)"', m.group(1))
                c = re.search(r'\bformatCode\s*=\s*"([^"]*)"', m.group(1))
                if i and c:
                    self.formats[int(i.group(1))] = htmllib.unescape(c.group(1))
            m = re.search(r'<(?:\w+:)?cellXfs\b[^>]*>(.*?)</(?:\w+:)?cellXfs\s*>', xml, re.S)
            for xf in re.finditer(r'<(?:\w+:)?xf\b([^>]*)', m.group(1) if m else ''):
                i = re.search(r'\bnumFmtId\s*=\s*"(\d+)"', xf.group(1))
                self.xfs.append(int(i.group(1)) if i else 0)
        for m in re.finditer(r'<(?:\w+:)?definedName\b([^>]*)>([^<]*)</', self.book.xml):
            n = re.search(r'\bname\s*=\s*"([^"]*)"', m.group(1))
            local = re.search(r'\blocalSheetId\s*=\s*"(\d+)"', m.group(1))
            if n:
                self.names[(htmllib.unescape(n.group(1)).lower(), int(local.group(1)) if local else -1)] = htmllib.unescape(m.group(2))
        for index, s in enumerate(self.book.sheets):
            if s['kind'] != REL_SHEET or s['part'] not in p.parts:
                continue
            for _rid, kind, target, ext in p.rels(s['part']):
                part = p.find(target) if not ext and kind.endswith('/table') else None
                if part:
                    head = re.search(r'<(?:\w+:)?table\b([^>]*)>', p.text(part))
                    a = dict(re.findall(r'(\w+)\s*=\s*"([^"]*)"', head.group(1))) if head else {}
                    box = self.box(a.get('ref', ''))
                    if box:
                        r1, c1, r2, c2 = box
                        r2 -= int(a.get('totalsRowCount', '0') or 0)
                        self.tables.append({'names': {htmllib.unescape(a.get(k, '')).lower() for k in ('name', 'displayName')},
                                            'sheet': index, 'box': (r1, c1, r2, c2)})

    @staticmethod
    def box(ref):
        m = re.fullmatch(r'\$?([A-Za-z]{1,3})\$?(\d{1,7})(?::\$?([A-Za-z]{1,3})\$?(\d{1,7}))?', ref.strip())
        if not m:
            return None
        r1, c1 = int(m.group(2)), col_number(m.group(1))
        r2, c2 = (int(m.group(4)), col_number(m.group(3))) if m.group(3) else (r1, c1)
        return min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)

    def sheet(self, index):
        if index not in self.sheets:
            cells = {}
            xml = self.p.text(self.book.sheets[index]['part'])
            for m in re.finditer(r'<(?:\w+:)?c\b([^>]*?)(?:/>|>(.*?)</(?:\w+:)?c\s*>)', xml, re.S):
                a = dict(re.findall(r'(\w+)\s*=\s*"([^"]*)"', m.group(1)))
                box = self.box(a.get('r', ''))
                if not box:
                    continue
                body, kind = m.group(2) or '', a.get('t', 'n')
                v = re.search(r'<(?:\w+:)?v\b[^>]*>(.*?)</(?:\w+:)?v\s*>', body, re.S)
                raw = xml_value(v.group(1)) if v else None
                value = None
                try:
                    if kind == 's' and raw is not None:
                        value = ('s', self.strings[int(raw)])
                    elif kind == 'inlineStr':
                        value = ('s', ''.join(xml_value(t) for t in re.findall(r'<(?:\w+:)?t\b[^>]*>(.*?)</(?:\w+:)?t\s*>', body, re.S)))
                    elif kind == 'str' and raw is not None:
                        value = ('s', raw)
                    elif kind == 'b' and raw is not None:
                        value = ('b', raw.strip() in ('1', 'true'))
                    elif kind == 'e' and raw is not None:
                        value = ('x', raw)
                    elif raw is not None and raw.strip() != '':
                        value = ('n', float(raw))
                except (ValueError, IndexError):
                    value = None
                if value and not (value[0] == 's' and value[1] == ''):
                    cells[(box[0], box[1])] = (value[0], value[1], int(a.get('s', '0') or 0))
            self.sheets[index] = cells
        return self.sheets[index]

    def resolve(self, addr, page_sheet, depth=0):
        """An address the way a page writes it -> (index of the sheet, (row1, col1, row2, col2)), or None."""
        addr = addr.strip()
        if not addr or len(addr) > 400 or depth > 3:
            return None
        k = addr.rfind('!')
        if k > 0:
            name = addr[:k]
            if len(name) > 2 and name[0] == "'" and name[-1] == "'":
                name = name[1:-1].replace("''", "'")
            index = self.book.sheet_index(name)
            box = self.box(addr[k + 1:])
            return (index, box) if index >= 0 and box and self.book.sheets[index]['kind'] == REL_SHEET else None
        box = self.box(addr)
        if box:
            return page_sheet, box
        low = addr.lower()
        target = self.names.get((low, page_sheet)) or self.names.get((low, -1))
        if target:
            return self.resolve(target, page_sheet, depth + 1) if '!' in target else None
        for t in self.tables:
            if low in t['names']:
                return t['sheet'], t['box']
        return None

    def region(self, index, box):
        """The whole list around a cell: its table, or the block of filled cells it is in."""
        r1, c1, r2, c2 = box
        for t in self.tables:
            b = t['box']
            if t['sheet'] == index and b[0] <= r1 <= b[2] and b[1] <= c1 <= b[3]:
                return b
        if (r1, c1) != (r2, c2):
            return box
        cells = self.sheet(index)
        grown = True
        while grown and (r2 - r1) < 5000 and (c2 - c1) < 500:
            grown = False
            if r1 > 1 and any((r1 - 1, c) in cells for c in range(max(1, c1 - 1), c2 + 2)):
                r1, grown = r1 - 1, True
            if any((r2 + 1, c) in cells for c in range(max(1, c1 - 1), c2 + 2)):
                r2, grown = r2 + 1, True
            if c1 > 1 and any((r, c1 - 1) in cells for r in range(max(1, r1 - 1), r2 + 2)):
                c1, grown = c1 - 1, True
            if any((r, c2 + 1) in cells for r in range(max(1, r1 - 1), r2 + 2)):
                c2, grown = c2 + 1, True
        return r1, c1, r2, c2

    def codes(self, cell):
        """(the value, the shown text) of a cell, as the codes the page script reads."""
        if cell is None:
            return 'e', 's'
        kind, value, style = cell
        if kind == 's':
            return 's' + clean_text(value), 's' + clean_text(value)
        if kind == 'b':
            return ('b1', 'sTRUE') if value else ('b0', 'sFALSE')
        if kind == 'x':
            return 'x' + clean_text(value), 's' + clean_text(value)
        fid = self.xfs[style] if style < len(self.xfs) else 0
        fmt = self.formats.get(fid, 'General')
        plain = general_text(value)
        if fid in DATE_IDS or (fid not in BUILTIN_FORMATS and is_date_format(fmt)) or (fid in BUILTIN_FORMATS and fid >= 14 and is_date_format(fmt)):
            try:
                day = serial_date(value)
            except (OverflowError, ValueError):
                return 'n' + plain, 's' + plain
            text = f'{day:%Y-%m-%d}' if value == int(value) else (f'{day:%H:%M:%S}' if value < 1 else f'{day:%Y-%m-%d %H:%M}')
            return f'd{day:%Y-%m-%dT%H:%M:%S}', 's' + text
        number = repr(value) if value != int(value) or abs(value) >= 1e15 else str(int(value))
        shown = None
        with contextlib.suppress(Exception):
            shown = format_number(value, fmt)
        return 'n' + number, 's' + clean_text(shown if shown is not None else plain)

    def code(self, key, page_sheet):
        """What the workbook would answer for one "<how>|<cells>" of a page; None when it cannot be told here."""
        if self.strings is None:
            self.load()
        mode, _, addr = key.partition('|')
        found = self.resolve(addr, page_sheet)
        if not found:
            return None
        index, box = found
        if 'r' in mode:
            box = self.region(index, box)
        r1, c1, r2, c2 = box
        nr, nc = r2 - r1 + 1, c2 - c1 + 1
        if nr * nc > 20000:
            return None
        cells = self.sheet(index)
        head = f'{nr}{US}{nc}'
        if 'm' in mode:
            address = f'{col_name(c1)}{r1}' + ('' if (r1, c1) == (r2, c2) else f':{col_name(c2)}{r2}')
            head += f"{US}{address}{US}{clean_text(self.book.sheets[index]['name'])}{US}{r1}{US}"
        vrows, trows = [head], [head]
        for r in range(r1, r2 + 1):
            pair = [self.codes(cells.get((r, c))) for c in range(c1, c2 + 1)]
            vrows.append(US.join(p[0] for p in pair))
            trows.append(US.join(p[1] for p in pair))
        vcode, tcode = RS.join(vrows), RS.join(trows)
        if 'b' in mode:
            return vcode + GS + tcode
        return tcode if 't' in mode else vcode

    def snapshot(self, keys, page_sheet):
        """The file xl-snapshot.js for a page: the values of the cells it uses."""
        out = {}
        for key in keys:
            with contextlib.suppress(Exception):
                code = self.code(key, page_sheet)
                if code is not None:
                    out[key] = code
        return ('window.__xlSnapshot=' + json.dumps(out, ensure_ascii=True, separators=(',', ':')) + ';').encode('ascii') if out else None


def check_xml(package, names):
    for name in names:
        if name in package.parts:
            try:
                ElementTree.fromstring(package.parts[name])
            except ElementTree.ParseError as e:
                raise RuntimeError(f'{name}: {e}')


# ---- build --------------------------------------------------------------------------------------------------
def parse_cell(text, book):
    """'B2' or 'Sheet!B2' -> (index of the sheet or None, column, row)."""
    m = re.fullmatch(r'(?:(.+)!)?\$?([A-Za-z]{1,3})\$?(\d{1,7})', text)
    if not m:
        raise UserError(T('badCell', text))
    index = None
    if m.group(1):
        name = m.group(1)
        if len(name) > 1 and name[0] == "'" and name[-1] == "'":
            name = name[1:-1].replace("''", "'")
        index = book.sheet_index(name)
        if index < 0 or book.sheets[index]['kind'] != REL_SHEET:
            raise UserError(T('noSheet', name))
    col, row = col_number(m.group(2)), int(m.group(3))
    if col > 16384 or row < 1 or row > 1048576:
        raise UserError(T('badCell', text))
    return index, col, row


def deliver(data_file, out):
    """Writes the result; a file that already has the name is kept next to it under another name."""
    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    backup = None
    if out.exists():
        backup = out.with_name(f"{out.stem} (before {datetime.datetime.now():%Y%m%d-%H%M%S}){out.suffix}")
        shutil.copy2(out, backup)
    shutil.copyfile(data_file, out)
    return out, backup


def build(args):
    sources = [s.strip().strip('"') for s in args.html if s and s.strip()]
    if not sources:
        say(T('pyUsage'))
        return 2
    if args.page:
        raise UserError(T('pyNoPage'))
    cwd = os.getcwd()

    # ---- 1. the pages
    say(T('pyStep1'))
    pages = []
    for src in sources:
        if not re.match(r'https?://', src, re.I):
            src = os.path.abspath(os.path.join(cwd, os.path.expanduser(src)))
            if not os.path.exists(src):
                raise UserError(T('noFile', src))
        b = read_bundle(src, args.whole_folder, args.link)
        if b.bytes > 200 * 1048576:
            raise UserError(T('tooBig', size_text(b.bytes)))
        pages.append(b)
        say('  ' + (T('pageUrl', b.title) if b.kind == 'url' else T('pageRead', b.title, len(b.files), size_text(b.bytes))))
    cw, ch = 1280, 720
    if args.canvas:
        m = re.fullmatch(r'\s*(\d{2,5})\s*[xX*,]\s*(\d{2,5})\s*', args.canvas)
        if not m:
            raise UserError(T('badCanvas', args.canvas))
        cw, ch = int(m.group(1)), int(m.group(2))
    if args.fluid:
        cw = ch = 0
    book_path = None
    if args.workbook:
        book_path = os.path.abspath(os.path.join(cwd, os.path.expanduser(args.workbook.strip().strip('"'))))
        if not os.path.isfile(book_path):
            raise UserError(T('noFile', book_path))
        if os.path.splitext(book_path)[1].lower() not in ('.xlsx', '.xlsm', '.xltx', '.xltm'):
            raise UserError(T('pyNotXlsx', os.path.basename(book_path)))
    if args.out:
        out_path = os.path.abspath(os.path.join(cwd, os.path.expanduser(args.out)))
    elif book_path:
        out_path = book_path
    elif pages[0].kind == 'url':
        out_path = os.path.join(cwd, 'web-page.xlsm')
    elif os.path.isdir(pages[0].source):
        out_path = pages[0].root + '.xlsm'
    else:
        out_path = pages[0].source
    if os.path.splitext(out_path)[1].lower() != '.xlsm':
        out_path = os.path.splitext(out_path)[0] + '.xlsm'
    cells = [c.strip() for c in (args.cell or '').split(',') if c.strip()]

    # ---- the workbook
    is_new = book_path is None
    package = new_package(T('sheetName')) if is_new else Package(book_path)
    book = Book(package)
    if book.sheet_index(DATA_SHEET) >= 0:
        raise UserError(T('pyHasPages'))
    if package.find('xl/vbaProject.bin') or any(kind == REL_VBA for _i, kind, _t, _e in package.rels(book.name)):
        raise UserError(T('foreignMacros'))
    for file in VBA_MODULES:
        if not (HOME / 'scripts' / 'vba' / file).is_file():
            raise UserError(T('pyNoVba', str(HOME / 'scripts' / 'vba' / file)))
    start = book.active_index()
    hint = '' if args.no_hint else (args.hint or T('hint'))

    places = []         # per page: sheet index, column, row, width, height (points), canvas
    home = None
    prev = None
    for i, b in enumerate(pages):
        w = args.width if args.width > 0 else 720.0
        h = args.height if args.height > 0 else (round(w * ch / cw, 2) if cw > 0 else 405.0)
        if i < len(cells):
            index, col, row = parse_cell(cells[i], book)
            if index is None:
                index = start
        elif prev:
            # below the page before it, two rows apart
            index, col = prev['sheet'], prev['col']
            default, custom = row_heights(package.text(book.sheets[index]['part']))
            left, row = prev['h'], prev['row']
            while left > 0.01 and row < 1048000:
                left -= custom.get(row, default)
                row += 1
            row += 1 if left > -0.01 else 0
            row += 1
        else:
            if home is None:
                if is_new:
                    home = 0
                else:
                    name = book.unique_name(T('sheetName'))
                    home = book.add_sheet(name, empty_sheet(gridlines=False), 'xl/worksheets/sheetXlHtml{}.xml', after=start)
                    start = start + 1 if home <= start else start
                    for q in places:
                        if q['sheet'] >= home:
                            q['sheet'] += 1
            index, col, row = home, 2, 2
        prev = {'sheet': index, 'col': col, 'row': row, 'w': w, 'h': h}
        places.append(prev)

    # ---- 2. the pages in a browser without a window
    browser = None if args.no_browser else chrome_path()
    say(T('pyStep2') if browser else T('pyStep2No'))
    looks = []
    cells_of_book = Cells(package, book)
    # (a browser's helper processes can hold a file of its profile for a moment after it has ended: a folder
    # that cannot be removed is left behind instead of failing the build)
    work = tempfile.mkdtemp(prefix='xlhtml-')
    try:
        for i, b in enumerate(pages):
            q = places[i]
            css_w = cw if cw > 0 else int(round(q['w'] * 96 / 72))
            css_h = ch if cw > 0 else int(round(q['h'] * 96 / 72))
            look = {'png': None, 'bg': None, 'keys': None, 'err': ''}
            if browser:
                look = look_at_page(browser, b, work, i + 1, css_w, css_h, args.settle_ms,
                                    None if is_new else (lambda keys, sheet=q['sheet']: cells_of_book.snapshot(keys, sheet)))
            if look['keys'] is None:
                look['keys'] = static_keys(b) if b.kind != 'url' else []
            look['stand_in'] = look['png'] is None
            if look['png'] is None:
                look['png'] = placeholder_png(q['w'] * 2, q['h'] * 2)
            looks.append(look)
    finally:
        shutil.rmtree(work, ignore_errors=True)

    # ---- 3. the workbook file
    say(T('pyStep3'))
    style = text_style(package)
    rows = [['xl-html', '1', str(len(pages)), uuid.uuid4().hex[:8], 'pic=keep' if args.keep_picture else ''],
            ['asset', 'bridge'] + split_cell_text(bridge_text(), 30000, 1)]
    snaps = []
    for i, b in enumerate(pages):
        n, q, look = i + 1, places[i], looks[i]
        meta = f"cw={cw};ch={ch};bg={look['bg'] or '#ffffff'};kind={b.kind};hash={b.hash}"
        rows.append(['page', str(n), b.title, meta, b.entry])
        for f in b.files:
            parts = split_cell_text(base64.b64encode(f['data']).decode('ascii'), 32000, 4)
            if len(parts) > 16000:
                raise UserError(T('tooBig', size_text(len(f['data']))))
            rows.append(['file', str(n), f['rel'], str(len(f['data'])), str(len(parts))] + parts)
        keys = look['keys'] if b.kind != 'url' else []
        for k in range(0, len(keys), 1898):
            snaps.append(['snap', str(n)] + keys[k:k + 1898])
        add_area(package, book.sheets[q['sheet']]['part'], n, b.title, look['png'], q['w'], q['h'], q['col'], q['row'], hint, cw == 0)
    rows += snaps
    book.add_sheet(DATA_SHEET, data_sheet_xml(rows, style), 'xl/worksheets/sheetXlHtmlData{}.xml', state='veryHidden')
    book.activate(places[0]['sheet'])
    docs = code_names(book)
    book.save()
    # the macro project, with a module for the workbook and for every sheet under those names
    vba_part = os.path.dirname(book.name) + '/vbaProject.bin'
    package.put(vba_part, vba_project(docs))
    package.add_type(vba_part, CT_VBA)
    package.add_rel(book.name, REL_VBA, 'vbaProject.bin')
    types = package.types()
    types, count = re.subn(r'(<Override\b[^>]*PartName\s*=\s*["\']/' + re.escape(book.name) + r'["\'][^>]*ContentType\s*=\s*["\'])[^"\']*(["\'])',
                           r'\g<1>' + CT_BOOK_MACRO + r'\2', types, flags=re.I)
    if not count:
        types = re.sub(r'<Override\b[^>]*PartName\s*=\s*["\']/' + re.escape(book.name) + r'["\'][^>]*/>', '', types, flags=re.I)
        types = types.replace('</Types>', f'<Override PartName="/{book.name}" ContentType="{CT_BOOK_MACRO}"/></Types>')
    package.put('[Content_Types].xml', types)
    check_xml(package, [n for n in package.parts if n.lower().endswith(('.xml', '.rels'))
                        and (n.startswith(('xl/drawings/', 'xl/worksheets/')) or n.count('/') < 2 or n.endswith('.rels'))])
    with tempfile.TemporaryDirectory(prefix='xlhtml-out-') as folder:
        staged = os.path.join(folder, 'build.xlsm')
        package.save(staged)
        final, backup = deliver(staged, out_path)

    # ---- result
    say('')
    say(T('done', str(final), size_text(final.stat().st_size)))
    if backup:
        say(T('backup', str(backup)))
    for i, b in enumerate(pages):
        q = places[i]
        say(T('pageLine', i + 1, b.title, book.sheets[q['sheet']]['name'], f"{col_name(q['col'])}{q['row']}", round(q['w']), round(q['h'])))
    say(T('pyNotChecked'))
    if not browser:
        say(T('pyNoBrowser'))
    else:
        for i, look in enumerate(looks):
            if look['stand_in']:
                say(T('pyPicOff', i + 1))
            if look['err']:
                say(T('pageErr', i + 1, look['err']))
    say(T('notes'))
    for i, b in enumerate(pages):
        n = i + 1
        if b.remote:
            say(T('noteRemote', n, len(b.remote), b.remote[0]))
        if b.missing:
            say(T('noteMissing', n, len(b.missing), b.missing[0]))
        if b.outside:
            say(T('noteOutside', n, len(b.outside), b.outside[0]))
        if b.non_ascii:
            say(T('noteNonAscii', n, len(b.non_ascii), b.non_ascii[0]))
        long = sorted((len(f['rel']) for f in b.files if len(f['rel']) > 170), reverse=True)
        if long:
            say(T('noteLong', n, len(long), long[0]))
        if b.needs_server:
            say(T('noteServer', n))
        if b.cells or looks[i]['keys']:
            say(T('noteCells', n, len(looks[i]['keys'])))
    say(T('pyNoteMac'))
    return 0


def main():
    parser = argparse.ArgumentParser(add_help=False)
    parser.add_argument('html', nargs='*')
    parser.add_argument('--out', '-Out', default='')
    parser.add_argument('--workbook', '-Workbook', default='')
    parser.add_argument('--cell', '-Cell', default='')
    parser.add_argument('--canvas', '-Canvas', default='')
    parser.add_argument('--width', '-Width', type=float, default=0)
    parser.add_argument('--height', '-Height', type=float, default=0)
    parser.add_argument('--fluid', '-Fluid', action='store_true')
    parser.add_argument('--whole-folder', '-WholeFolder', action='store_true')
    parser.add_argument('--link', '-Link', action='store_true')
    parser.add_argument('--keep-picture', '-KeepPicture', action='store_true')
    parser.add_argument('--page', '-Page', type=int, default=0)
    parser.add_argument('--settle-ms', '-SettleMs', type=int, default=1500)
    parser.add_argument('--hint', '-Hint', default='')
    parser.add_argument('--no-hint', '-NoHint', action='store_true')
    parser.add_argument('--lang', '-Lang', default='')
    parser.add_argument('--no-browser', action='store_true')
    parser.add_argument('--help', '-h', action='store_true')
    args = parser.parse_args()
    for stream in (sys.stdout, sys.stderr):
        with contextlib.suppress(Exception):
            stream.reconfigure(encoding='utf-8', errors='replace')
    load_text(args.lang)
    if args.help:
        say(T('pyUsage'))
        return 0
    try:
        return build(args)
    except UserError as e:
        say('')
        say(T('failed') + ' ' + str(e))
        return 1


if __name__ == '__main__':
    sys.exit(main())
