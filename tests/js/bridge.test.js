'use strict';
// scripts/js/xl-bridge.js under Node alone (no Excel, no browser, no packages):  node tests/js/bridge.test.js
// The page on the sheet (the port of WebView2, with a stand-in for the workbook) and the page in a browser
// (Mac, or a PC without the page engine: the values the workbook wrote next to the page).
var fakes = require('./fakes.js'), RS = fakes.RS, US = fakes.US, one = fakes.one, block = fakes.block;
var t = fakes.runner('bridge'), check = t.check;

// a list with headings H1.., n rows under them, as the VBA sends it for data-xl-table (values and texts,
// where it is; keep: only every keep-th row, as under a filter; bump: other numbers)
function list(n, nc, opt) {
  var v = [[]], x = [[]], nos = [1], r, c, rv, rx, num;
  opt = opt || {};
  for (c = 0; c < nc; c++) { v[0].push('sH' + (c + 1)); x[0].push('sH' + (c + 1)); }
  for (r = 1; r <= n; r++) {
    if (opt.keep && r % opt.keep) { continue; }
    rv = []; rx = [];
    for (c = 0; c < nc; c++) {
      if (c === 1) { rv.push('sitem ' + r); rx.push('sitem ' + r); continue; }
      num = r * 7 + c + (opt.bump || 0);
      rv.push('n' + num); rx.push('s' + num + ' won');
    }
    v.push(rv); x.push(rx); nos.push(r + 1);
  }
  return fakes.both(v, x, ['A1:' + String.fromCharCode(64 + nc) + (n + 1), 'Big', 1, opt.keep ? nos.join(',') : '']);
}
function rowsOf(tbl) { return tbl.kids('TBODY')[0].kids('TR'); }
function texts(tr) { return tr.kids('TD').concat(tr.kids('TH')).map(function (td) { return td.textContent; }).join('|'); }
function codeOf(msg) { return msg.split('\t').slice(2).join('\t'); }

t.test('long list', function () {
  var N = 2000, b = fakes.load({ live: true }), tbl, w = b.dom.walked;
  b.host.codes['bmrf|Big'] = list(N, 3);
  tbl = b.make('table', { 'data-xl-table': 'Big' }, b.doc.body);
  return b.run().then(function () {
    check('a list of 2,000 rows is drawn', rowsOf(tbl).length === N, rowsOf(tbl).length);
    // (once per row would be 2,000,000 here: that was half a second for 10,000 rows in a real browser)
    check('first drawing: the rows of the table are gone through a few times, not once for every row', w.rows <= 4 * N, w.rows);
    w.rows = 0;
    b.host.push('bmrf|Big', list(N, 3, { bump: 5 }));
    return b.run();
  }).then(function () {
    check('every value changes: the same', w.rows <= 4 * N, w.rows);
    check('... and the cells show the new texts', texts(rowsOf(tbl)[0]) === '12 won|item 1|14 won', texts(rowsOf(tbl)[0]));
    w.rows = 0;
    b.host.push('bmrf|Big', list(N, 3, { bump: 5, keep: 5 }));
    return b.run();
  }).then(function () {
    var rows = rowsOf(tbl);
    check('a filter leaves 400 rows: the same', w.rows <= 4 * N, w.rows);
    check('... the rows that are left are the right ones', rows.length === 400 && texts(rows[0]) === '40 won|item 5|42 won' && rows[0].__xlRow === 6 && rows[399].__xlRow === N + 1, [rows.length, texts(rows[0]), rows[0].__xlRow]);
    w.rows = 0;
    b.host.push('bmrf|Big', list(N, 3, { bump: 5 }));
    return b.run();
  }).then(function () {
    var rows = rowsOf(tbl), head = tbl.tHead.kids('TR')[0];
    check('the filter is taken off: the same', w.rows <= 4 * N, w.rows);
    check('... all rows are back, each knows its row and its cells on the sheet', rows.length === N && rows[0].__xlRow === 2 && rows[N - 1].__xlRow === N + 1 && rows[4].__xlCells === 'Big!A6:C6', [rows.length, rows[0].__xlRow, rows[4].__xlCells]);
    check('... numbers are marked (xl-num), texts are not', rows[7].kids('TD').map(function (td) { return td.className; }).join('|') === 'xl-num||xl-num' && rows[7].className === 'xl-row');
    check('... the headings', texts(head) === 'H1|H2|H3' && head.kids('TH')[0].className === 'xl-num' && head.kids('TH')[1].className === '', texts(head));
    b.host.push('bmrf|Big', list(3, 2));
    return b.run();
  }).then(function () {
    var rows = rowsOf(tbl);
    check('other columns: the table is drawn anew', rows.length === 3 && texts(rows[2]) === '21 won|item 3' && texts(tbl.tHead.kids('TR')[0]) === 'H1|H2', [rows.length, texts(rows[2] || tbl)]);
  });
});

t.test('observer', function () {
  var N = 500, b = fakes.load({ live: true }), tbl, late, deep;
  b.host.codes['bmrf|Big'] = list(N, 3);
  b.host.codes['t|B1'] = one('shello');
  b.host.codes['v|B2'] = one('b0');
  tbl = b.make('table', { 'data-xl-table': 'Big' }, b.doc.body);
  return b.run().then(function () {
    // some searches for the page, the table, its head and headings; before, 5 more for every row and cell
    check('the rows and cells a table draws are not searched for data-xl again', b.dom.told > N && b.dom.scans < N, { told: b.dom.told, searches: b.dom.scans });
    late = b.make('b', { 'data-xl': 'B1' }, rowsOf(tbl)[2].kids('TD')[1]);
    deep = b.make('i', { 'data-xl-show': 'B2' }, b.make('div', {}, b.doc.body));
    return b.run();
  }).then(function () {
    check('what the page adds later is still connected (also inside such a cell)', late.textContent === 'hello' && deep.hidden === true, [late.textContent, deep.hidden]);
  });
});

t.test('values', function () {
  var b = fakes.load({ live: true }), emoji = 'caf\u00e9 \uD83D\uDE00 \uD55C\uAE00', long = new Array(32768).join('x'), list, p;
  list = [['n.5', 0.5], ['n-.5', -0.5], ['n1E+21', 1e21], ['n-1.5E-07', -1.5e-7], ['n12345678.9', 12345678.9], ['s1,5', '1,5'], ['s', ''],
    ['b1', true], ['b0', false], ['e', null], ['x#DIV/0!', '#DIV/0!'], ['s' + emoji, emoji], ['s' + long, long]];
  list.forEach(function (c, i) { b.host.codes['v|A' + (i + 1)] = one(c[0]); });
  b.host.codes['v|D1'] = one('d2026-01-02T03:04:05');
  b.host.codes['v|F1:G2'] = block([['n1', 'sA'], ['e', 'b1']]);
  b.host.codes['b|B7'] = fakes.both([['n.81']], [['s81.0%']]);
  p = Promise.all(list.map(function (c, i) { return b.xl.get('A' + (i + 1)); }).concat([b.xl.get('D1'), b.xl.get('F1:G2'), b.xl.get('B7', { both: true }),
    b.xl.get('Nope!A1').then(function () { return 'resolved'; }, function (err) { return err; })]));
  return b.run().then(function () { return p; }).then(function (got) {
    var n = list.length, d = got[n], bad = [];
    list.forEach(function (c, i) { if (got[i] !== c[1]) { bad.push(c[0].slice(0, 20) + ' -> ' + String(got[i]).slice(0, 20)); } });
    // (Excel sends a number as ".5" or "1E+21" on every PC, also where people write 0,5)
    check('numbers, texts, truth values, empty cells and error values', !bad.length, bad);
    check('a date is the same day and hour on the clock of this PC', d instanceof Date && [d.getFullYear(), d.getMonth(), d.getDate(), d.getHours(), d.getMinutes(), d.getSeconds()].join() === '2026,0,2,3,4,5', String(d));
    check('several cells are rows of values', JSON.stringify(got[n + 1]) === '[[1,"A"],[null,true]]', got[n + 1]);
    check('values and texts at once', JSON.stringify(got[n + 2]) === '{"values":0.81,"text":"81.0%"}', got[n + 2]);
    check('cells that are not there: the Promise fails with the reason', got[n + 3] instanceof Error && /no such cells/.test(got[n + 3].message), String(got[n + 3]));
  });
});

t.test('writing', function () {
  var b = fakes.load({ live: true }), cases, sent;
  cases = [[0.5, 'n0.5'], [-3, 'n-3'], [1e21, 'n1e+21'], ['a\tb' + RS + 'c' + US + 'd' + fakes.GS + 'e', 'sa b c d e'], [true, 'b1'], [false, 'b0'], [null, 'e'],
    [undefined, 'e'], [NaN, 'e'], [Infinity, 'e'], [new Date(2026, 0, 2, 3, 4, 5), 'd2026-01-02T03:04:05'], ['', 's']];
  check('the first thing the page says: a new document', b.host.log[0] === 'xli\n', b.host.log[0]);
  cases.forEach(function (c, i) { b.xl.set('A' + (i + 1), c[0]); });
  b.xl.set('F1:G2', [[1, 'x'], [2]]);
  sent = b.host.sent('xls');
  var bad = [];
  cases.forEach(function (c, i) { var want = '1' + US + '1' + RS + c[1]; if (codeOf(sent[i]) !== want || sent[i].split('\t')[1] !== 'A' + (i + 1)) { bad.push(String(c[0]) + ' -> ' + JSON.stringify(sent[i])); } });
  check('what xl.set sends for a number, a text (its separators taken out), a truth value, nothing, a date', !bad.length, bad);
  check('rows of values, short rows filled with empty cells', codeOf(sent[cases.length]) === block([['n1', 'sx'], ['n2', 'e']]), sent[cases.length]);
  return b.run();
});

t.test('watching', function () {
  var b = fakes.load({ live: true }), got = [], off1, off2, off3;
  b.host.codes['v|A1'] = one('n1');
  off1 = b.xl.watch('A1', function (v) { got.push('a' + v); });
  off2 = b.xl.watch(' A1 ', function (v) { got.push('b' + v); });
  return b.run().then(function () {
    check('two watchers of the same cells are one watch for Excel, both get the value', b.host.sent('xlw').length === 1 && got.join() === 'a1,b1', [b.host.sent('xlw'), got]);
    b.host.push('v|A1', one('n2'));
    return b.run();
  }).then(function () {
    check('a change reaches both', got.join() === 'a1,b1,a2,b2', got);
    off3 = b.xl.watch('A1', function (v) { got.push('c' + v); });
    return b.run();
  }).then(function () {
    check('one that comes later gets the last value without asking Excel again', got.join() === 'a1,b1,a2,b2,c2' && b.host.sent('xlw').length === 1, got);
    off1(); off2();
    check('while one is left the watch stays', b.host.sent('xlu').length === 0);
    off3(); off3();
    check('the last one gone: Excel is told once', b.host.sent('xlu').length === 1 && b.host.sent('xlu')[0] === 'xlu\n' + b.host.sent('xlw')[0].split('\n')[1].split('\t')[0], b.host.sent('xlu'));
    b.host.codes['v|A1'] = one('n3');
    return b.run();
  }).then(function () {
    check('nothing arrives after that', got.length === 5, got);
  });
});

t.test('writes in a row', function () {
  var b = fakes.load({ live: true }), done = [], ok = false, err = null;
  b.host.holdSets = true;
  [1, 2, 3].forEach(function (v) { b.xl.set('B2', v).then(function () { done.push(v); }); });
  return b.run().then(function () {
    check('a slider that sends faster than Excel answers: one write is on its way, the one between is over', b.host.sent('xls').length === 1 && done.join() === '2', [b.host.sent('xls').length, done]);
    b.host.release();
    return b.run();
  }).then(function () {
    var sent = b.host.sent('xls');
    check('then the newest value goes, not every one', sent.length === 2 && /n3$/.test(sent[1]), sent);
    b.host.release();
    return b.run();
  }).then(function () {
    check('all three Promises end', done.join() === '2,1,3', done);
    b.host.holdSets = false;
    b.host.busy = 2;
    b.xl.set('C1', 5).then(function () { ok = true; });
    return b.run(600);
  }).then(function () {
    check('Excel is busy (a cell is being typed into): tried again until it takes the value', ok && b.host.sent('xls').length === 5, [ok, b.host.sent('xls').length]);
    b.host.busy = 999;
    b.xl.set('C2', 1).then(null, function (e) { err = e; });
    return b.run(8000);
  }).then(function () {
    check('... and after some seconds the Promise fails with the reason', err instanceof Error && /^busy/.test(err.message) && b.host.sent('xls').length === 5 + 21, [String(err), b.host.sent('xls').length]);
  });
});

t.test('elements', function () {
  var el = {}, b = fakes.load({ live: true, before: function (b) {
    b.host.codes = { 't|B7': one('s81.0%'), 'v|B7': one('n.81'), 'v|B2': one('n150'), 'v|B8': one('b1') };
    el.text = b.make('b', { 'data-xl': ' B7 ' }, b.doc.body);
    el.range = b.make('input', { type: 'range', 'data-xl': 'B2' }, b.doc.body);
    el.box = b.make('input', { type: 'checkbox', 'data-xl': 'B8' }, b.doc.body);
    el.meter = b.make('div', { 'data-xl-var': '--rate:B7' }, b.doc.body);
    el.mark = b.make('i', { 'data-xl-class': 'on:B8' }, b.doc.body);
    el.note = b.make('p', { 'data-xl-show': 'B8' }, b.doc.body);
  } });
  return b.run().then(function () {
    check('data-xl shows the cell as Excel shows it; a control gets its value', el.text.textContent === '81.0%' && el.range.value === '150' && el.box.checked === true, [el.text.textContent, el.range.value, el.box.checked]);
    check('data-xl-var, data-xl-class, data-xl-show', el.meter.style.getPropertyValue('--rate') === '0.81' && el.mark.className === 'on' && el.note.hidden === false, [el.meter.style.props, el.mark.className, el.note.hidden]);
    b.host.push('v|B8', one('b0'));
    return b.run();
  }).then(function () {
    check('the cell turns false: box, class and element follow', el.box.checked === false && el.mark.className === '' && el.note.hidden === true, [el.box.checked, el.mark.className, el.note.hidden]);
    el.range.value = '175';
    el.range.dispatchEvent(new b.dom.Event('input'));
    var sent = b.host.sent('xls');
    check('the person moves the slider: the number goes to the cell', sent.length === 1 && sent[0].split('\t')[1] === 'B2' && codeOf(sent[0]) === one('n175'), sent);
    return b.run();
  });
});

t.test('selection', function () {
  var b = fakes.load({ live: true }), tbl;
  b.host.codes['bmrf|Big'] = list(5, 3);
  tbl = b.make('table', { 'data-xl-table': 'Big' }, b.doc.body);
  return b.run().then(function () {
    check('a table asks Excel to tell which cells are selected', b.host.sent('xlo').join() === 'xlo\n1', b.host.sent('xlo'));
    b.host.select('Big', 'B3:B4', 3, 2, 2, 1);
    return b.run();
  }).then(function () {
    check('the rows selected in Excel are marked', rowsOf(tbl).map(function (tr) { return tr.classList.contains('xl-selected') ? 1 : 0; }).join('') === '01100');
    rowsOf(tbl)[4].kids('TD')[1].dispatchEvent(new b.dom.Event('click'));
    check('a click on a row selects its cells in Excel', b.host.sent('xlsel').join() === 'xlsel\nBig!A6:C6', b.host.sent('xlsel'));
  });
});

// ---- in a browser
t.test('browser', function () {
  var snap = { 'v|B2': one('n200'), 't|B2': one('s200 EA'), 't|B5': one('s2,160,000'), 'bmrf|Sales': list(3, 3) };
  var b = fakes.load({ snapshot: snap }), xl = b.xl, seen = [], none = [], called = 0, off;
  check('xl.live is false, nothing is sent anywhere', xl.live === false && b.host.log.length === 0);
  xl.watch('B2', function (v) { seen.push(v); });
  xl.watch('Nope!A1', function (v) { none.push(v); });
  return b.run().then(function () {
    return Promise.all([xl.get('B2'), xl.text('B2'), xl.text('B5'), xl.get('Nope!A1'), xl.table('Sales'), xl.table('Nope')]);
  }).then(function (got) {
    check('xl.get and xl.text give the values the workbook wrote', got[0] === 200 && got[1] === '200 EA' && got[2] === '2,160,000', got.slice(0, 3));
    check('cells the workbook did not write: null, no error', got[3] === null && none.length === 1 && none[0] === null, [got[3], none]);
    check('xl.table gives the list', got[4].length === 3 && got[4].columns.join() === 'H1,H2,H3' && got[4][0].H1 === 7 && got[4][0].$text.H1 === '7 won' && got[4][0].$row === 2 && got[4][0].$cells === 'Big!A2:C2', [got[4].length, got[4].columns]);
    check('... and an empty one for a list that is not there', got[5].length === 0 && got[5].columns.length === 0);
    return xl.set('B2', 77);
  }).then(function () {
    return Promise.all([xl.get('B2'), xl.text('B2')]);
  }).then(function (got) {
    check('xl.set stays in the page: get, text and watchers have the value', got[0] === 77 && got[1] === '77' && seen.join() === '200,77', [got, seen]);
    check('xl.select does nothing; xl.onSelect gives a function and never calls', xl.select('B2') === undefined && typeof (off = xl.onSelect(function () { called++; })) === 'function' && (off(), called === 0));
    return Promise.all([xl.append('Sales', { H1: 1 }), xl.goalSeek('B5', 1, 'B2')].map(function (p) { return p.then(function () { return 'resolved'; }, function (err) { return err; }); }));
  }).then(function (got) {
    check('xl.append and xl.goalSeek fail with an Error that says why', got.every(function (e) { return e instanceof Error && e.message === 'not linked with Excel (the page is open in a browser)'; }), got.map(String));
    check('still nothing was sent', b.host.log.length === 0);
  });
});

t.test('browser follows the file', function () {
  var el, tag, mine, b = fakes.load({ snapshot: { 't|B5': one('s2,160,000'), 'v|B2': one('n200') }, before: function (b) {
    // the two tags the build puts into the page: the values, then the bridge
    b.make('script', {}, b.doc.head).src = 'file:///C:/somewhere/xl-snapshot.js';
    el = b.make('b', { 'data-xl': 'B5' }, b.doc.body);
  } });
  function last() { var list = b.doc.head.kids('SCRIPT'); return list[list.length - 1]; }
  mine = b.win.__xlSnapshot;
  return b.run().then(function () {
    check('the page opens with the values of the file', el.textContent === '2,160,000', el.textContent);
    return b.run(1000);
  }).then(function () {
    tag = last();
    check('after a second the file is asked for again, under an address the browser has not kept', /^file:\/\/\/C:\/somewhere\/xl-snapshot\.js\?t=\d+$/.test(tag.src), tag.src);
    b.win.__xlSnapshot = { 't|B5': one('s3,240,000'), 'v|B2': one('n300') };
    tag.onload();
    return b.run();
  }).then(function () {
    check('the new values are in the page', el.textContent === '3,240,000' && b.doc.documentElement.getAttribute('data-xl-sync') === '1', [el.textContent, b.doc.documentElement.getAttribute('data-xl-sync')]);
    check('the tag is gone again, and the values are kept in the one place the page reads', tag.parentNode === null && b.win.__xlSnapshot === mine && mine['v|B2'] === one('n300'));
    return b.xl.set('B2', 5);
  }).then(function () {
    return b.run(1000);
  }).then(function () {
    tag = last();
    b.win.__xlSnapshot = { 't|B5': one('s3,240,000'), 'v|B2': one('n300') };
    tag.onload();
    return b.xl.get('B2');
  }).then(function (v) {
    check('a file that says the same as before does not take back what the page set', v === 5, v);
    return b.run(1000);
  }).then(function () {
    tag = last();
    tag.onerror();
    check('a file that cannot be read (caught while Excel writes it): the values stay', tag.parentNode === null && el.textContent === '3,240,000');
    b.doc.hidden = true;
    var n = b.doc.head.kids('SCRIPT').length;
    return b.run(3000).then(function () {
      check('a page that is not on screen does not ask', b.doc.head.kids('SCRIPT').length === n);
    });
  });
});

module.exports = t.done();
