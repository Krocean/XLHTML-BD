/* XLHTML-BD bridge (window.xl): a page reads, watches and writes the cells of the workbook it lives in.

   On the sheet (Excel on Windows) it talks to the workbook itself: a cell that changes reaches the page at
   once, and what the page writes lands in the cells. Opened in a browser instead (Excel for Mac, or a PC
   without the page engine) it works on the values the workbook had at that moment; nothing is written back.

   Without any script:   <b data-xl="Sheet1!B7"></b>               shows the cell as Excel shows it
                         <input type="range" data-xl="Sheet1!B2">   shows the cell and writes it
                         <table data-xl-table="Sales"></table>      a list or table of Excel, as Excel shows it
                                                                    (follows its filter; a click selects the row)
                         <i data-xl-var="--rate:B7"></i>            a cell as a CSS variable of the element
                         <p data-xl-show="B20"> / data-xl-class="late:B21"   shown / class set while the cell is true
   With script:          xl.get("Sheet1!A1:C5")   -> Promise of a value (one cell) or of rows of values
                         xl.text("Sheet1!B7")     -> the same, as the cells show them (number formats)
                         xl.set("Sheet1!B2", 42)  -> Promise; also xl.set("A1:B2", [[1, 2], [3, 4]])
                         xl.watch("Sheet1!A1:C5", function (rows) { ... })   now and after every change
                         xl.table("Sales", function (rows) { ... })   a whole list as objects by heading; grows
                                                                      with the list and follows its filter
                         xl.append("Sales", { Month: "July", Amount: 1200 })   a new row at the end of the list
                         xl.goalSeek("B5", 2000000, "B2")   Excel finds the B2 that makes B5 that value
                         xl.onSelect(function (s) { ... })  which cells are selected in Excel
                         xl.select("Sheet1!B2")   selects the cells in Excel
                         xl.live                  true on the sheet, false in a browser
   An address without a sheet name means the sheet the page sits on. Names and tables of the workbook work too. */
(function () {
  'use strict';
  if (window.top !== window) { return; }
  if (window.xl && window.xl.version) { return; }
  var RS = String.fromCharCode(30), US = String.fromCharCode(31), GS = String.fromCharCode(29);
  var port = (window.chrome && window.chrome.webview) ? window.chrome.webview : null;
  var live = !!port;
  var seq = 0, waiting = {}, watches = {}, used = {}, sending = {}, queued = {}, feeds = {}, feedOf = {};
  var local = window.__xlSnapshot || (window.__xlSnapshot = {});
  var fromFile = {}, snapTag = null, looks = 0, selFns = [], lastSel = null, styled = false;
  var NOT_LIVE = 'not linked with Excel (the page is open in a browser)';

  function two(n) { return (n < 10 ? '0' : '') + n; }
  function clean(s) { return String(s).split(RS).join(' ').split(US).join(' ').split(GS).join(' ').split('\t').join(' '); }
  function one(v, skip) {
    if (v === undefined && skip) { return 'u'; }
    if (v === null || v === undefined || (typeof v === 'number' && !isFinite(v))) { return 'e'; }
    if (typeof v === 'number') { return 'n' + String(v); }
    if (typeof v === 'boolean') { return v ? 'b1' : 'b0'; }
    if (v instanceof Date) {
      return 'd' + v.getFullYear() + '-' + two(v.getMonth() + 1) + '-' + two(v.getDate()) + 'T' + two(v.getHours()) + ':' + two(v.getMinutes()) + ':' + two(v.getSeconds());
    }
    return 's' + clean(v);
  }
  function rowsOf(value) {
    var rows = Array.isArray(value) ? value : [[value]];
    if (rows.length && !Array.isArray(rows[0])) { rows = [rows]; }
    return rows;
  }
  function encode(value, asText, skip) {
    var rows = rowsOf(value), nc = 0, out = [], r, c, line;
    for (r = 0; r < rows.length; r++) { if (rows[r].length > nc) { nc = rows[r].length; } }
    for (r = 0; r < rows.length; r++) {
      line = [];
      for (c = 0; c < nc; c++) {
        line.push(asText ? 's' + (rows[r][c] === null || rows[r][c] === undefined ? '' : clean(rows[r][c])) : one(rows[r][c], skip));
      }
      out.push(line.join(US));
    }
    return rows.length + US + nc + RS + out.join(RS);
  }
  function cell(code) {
    var t = code.charAt(0), s = code.slice(1), m;
    if (t === 'n') { return Number(s); }
    if (t === 's' || t === 'x') { return s; }
    if (t === 'b') { return s === '1'; }
    if (t === 'd') { m = /^(\d+)-(\d+)-(\d+)T(\d+):(\d+):(\d+)/.exec(s); return m ? new Date(+m[1], +m[2] - 1, +m[3], +m[4], +m[5], +m[6]) : s; }
    return null;
  }
  // one block of cells: its rows, and (when the host told) where they are in the workbook
  function parse(code) {
    var rows = String(code).split(RS), dims = rows[0].split(US), nr = +dims[0] || 0, nc = +dims[1] || 0;
    var out = [], nos = [], first = +dims[4] || 0, r, c, parts, line, list;
    for (r = 1; r <= nr; r++) {
      parts = (rows[r] || '').split(US); line = [];
      for (c = 0; c < nc; c++) { line.push(cell(parts[c] || 'e')); }
      out.push(line);
    }
    if (dims[5]) {
      list = dims[5].split(',');
      for (r = 0; r < list.length; r++) { nos.push(+list[r]); }
    } else {
      for (r = 0; r < nr; r++) { nos.push(first ? first + r : 0); }
    }
    return { rows: out, nr: nr, nc: nc, address: dims[2] || '', sheet: dims[3] || '', rowNos: nos };
  }
  function decode(code, asRows) {
    if (typeof code !== 'string') { return null; }
    var k = code.indexOf(GS), p;
    if (k >= 0) { return { values: decode(code.slice(0, k), asRows), text: decode(code.slice(k + 1), asRows) }; }
    p = parse(code);
    if (p.nr === 1 && p.nc === 1 && !asRows) { return p.rows[0][0]; }
    return p.rows;
  }
  // how cells are read: v values, t texts as shown, b both; m with where they are, r the whole list around
  // the address, f only the rows a filter shows
  function modeOf(o, text) {
    var m = (o && o.both) ? 'b' : (((o && o.text) || text) ? 't' : 'v');
    if (o && o.where) { m += 'm'; }
    if (o && o.region) { m += 'r'; }
    if (o && o.visible) { m += 'f'; }
    return m;
  }
  function wide(mode) { return mode.indexOf('r') >= 0 || mode.indexOf('f') >= 0; }
  function key(addr, mode) { return mode + '|' + addr; }
  function ask(cmd, parts) {
    return new Promise(function (ok, no) {
      var id = String(++seq);
      waiting[id] = { ok: ok, no: no };
      port.postMessage(cmd + '\n' + id + '\t' + parts.join('\t'));
    });
  }
  // Excel cannot take a value while a cell is being typed into: try again for a few seconds
  function patient(cmd, parts, tries) {
    return ask(cmd, parts).then(null, function (err) {
      if (/^busy/.test(err.message) && tries < 20) {
        return new Promise(function (ok) { setTimeout(ok, 250); }).then(function () { return patient(cmd, parts, tries + 1); });
      }
      throw err;
    });
  }
  function fire(w, code) {
    try { w.fn(w.raw ? code : decode(code, wide(w.mode))); } catch (err) { setTimeout(function () { throw err; }, 0); }
  }
  function read(addr, mode, raw) {
    addr = String(addr).trim();
    used[key(addr, mode)] = 1;
    if (live) { return ask('xlg', [mode, addr]).then(function (code) { return raw ? code : decode(code, wide(mode)); }); }
    return Promise.resolve(raw ? local[key(addr, mode)] : decode(local[key(addr, mode)], wide(mode)));
  }
  function next(addr) {
    var q = queued[addr];
    delete queued[addr];
    sending[addr] = false;
    if (q) { send(addr, q.code).then(q.ok, q.no); }
  }
  function send(addr, code) {
    sending[addr] = true;
    return patient('xls', [addr, code], 0).then(function () { next(addr); }, function (err) { next(addr); throw err; });
  }
  function set(addr, value) {
    addr = String(addr).trim();
    var code = encode(value, false), id, w;
    if (!live) {
      local[key(addr, 'v')] = code;
      local[key(addr, 't')] = encode(value, true);
      for (id in watches) {
        w = watches[id];
        if (w.addr === addr && (w.mode === 'v' || w.mode === 't')) { fire(w, local[key(addr, w.mode)]); }
      }
      return Promise.resolve();
    }
    if (sending[addr]) {
      // one write per range is on its way; of those that wait, only the newest counts
      return new Promise(function (ok, no) {
        if (queued[addr]) { queued[addr].ok(); }
        queued[addr] = { code: code, ok: ok, no: no };
      });
    }
    return send(addr, code);
  }
  function watchAs(addr, mode, fn, raw) {
    addr = String(addr).trim();
    var id = 'w' + (++seq), k = key(addr, mode), w = { addr: addr, mode: mode, fn: fn, raw: raw, got: false }, f = null;
    used[k] = 1;
    watches[id] = w;
    if (live) {
      // the same cells watched from several places of the page (a chart and a table of one list) are one
      // watch for Excel: it reads them once and tells once
      f = feeds[k];
      if (!f) {
        f = feeds[k] = { id: id, subs: {}, n: 0, has: false, last: '' };
        feedOf[id] = f;
        port.postMessage('xlw\n' + id + '\t' + mode + '\t' + addr);
      } else if (f.has) {
        setTimeout(function () { if (watches[id] && !w.got && f.has) { w.got = true; fire(w, f.last); } }, 0);
      }
      f.subs[id] = w;
      f.n++;
    } else {
      setTimeout(function () { if (watches[id] && (!raw || local[k] !== undefined)) { fire(watches[id], local[k]); } }, 0);
    }
    return function () {
      if (!watches[id]) { return; }
      delete watches[id];
      if (f) {
        delete f.subs[id];
        if (--f.n === 0 && feeds[k] === f) {
          delete feeds[k];
          delete feedOf[f.id];
          port.postMessage('xlu\n' + f.id);
        }
      }
    };
  }
  function watch(addr, fn, options) { return watchAs(addr, modeOf(options), fn, false); }
  function flat(v) {
    if (!Array.isArray(v)) { return (v === null || v === undefined) ? '' : String(v); }
    return v.map(function (row) { return row.map(function (c) { return c === null ? '' : String(c); }).join('\t'); }).join('\n');
  }
  function first(v) { while (Array.isArray(v)) { v = v[0]; } return v; }
  function truthy(v) {
    v = first(v);
    if (typeof v === 'string') { return v !== '' && !/^(false|0|no|n|x)$/i.test(v) && v.charAt(0) !== '#'; }
    return !!v;
  }

  // ---- lists and tables
  function colNo(letters) {
    var n = 0, i;
    for (i = 0; i < letters.length; i++) { n = n * 26 + (letters.charCodeAt(i) - 64); }
    return n;
  }
  function sheetRef(name) { return /^[A-Za-z0-9_]+$/.test(name) ? name : "'" + name.split("'").join("''") + "'"; }
  // the rows of a list as objects by heading: row.Amount is the value, row.$text.Amount what the cell shows,
  // row.$row its row on the sheet, row.$cells its address
  function tableOf(code) {
    var parts = String(code).split(GS), v = parse(parts[0]), t = parts.length > 1 ? parse(parts[1]) : null;
    var m = /^\$?([A-Z]+)\$?\d+(?::\$?([A-Z]+)\$?\d+)?$/.exec(v.address || ''), c1 = m ? m[1] : '', c2 = m ? (m[2] || m[1]) : '';
    var cols = [], seen = {}, out = [], r, c, o, tx, name, ref = v.sheet ? sheetRef(v.sheet) + '!' : '';
    for (c = 0; c < v.nc; c++) {
      name = t && t.rows[0] ? t.rows[0][c] : (v.rows[0] ? v.rows[0][c] : '');
      name = (name === null || name === undefined) ? '' : String(name).trim();
      if (!name) { name = 'Column' + (c + 1); }
      if (seen[name]) { name = name + ' ' + (c + 1); }
      seen[name] = 1;
      cols.push(name);
    }
    for (r = 1; r < v.rows.length; r++) {
      o = {}; tx = {};
      for (c = 0; c < v.nc; c++) {
        o[cols[c]] = v.rows[r][c];
        tx[cols[c]] = t && t.rows[r] ? t.rows[r][c] : (v.rows[r][c] === null ? '' : String(v.rows[r][c]));
      }
      Object.defineProperty(o, '$text', { value: tx });
      Object.defineProperty(o, '$row', { value: v.rowNos[r] || 0 });
      Object.defineProperty(o, '$cells', { value: (c1 && v.rowNos[r]) ? ref + c1 + v.rowNos[r] + ':' + c2 + v.rowNos[r] : '' });
      out.push(o);
    }
    out.columns = cols;
    out.sheet = v.sheet;
    out.address = v.address;
    out.firstColumn = c1 ? colNo(c1) : 0;
    out.lastColumn = c2 ? colNo(c2) : 0;
    return out;
  }
  function tableMode(addr, o) {
    var m = (o && o.text === false) ? 'v' : 'b';
    m += 'm';
    if (String(addr).indexOf(':') < 0 && !(o && o.region === false)) { m += 'r'; }
    if (!(o && o.all)) { m += 'f'; }
    return m;
  }
  function table(addr, fn, options) {
    if (fn && typeof fn !== 'function') { options = fn; fn = null; }
    var mode = tableMode(addr, options);
    if (!fn) { return read(addr, mode, true).then(function (code) { return tableOf(code === undefined ? '0' + US + '0' : code); }); }
    return watchAs(addr, mode, function (code) { fn(tableOf(code)); }, true);
  }
  function isObj(v) { return v !== null && typeof v === 'object' && !Array.isArray(v) && !(v instanceof Date); }
  function append(addr, row) {
    addr = String(addr).trim();
    if (!live) { return Promise.reject(new Error(NOT_LIVE)); }
    var rows = (Array.isArray(row) && row.length && (Array.isArray(row[0]) || isObj(row[0]))) ? row : [row];
    var keys = null, list = rows, i, k;
    if (isObj(rows[0])) {
      keys = [];
      for (i = 0; i < rows.length; i++) { for (k in rows[i]) { if (Object.prototype.hasOwnProperty.call(rows[i], k) && keys.indexOf(k) < 0) { keys.push(k); } } }
      list = rows.map(function (o) { return keys.map(function (name) { return o[name]; }); });
    }
    // the answer: the address of the new rows
    return patient('xla', keys ? [addr, encode(list, false, true), keys.map(clean).join(US)] : [addr, encode(list, false, true)], 0).then(function (code) { return decode(code); });
  }
  function goalSeek(formulaCell, goal, changingCell) {
    if (!live) { return Promise.reject(new Error(NOT_LIVE)); }
    // the answer: true when Excel found a value
    return patient('xlk', [String(formulaCell).trim(), String(Number(goal)), String(changingCell).trim()], 0).then(function (code) { return decode(code) === true; });
  }
  function onSelect(fn) {
    selFns.push(fn);
    if (live && selFns.length === 1) { port.postMessage('xlo\n1'); }
    else if (lastSel) { setTimeout(function () { if (selFns.indexOf(fn) >= 0) { fn(lastSel); } }, 0); }
    return function () {
      var i = selFns.indexOf(fn);
      if (i >= 0) { selFns.splice(i, 1); }
      if (live && !selFns.length) { lastSel = null; port.postMessage('xlo\n0'); }
    };
  }
  function select(addr) { if (live && addr) { port.postMessage('xlsel\n' + String(addr).trim()); } }

  // ---- elements with data-xl
  function bindOne(el) {
    if (el.__xl) { return; }
    var addr = el.getAttribute('data-xl');
    if (!addr) { return; }
    addr = addr.trim();
    el.__xl = true;
    var tag = el.tagName, type = String(el.type || '').toLowerCase();
    if (tag !== 'INPUT' && tag !== 'SELECT' && tag !== 'TEXTAREA') {
      watch(addr, function (v) { var s = flat(v); if (el.textContent !== s) { el.textContent = s; } }, { text: true });
      return;
    }
    var box = (type === 'checkbox'), num = (type === 'number' || type === 'range'), at = 0, late = null, timer = 0;
    function show(v) {
      v = first(v);
      if (box) { el.checked = (v === true || v === 1 || /^(true|1|y|yes|o)$/i.test(String(v))); return; }
      var s = (v === null || v === undefined) ? '' : String(v);
      if (el.value !== s) { el.value = s; el.dispatchEvent(new Event('xl-update')); }
    }
    function busy() { return sending[addr] || queued[addr] || (Date.now() - at) < 400 || (!num && !box && document.activeElement === el && tag !== 'SELECT'); }
    function later() {
      if (busy()) { timer = setTimeout(later, 200); return; }
      if (late) { show(late[0]); late = null; }
    }
    watch(addr, function (v) {
      // while the person is moving this very control, a value on its way back must not pull it away
      if (busy()) { late = [v]; clearTimeout(timer); timer = setTimeout(later, 420); return; }
      late = null;
      show(v);
    });
    function push() {
      at = Date.now();
      var v = box ? el.checked : (num ? (el.value === '' ? null : Number(el.value)) : el.value);
      set(addr, v).catch(function (err) { el.title = String(err && err.message || err); });
    }
    el.addEventListener('change', push);
    if (type === 'range') { el.addEventListener('input', push); }
  }
  // "name:cells; name:cells" (the cells may hold a colon themselves: A1:B2)
  function pairs(text) {
    var out = [], list = String(text || '').split(';'), i, k, a, b;
    for (i = 0; i < list.length; i++) {
      k = list[i].indexOf(':');
      if (k < 1) { continue; }
      a = list[i].slice(0, k).trim(); b = list[i].slice(k + 1).trim();
      if (a && b) { out.push([a, b]); }
    }
    return out;
  }
  // data-xl-var="--rate:B7": the value of the cell as a CSS variable of the element (a number as it is: 0.675)
  function bindVar(el) {
    if (el.__xlv) { return; }
    el.__xlv = true;
    pairs(el.getAttribute('data-xl-var')).forEach(function (p) {
      watch(p[1], function (v) {
        v = first(v);
        if (v === null || v === undefined) { el.style.removeProperty(p[0]); return; }
        el.style.setProperty(p[0], typeof v === 'boolean' ? (v ? '1' : '0') : String(v));
      });
    });
  }
  // data-xl-class="late:B21": the class is on the element while the cell is true (TRUE, not 0, not empty)
  function bindClass(el) {
    if (el.__xlc) { return; }
    el.__xlc = true;
    pairs(el.getAttribute('data-xl-class')).forEach(function (p) {
      watch(p[1], function (v) { el.classList.toggle(p[0], truthy(v)); });
    });
  }
  // data-xl-show="B20": the element is shown while the cell is true
  function bindShow(el) {
    if (el.__xls) { return; }
    el.__xls = true;
    watch(String(el.getAttribute('data-xl-show')).trim(), function (v) { el.hidden = !truthy(v); });
  }
  // data-xl-table="Sales": the list as a table, with the texts Excel shows; it grows with the list, follows
  // its filter, a click on a row selects that row in Excel, and the row selected in Excel is marked
  function bindTable(el) {
    if (el.__xlt) { return; }
    el.__xlt = true;
    var addr = String(el.getAttribute('data-xl-table')).trim();
    if (!addr) { return; }
    var host = el.tagName === 'TABLE' ? el : el.appendChild(document.createElement('table'));
    var head = host.tHead || host.createTHead(), body = host.tBodies[0] || host.createTBody();
    var cur = null, sel = null, opts = {};
    if (el.getAttribute('data-xl-filter') === 'off') { opts.all = true; }
    if (!styled) {
      styled = true;
      var st = document.createElement('style');
      st.textContent = ':where(.xl-num){text-align:right;font-variant-numeric:tabular-nums}:where(tr.xl-selected){background:rgba(47,107,255,.14)}:where(tr.xl-row){cursor:pointer}';
      (document.head || document.documentElement).appendChild(st);
    }
    function mark() {
      var i, tr, on;
      if (!cur) { return; }
      for (i = 0; i < body.rows.length; i++) {
        tr = body.rows[i];
        on = !!(sel && sel.sheet === cur.sheet && tr.__xlRow >= sel.row && tr.__xlRow < sel.row + sel.rows &&
          sel.column <= cur.lastColumn && sel.column + sel.columns > cur.firstColumn);
        if (tr.classList.contains('xl-selected') !== on) { tr.classList.toggle('xl-selected', on); }
      }
    }
    function draw(rows) {
      var cols = rows.columns, same = !!cur && cur.columns.join(US) === cols.join(US), r, c, tr, td, o, s, numeric = [], have;
      for (c = 0; c < cols.length; c++) { numeric.push(rows.length > 0 && typeof rows[0][cols[c]] === 'number'); }
      if (!same) {
        head.textContent = '';
        tr = head.insertRow();
        for (c = 0; c < cols.length; c++) {
          td = document.createElement('th');
          td.textContent = cols[c];
          if (numeric[c]) { td.className = 'xl-num'; }
          tr.appendChild(td);
        }
      }
      // the rows that are there, as an array: body.rows[r], insertRow and deleteRow count the rows of the table
      // again after every change, and a list of 10,000 rows took half a second that way
      have = [].slice.call(body.rows);
      for (r = have.length; r > rows.length; r--) { body.removeChild(have[r - 1]); }
      for (r = 0; r < rows.length; r++) {
        o = rows[r];
        tr = have[r];
        if (!tr || !same) {
          if (tr) { tr.textContent = ''; } else { tr = body.appendChild(document.createElement('tr')); }
          tr.className = 'xl-row';
          // (__xlOwn: made here, nothing in it to connect; see start)
          tr.__xlOwn = true;
          for (c = 0; c < cols.length; c++) { tr.insertCell().__xlOwn = true; }
        }
        tr.__xlRow = o.$row;
        tr.__xlCells = o.$cells;
        for (c = 0; c < cols.length; c++) {
          td = tr.cells[c];
          s = o.$text[cols[c]];
          s = (s === null || s === undefined) ? '' : String(s);
          if (td.textContent !== s) { td.textContent = s; }
          td.className = (typeof o[cols[c]] === 'number') ? 'xl-num' : '';
        }
      }
      cur = rows;
      mark();
    }
    table(addr, draw, opts);
    host.addEventListener('click', function (e) {
      var tr = e.target;
      while (tr && tr !== host && tr.tagName !== 'TR') { tr = tr.parentNode; }
      if (tr && tr.__xlCells) { select(tr.__xlCells); }
    });
    if (live) { onSelect(function (s) { sel = s; mark(); }); }
  }
  var KINDS = [['data-xl', bindOne], ['data-xl-table', bindTable], ['data-xl-var', bindVar], ['data-xl-class', bindClass], ['data-xl-show', bindShow]];
  function bind(root) {
    var k, list, i;
    root = root || document;
    for (k = 0; k < KINDS.length; k++) {
      if (root.nodeType === 1 && root.hasAttribute && root.hasAttribute(KINDS[k][0])) { KINDS[k][1](root); }
      list = root.querySelectorAll('[' + KINDS[k][0] + ']');
      for (i = 0; i < list.length; i++) { KINDS[k][1](list[i]); }
    }
  }

  // ---- in a browser: while the workbook is open it writes the values again when cells change (the file
  //      xl-snapshot.js next to the page); the page looks at that file from time to time
  function adopt(snap) {
    var k, id, w, changed = {}, any = false;
    for (k in snap) {
      if (Object.prototype.hasOwnProperty.call(snap, k) && fromFile[k] !== snap[k]) {
        fromFile[k] = snap[k];
        if (local[k] !== snap[k]) { local[k] = snap[k]; changed[k] = 1; any = true; }
      }
    }
    if (!any) { return; }
    for (id in watches) {
      w = watches[id];
      if (changed[key(w.addr, w.mode)]) { fire(w, local[key(w.addr, w.mode)]); }
    }
  }
  function look() {
    if (document.hidden || !snapTag) { return; }
    var s = document.createElement('script');
    s.src = snapTag + (snapTag.indexOf('?') < 0 ? '?' : '&') + 't=' + Date.now();
    s.onload = function () {
      var snap = window.__xlSnapshot;
      window.__xlSnapshot = local;
      if (s.parentNode) { s.parentNode.removeChild(s); }
      // how often the values were read again (for troubleshooting: <html data-xl-sync="12">)
      document.documentElement.setAttribute('data-xl-sync', String(++looks));
      if (snap && snap !== local) { adopt(snap); }
    };
    s.onerror = function () { if (s.parentNode) { s.parentNode.removeChild(s); } };
    (document.head || document.documentElement).appendChild(s);
  }
  if (!live) {
    (function () {
      var k, list = document.getElementsByTagName('script'), i, src;
      for (k in local) { if (Object.prototype.hasOwnProperty.call(local, k)) { fromFile[k] = local[k]; } }
      for (i = 0; i < list.length; i++) {
        src = list[i].src || '';
        if (/(^|\/)xl-snapshot\.js$/.test(src.split('?')[0])) { snapTag = src.split('?')[0]; }
      }
      if (snapTag) { setInterval(look, 1000); }
    })();
  }

  if (live) {
    port.addEventListener('message', function (e) {
      var s = e.data, a, b, kind, id, p, f, i;
      if (typeof s !== 'string') { return; }
      a = s.indexOf('\t'); b = s.indexOf('\t', a + 1);
      if (a < 0 || b < 0) { return; }
      kind = s.slice(0, a); id = s.slice(a + 1, b);
      if (kind === 'c') {
        f = feedOf[id];
        if (f) {
          f.has = true; f.last = s.slice(b + 1);
          p = [];
          for (i in f.subs) { p.push(f.subs[i]); }
          for (i = 0; i < p.length; i++) { p[i].got = true; fire(p[i], f.last); }
        }
        return;
      }
      if (kind === 's') {
        // the cells that are selected in Excel
        f = s.slice(b + 1).split(US);
        lastSel = { sheet: f[0], address: f[1], row: +f[2], column: +f[3], rows: +f[4], columns: +f[5], here: f[6] === '1' };
        p = selFns.slice();
        for (i = 0; i < p.length; i++) { try { p[i](lastSel); } catch (err) { setTimeout((function (x) { return function () { throw x; }; })(err), 0); } }
        return;
      }
      p = waiting[id];
      if (!p) { return; }
      delete waiting[id];
      if (kind === 'r') { p.ok(s.slice(b + 1)); } else { p.no(new Error(s.slice(b + 1))); }
    });
    // a new document: what the document before it watched is over
    port.postMessage('xli\n');
  }

  window.xl = {
    version: 2,
    live: live,
    get: function (addr, options) { return read(addr, modeOf(options), false); },
    text: function (addr, options) { return read(addr, modeOf(options, true), false); },
    set: set,
    watch: watch,
    table: table,
    append: append,
    goalSeek: goalSeek,
    onSelect: onSelect,
    select: select,
    bind: bind,
    __used: function () { return Object.keys(used); }
  };

  function start() {
    bind(document);
    if (window.MutationObserver) {
      new MutationObserver(function (list) {
        var i, j, n;
        for (i = 0; i < list.length; i++) {
          // (the rows and cells that a data-xl-table draws are not looked through: thousands of them at once)
          for (j = 0; j < list[i].addedNodes.length; j++) { n = list[i].addedNodes[j]; if (n.nodeType === 1 && !n.__xlOwn) { bind(n); } }
        }
      }).observe(document.documentElement, { childList: true, subtree: true });
    }
  }
  if (document.readyState === 'loading') { document.addEventListener('DOMContentLoaded', start); } else { start(); }
})();
