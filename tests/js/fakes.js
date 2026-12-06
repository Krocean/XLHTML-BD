'use strict';
// A small stand-in for the browser and for Excel, enough to run scripts/js/xl-bridge.js under Node alone
// (no packages): elements and tables, a clock that the test moves, a mutation observer, and the port of the
// page engine with a workbook behind it that answers in the format scripts/vba/modXlHtml.bas writes.
var fs = require('fs'), path = require('path');
var RS = String.fromCharCode(30), US = String.fromCharCode(31), GS = String.fromCharCode(29);
var ROOT = path.join(__dirname, '..', '..');

function makeDom() {
  // walked: how many elements the live lists (table.rows ...) had to go through; scans: querySelectorAll calls
  // told: how many changes of the tree the observers heard of
  var dom = { walked: { rows: 0, cells: 0, tBodies: 0 }, scans: 0, told: 0, version: 0, records: [], observers: [], now: 0, timers: [], seq: 0 };

  function inDoc(n) { while (n) { if (n === doc.documentElement) { return true; } n = n.parentNode; } return false; }
  function changed(target, added, removed) {
    dom.version++;
    if (dom.observers.length && inDoc(target)) { dom.records.push({ target: target, addedNodes: added || [], removedNodes: removed || [] }); }
  }
  // A live list as a browser keeps it: after any change of the tree, the next question goes through the
  // elements again (that is what made body.rows[r] in a loop that adds rows slow).
  function liveList(kind, pick) {
    var seen = -1, items = [];
    function fresh() {
      if (seen !== dom.version) { items = pick(); seen = dom.version; dom.walked[kind] += items.length + 1; }
      return items;
    }
    function isIndex(k) { return typeof k === 'string' && /^\d+$/.test(k); }
    return new Proxy({}, {
      get: function (t, k) { return k === 'length' ? fresh().length : (isIndex(k) ? fresh()[+k] : undefined); },
      has: function (t, k) { return k === 'length' || (isIndex(k) && +k < fresh().length); }
    });
  }

  function Text(s) { this.nodeType = 3; this.data = s; this.parentNode = null; }
  function El(tag) {
    var el = this;
    el.tagName = String(tag).toUpperCase(); el.nodeType = 1; el.parentNode = null; el.childNodes = [];
    el.attrs = {}; el.listeners = {}; el.className = ''; el.hidden = false; el.disabled = false; el.value = ''; el.checked = false;
    el.style = {
      props: {},
      setProperty: function (k, v) { el.style.props[k] = v; },
      removeProperty: function (k) { delete el.style.props[k]; },
      getPropertyValue: function (k) { return el.style.props[k] === undefined ? '' : el.style.props[k]; }
    };
    el.classList = {
      list: function () { return el.className.split(' ').filter(Boolean); },
      contains: function (n) { return el.classList.list().indexOf(n) >= 0; },
      toggle: function (n, on) {
        var l = el.classList.list(), i = l.indexOf(n);
        if (on === undefined) { on = i < 0; }
        if (on && i < 0) { l.push(n); } else if (!on && i >= 0) { l.splice(i, 1); }
        el.className = l.join(' ');
        return on;
      }
    };
    if (el.tagName === 'TABLE') { el.tBodies = liveList('tBodies', function () { return el.kids('TBODY'); }); }
    if (el.tagName === 'THEAD' || el.tagName === 'TBODY') { el.rows = liveList('rows', function () { return el.kids('TR'); }); }
    if (el.tagName === 'TR') { el.cells = liveList('cells', function () { return el.kids('TD').concat(el.kids('TH')); }); }
  }
  El.prototype.kids = function (tag) { return this.childNodes.filter(function (n) { return n.nodeType === 1 && (!tag || n.tagName === tag); }); };
  El.prototype.getAttribute = function (n) { return Object.prototype.hasOwnProperty.call(this.attrs, n) ? this.attrs[n] : null; };
  El.prototype.setAttribute = function (n, v) { this.attrs[n] = String(v); if (n === 'type') { this.type = String(v); } };
  El.prototype.hasAttribute = function (n) { return Object.prototype.hasOwnProperty.call(this.attrs, n); };
  El.prototype.appendChild = function (n) {
    if (n.parentNode) { n.parentNode.removeChild(n); }
    this.childNodes.push(n); n.parentNode = this;
    changed(this, [n]);
    return n;
  };
  El.prototype.removeChild = function (n) {
    var i = this.childNodes.indexOf(n);
    if (i < 0) { throw new Error('removeChild: not a child'); }
    this.childNodes.splice(i, 1); n.parentNode = null;
    changed(this, [], [n]);
    return n;
  };
  Object.defineProperty(El.prototype, 'textContent', {
    get: function () { return this.childNodes.map(function (n) { return n.nodeType === 3 ? n.data : n.textContent; }).join(''); },
    set: function (s) {
      var old = this.childNodes, i, t;
      for (i = 0; i < old.length; i++) { old[i].parentNode = null; }
      this.childNodes = [];
      if (String(s) !== '') { t = new Text(String(s)); t.parentNode = this; this.childNodes.push(t); }
      changed(this, t ? [t] : [], old);
    }
  });
  El.prototype.all = function (out) {
    var i, n;
    out = out || [];
    for (i = 0; i < this.childNodes.length; i++) { n = this.childNodes[i]; if (n.nodeType === 1) { out.push(n); n.all(out); } }
    return out;
  };
  // only what the bridge asks for: [attribute]
  El.prototype.querySelectorAll = function (sel) {
    var m = /^\[([\w-]+)\]$/.exec(sel);
    if (!m) { throw new Error('fake querySelectorAll: ' + sel); }
    dom.scans++;
    return this.all().filter(function (n) { return n.hasAttribute(m[1]); });
  };
  El.prototype.addEventListener = function (type, fn) { (this.listeners[type] = this.listeners[type] || []).push(fn); };
  El.prototype.dispatchEvent = function (ev) {
    var n = this;
    if (!ev.target) { ev.target = this; }
    for (; n; n = n.parentNode) { (n.listeners[ev.type] || []).slice().forEach(function (fn) { fn(ev); }); }
    return true;
  };
  // tables (the browser counts the rows before it adds or deletes one)
  Object.defineProperty(El.prototype, 'tHead', { get: function () { return this.kids('THEAD')[0] || null; } });
  El.prototype.createTHead = function () { return this.tHead || this.appendChild(new El('thead')); };
  El.prototype.createTBody = function () { return this.appendChild(new El('tbody')); };
  El.prototype.insertRow = function () { var n = this.rows.length; return n >= 0 ? this.appendChild(new El('tr')) : null; };
  El.prototype.deleteRow = function (i) { var list = this.rows, n = list.length; if (i < 0 || i >= n) { throw new Error('deleteRow: ' + i); } this.removeChild(list[i]); };
  El.prototype.insertCell = function () { var n = this.cells.length; return n >= 0 ? this.appendChild(new El('td')) : null; };

  var doc = dom.document = { nodeType: 9, readyState: 'complete', hidden: false, activeElement: null };
  doc.createElement = function (tag) { return new El(tag); };
  doc.documentElement = new El('html');
  doc.head = doc.documentElement.appendChild(new El('head'));
  doc.body = doc.documentElement.appendChild(new El('body'));
  doc.querySelectorAll = function (sel) { return doc.documentElement.querySelectorAll(sel); };
  doc.getElementsByTagName = function (tag) { return doc.documentElement.all().filter(function (n) { return n.tagName === String(tag).toUpperCase(); }); };
  doc.addEventListener = function () {};
  // make(tag, { attribute: value }, parent): a short way to an element
  dom.make = function (tag, attrs, parent) {
    var el = new El(tag), k;
    for (k in attrs || {}) { el.setAttribute(k, attrs[k]); }
    if (parent) { parent.appendChild(el); }
    return el;
  };

  dom.Event = function (type) { this.type = type; };
  dom.MutationObserver = function (fn) { this.fn = fn; };
  dom.MutationObserver.prototype.observe = function () { dom.observers.push(this); };
  // the clock: nothing happens until the test lets time pass with run(ms)
  dom.setTimeout = function (fn, ms) { dom.timers.push({ id: ++dom.seq, at: dom.now + (+ms || 0), fn: fn }); return dom.seq; };
  dom.setInterval = function (fn, ms) { dom.timers.push({ id: ++dom.seq, at: dom.now + ms, fn: fn, every: ms }); return dom.seq; };
  dom.clearTimeout = function (id) { dom.timers = dom.timers.filter(function (t) { return t.id !== id; }); };
  function settle() { return new Promise(function (ok) { setImmediate(ok); }); }
  dom.run = function (ms) {
    var end = dom.now + (ms || 0);
    function step() {
      return settle().then(function () {
        var list = dom.records, due = null, i, t;
        if (list.length) {
          // (a browser tells the observers before any timer runs)
          dom.records = [];
          dom.told += list.length;
          dom.observers.forEach(function (o) { o.fn(list); });
          return step();
        }
        for (i = 0; i < dom.timers.length; i++) { t = dom.timers[i]; if (t.at <= end && (!due || t.at < due.at || (t.at === due.at && t.id < due.id))) { due = t; } }
        if (!due) { dom.now = end; return undefined; }
        if (due.at > dom.now) { dom.now = due.at; }
        if (due.every) { due.at += due.every; } else { dom.clearTimeout(due.id); }
        due.fn();
        return step();
      });
    }
    return step();
  };
  return dom;
}

// The workbook behind the page engine. codes: "mode|address" -> the cells as the VBA writes them.
function makeHost(dom) {
  var host = { log: [], codes: {}, watches: {}, listeners: [], busy: 0, holdSets: false, held: [] };
  // (Excel never answers inside postMessage: always later)
  host.send = function (s) { dom.setTimeout(function () { host.listeners.slice().forEach(function (fn) { fn({ data: s }); }); }, 0); };
  host.push = function (key, code) {
    var id;
    host.codes[key] = code;
    for (id in host.watches) { if (host.watches[id] === key) { host.send('c\t' + id + '\t' + code); } }
  };
  host.select = function (sheet, address, row, column, rows, columns) { host.send('s\t0\t' + [sheet, address, row, column, rows, columns, '1'].join(US)); };
  host.release = function () { var list = host.held; host.held = []; list.forEach(host.send); };
  host.sent = function (cmd) { return host.log.filter(function (s) { return s.split('\n')[0] === cmd; }); };
  function onPage(s) {
    var k = s.indexOf('\n'), c = k < 0 ? s : s.slice(0, k), a = k < 0 ? '' : s.slice(k + 1), p = a.split('\t'), key = p[1] + '|' + p.slice(2).join('\t'), answer;
    host.log.push(s);
    if (c === 'xli') { host.watches = {}; return; }
    if (c === 'xlg') { host.send(host.codes[key] === undefined ? 'x\t' + p[0] + '\tno such cells: ' + p[2] : 'r\t' + p[0] + '\t' + host.codes[key]); return; }
    if (c === 'xlw') {
      host.watches[p[0]] = key;
      host.send('c\t' + p[0] + '\t' + (host.codes[key] === undefined ? '1' + US + '1' + RS + 'x#REF!' : host.codes[key]));
      return;
    }
    if (c === 'xlu') { delete host.watches[a]; return; }
    if (c === 'xls') {
      if (host.busy > 0) { host.busy--; host.send('x\t' + p[0] + '\tbusy (Excel cannot take a value right now)'); return; }
      answer = 'r\t' + p[0] + '\t1' + US + '1' + RS + 'e';
      if (host.holdSets) { host.held.push(answer); } else { host.send(answer); }
      return;
    }
    if (c === 'xla') { host.send('r\t' + p[0] + '\t1' + US + '1' + RS + 'sA17:C17'); return; }
    if (c === 'xlk') { host.send('r\t' + p[0] + '\t1' + US + '1' + RS + 'b1'); return; }
  }
  host.port = {
    postMessage: function (s) { onPage(String(s)); },
    addEventListener: function (type, fn) { if (type === 'message') { host.listeners.push(fn); } }
  };
  return host;
}

// cells as the VBA writes them: block([['n1', 'sA'], ['e', 'b1']]); where = [address, sheet, first row, 'row,row,...']
function block(rows, where) {
  var head = [rows.length, rows.length ? rows[0].length : 0].concat(where || []);
  return [head.join(US)].concat(rows.map(function (r) { return r.join(US); })).join(RS);
}
function one(code) { return block([[code]]); }
function both(values, texts, where) { return block(values, where) + GS + block(texts, where); }

// load({ live: true })                       the page on the sheet (WebView2)
// load({ snapshot: { 'v|B2': one('n1') } })  the page in a browser, with the values the workbook wrote
// load({ before: function (b) { ... } })     to put elements in the page before the bridge starts
function load(opts) {
  opts = opts || {};
  var dom = makeDom(), win = { MutationObserver: dom.MutationObserver }, host = makeHost(dom);
  var b = { dom: dom, doc: dom.document, win: win, host: host, make: dom.make, run: dom.run };
  win.top = win;
  if (opts.snapshot) { win.__xlSnapshot = opts.snapshot; }
  if (opts.live) { win.chrome = { webview: host.port }; }
  if (opts.before) { opts.before(b); }
  var src = fs.readFileSync(opts.bridge || path.join(ROOT, 'scripts', 'js', 'xl-bridge.js'), 'utf8');
  new Function('window', 'document', 'setTimeout', 'clearTimeout', 'setInterval', 'Event', 'MutationObserver', src)(win, dom.document, dom.setTimeout, dom.clearTimeout, dom.setInterval, dom.Event, dom.MutationObserver);
  b.xl = win.xl;
  return b;
}

// a tiny test runner: test(name, function) one after the other, check(name, condition, detail)
function runner(title) {
  var r = { failed: 0, count: 0, chain: Promise.resolve() };
  r.check = function (name, ok, detail) {
    r.count++;
    if (!ok) { r.failed++; }
    console.log((ok ? 'ok    ' : 'FAIL  ') + name + (ok || detail === undefined ? '' : '   -> ' + (typeof detail === 'string' ? detail : JSON.stringify(detail))));
  };
  r.test = function (name, fn) {
    r.chain = r.chain.then(function () { return fn(); }).then(null, function (err) { r.check(name + ' (it threw)', false, String(err && err.stack || err)); });
  };
  r.done = function () {
    return r.chain.then(function () {
      console.log(title + ': ' + (r.count - r.failed) + ' of ' + r.count + ' passed' + (r.failed ? ', ' + r.failed + ' FAILED' : ''));
      if (r.failed) { process.exitCode = 1; }
      return r.failed;
    });
  };
  return r;
}

module.exports = { RS: RS, US: US, GS: GS, ROOT: ROOT, load: load, block: block, one: one, both: both, runner: runner };
