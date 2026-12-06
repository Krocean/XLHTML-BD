'use strict';
// The example pages opened in a browser (Mac, or a PC without the page engine):  node tests/js/examples.test.js
// references/cells.md points to examples/live-cells as the model of a page that knows it is not linked with
// Excel there. Its script runs here with stand-ins for the page and for window.xl; no browser, no packages.
var fs = require('fs'), path = require('path'), fakes = require('./fakes.js');
var t = fakes.runner('examples'), check = t.check;

var html = fs.readFileSync(path.join(fakes.ROOT, 'examples', 'live-cells', 'index.html'), 'utf8');
var script = (/<script>([\s\S]*?)<\/script>/.exec(html) || [])[1] || '';
// every control of the page: all of them write to Excel (sliders, the note, the buttons, the field of "add")
var controls = [];
html.replace(/<(input|select|textarea|button)\b[^>]*\bid="([^"]+)"/g, function (m, tag, id) { controls.push(id); return m; });

function open(xl) {
  var els = {}, n = 0;
  function el(id) {
    return els[id] || (els[id] = { id: id, disabled: false, textContent: '', className: '', value: '', children: [], style: {},
      addEventListener: function () {}, appendChild: function () {}, removeChild: function () {} });
  }
  var doc = { getElementById: el, createElement: function () { return el('made' + (++n)); } };
  new Function('window', 'document', 'xl', script)(xl ? { xl: xl } : {}, doc, xl);
  return els;
}
function xlOf(live) {
  var nothing = function () { return function () {}; }, later = function () { return Promise.resolve(null); };
  return { live: live, table: nothing, watch: nothing, onSelect: nothing, select: function () {}, get: later, text: later, set: later, append: later, goalSeek: later };
}

t.test('live-cells', function () {
  var els;
  check('the page has its controls and one script', controls.length >= 8 && script.length > 0, controls);
  els = open(xlOf(false));
  var on = controls.filter(function (id) { return !els[id] || els[id].disabled !== true; });
  // (a slider moved there showed "20000" for "20,000 won" while no formula followed, and "raise the goal"
  // set the goal to 0: the value of that cell is not among those the browser has)
  check('in a browser every control that writes to Excel is switched off', on.length === 0, 'still on: ' + on.join(' '));
  check('... and the page says so', els.mode.className === 'badge off' && els.foot.textContent.length > 0, [els.mode.className, els.foot.textContent]);
  els = open(xlOf(true));
  var off = controls.filter(function (id) { return els[id] && els[id].disabled; });
  check('on the sheet none is switched off', off.length === 0 && els.mode.className === '', 'off: ' + off.join(' '));
  els = open(null);
  check('opened as a plain file, without window.xl: it says so and does not fail', els.mode.className === 'badge off' && els.foot.textContent.length > 0);
});

module.exports = t.done();
