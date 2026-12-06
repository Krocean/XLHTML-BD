'use strict';
// All tests of this folder, one after the other:  node tests/js/run.js
// Node alone: no Excel, no browser, no packages. The exit code is 1 when a check failed.
var fs = require('fs'), path = require('path');
var files = fs.readdirSync(__dirname).filter(function (f) { return /\.test\.js$/.test(f); }).sort();
files.reduce(function (before, f) {
  return before.then(function (sum) {
    console.log('== ' + f);
    return Promise.resolve(require(path.join(__dirname, f))).then(function (failed) { return sum + (failed || 0); });
  });
}, Promise.resolve(0)).then(function (sum) {
  console.log(sum ? 'FAILED: ' + sum + ' check(s)' : 'all passed');
  process.exitCode = sum ? 1 : 0;
});
