// The data file is loaded by script. Inside Excel on Windows the page is served like on a web server, so
// this works. From a plain file:// address (the browser path of a Mac) browsers refuse it: the fallback
// below shows the built-in numbers instead, so the page stays usable everywhere.
(function () {
  var fallback = [
    { team: '기획', done: 72 }, { team: '디자인', done: 55 }, { team: '개발', done: 64 }, { team: '검증', done: 38 }
  ];
  function show(rows, label) {
    document.getElementById('src').textContent = label;
    var list = document.getElementById('list');
    list.innerHTML = rows.map(function (r) {
      return '<li><div class="row"><span>' + r.team + '</span><b>' + r.done + '%</b></div><div class="track"><div class="fill" data-w="' + r.done + '"></div></div></li>';
    }).join('');
    requestAnimationFrame(function () {
      [].forEach.call(list.querySelectorAll('.fill'), function (el) { el.style.width = el.getAttribute('data-w') + '%'; });
    });
  }
  fetch('data/progress.json')
    .then(function (r) { return r.json(); })
    .then(function (rows) { show(rows, 'data/progress.json 에서 읽음'); })
    .catch(function () { show(fallback, '내장 값 (파일을 직접 열었을 때)'); });

  document.getElementById('add').addEventListener('click', function () {
    var memo = document.getElementById('memo'), text = memo.value.trim();
    if (!text) { memo.focus(); return; }
    var li = document.createElement('li');
    li.textContent = text;
    document.getElementById('todo').appendChild(li);
    memo.value = '';
    memo.focus();
  });
})();
