// What a page of today does: modules, fetch, a worker, storage, new syntax. Every result lands in window.__r.
import { twice } from './util.js';
const r = (window.__r = { module: twice(21) === 42 });
const done = (k, v) => { r[k] = v; document.getElementById('out').textContent = JSON.stringify(r); };
const lazy = await import('./lazy.js');
done('dynamicImport', lazy.default.value === 7);
try { const j = await (await fetch('data/info.json')).json(); done('fetchJson', j?.name === '정보'); } catch (e) { done('fetchJson', 'ERR ' + e.message); }
try { const t = await (await fetch('data/captions.vtt')).text(); done('fetchVtt', t.startsWith('WEBVTT')); } catch (e) { done('fetchVtt', 'ERR ' + e.message); }
try {
  const b = await (await fetch(new URL('../data/blob.bin', import.meta.url))).arrayBuffer();
  done('fetchBin', b.byteLength);
} catch (e) { done('fetchBin', 'ERR ' + e.message); }
try {
  const w = new Worker('js/worker.js');
  w.onmessage = (e) => done('worker', e.data === 12);
  w.onerror = (e) => done('worker', 'ERR ' + e.message);
  w.postMessage(4);
} catch (e) { done('worker', 'ERR ' + e.message); }
try {
  const n = Number(localStorage.getItem('xl-compat-opens') || 0) + 1;
  localStorage.setItem('xl-compat-opens', String(n));
  done('localStorage', n);
} catch (e) { done('localStorage', 'ERR ' + e.message); }
done('css', getComputedStyle(document.getElementById('h')).borderRadius === '7px' && getComputedStyle(document.getElementById('out')).color === 'rgb(1, 2, 3)');
const img = (id) => new Promise((ok) => { const i = document.getElementById(id); if (i.complete) { ok(i.naturalWidth > 0); } else { i.onload = () => ok(true); i.onerror = () => ok(false); } });
done('imgSpace', await img('pic'));
done('imgKorean', await img('pic2'));
done('secure', window.isSecureContext);
if (window.xl) {
  try { done('xlLive', xl.live); done('xlGet', await xl.get('A1')); } catch (e) { done('xlGet', 'ERR ' + e.message); }
}
// Large files the test run puts next to the page before it builds (tests/run-tests.ps1); a page as it lies here
// has none of them. window.__sha(name) leaves the SHA-256 of a file in window.__shaOut.
window.__big = ['data/big-plus.bin', 'data/all-plus.bin'];
window.__sha = (u) => {
  window.__shaOut = '';
  fetch(u).then((x) => x.arrayBuffer()).then((b) => crypto.subtle.digest('SHA-256', b))
    .then((d) => { window.__shaOut = Array.from(new Uint8Array(d), (x) => x.toString(16).padStart(2, '0')).join(''); })
    .catch((e) => { window.__shaOut = 'ERR ' + e.message; });
  return 'started';
};
done('finished', true);
