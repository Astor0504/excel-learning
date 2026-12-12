// Run in the browser console on /en/index.html. Returns "tasks, right answers accepted, wrong answers rejected, overflow px" per lesson at 375px.
(async () => {
  for (const f of ['/en/en.js', '/en/en.css']) await fetch(f, { cache: 'reload' });
  const out = {};
  for (const a of document.querySelectorAll('.en-list a')) {
    const f = document.createElement('iframe'); f.style.cssText = 'width:375px;height:800px'; f.src = a.href;
    document.body.append(f); await new Promise(r => { f.onload = r; }); await new Promise(r => setTimeout(r, 300));
    const d = f.contentDocument, T = [...d.querySelectorAll('.xc-task')];
    const go = (t, v) => { const i = t.querySelector('.xc-input'); if (i) i.value = v; else t.querySelector(`input[value="${v}"]`).checked = true; t.querySelector('form').requestSubmit(); return t.querySelector('.xc-feedback').textContent; };
    const ans = t => JSON.parse(t.dataset.answers);
    const good = T.every(t => ans(t).every(x => go(t, x) === 'Correct.'));
    const wrong = T.every(t => { const x = ans(t)[0]; return go(t, t.querySelector('.xc-input') ? (x.startsWith('=') ? '=SUM(Z1)' : '1') : String((+x + 1) % 3)) !== 'Correct.'; });
    out[a.getAttribute('href').slice(8, -5)] = [T.length, good, wrong, d.documentElement.scrollWidth - f.clientWidth].join(); f.remove();
  }
  return out;
})()
