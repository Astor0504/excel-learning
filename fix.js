// 「出錯怎麼辦」頁的小練習，以及跟主站同步的深色模式
try { if (localStorage.getItem('theme') === 'dark') document.documentElement.dataset.theme = 'dark'; } catch {}
document.addEventListener('click', e => {
  const b = e.target.closest('.fq button'); if (!b) return;
  const q = b.closest('.fq'), ok = [...q.querySelectorAll('button')].indexOf(b) === +q.dataset.correct;
  q.querySelectorAll('button').forEach(x => x.classList.remove('right', 'wrong')); b.classList.add(ok ? 'right' : 'wrong');
  q.querySelector('.fb').textContent = ok ? '答對了。' + q.dataset.why : '還不對，再想想看。';
});
