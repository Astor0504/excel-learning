// 「出錯怎麼辦」頁的小練習，以及跟主站同步的深色模式
try { if (localStorage.getItem('theme') === 'dark') document.documentElement.dataset.theme = 'dark'; } catch {}
document.addEventListener('click', e => {
  const b = e.target.closest('.fq button'); if (!b) return;
  const q = b.closest('.fq'), ok = [...q.querySelectorAll('button')].indexOf(b) === +q.dataset.correct;
  q.querySelectorAll('button').forEach(x => x.classList.remove('right', 'wrong')); b.classList.add(ok ? 'right' : 'wrong');
  q.querySelector('.fb').textContent = ok ? '答對了。' + q.dataset.why : '還不對，再想想看。';
});
document.addEventListener('DOMContentLoaded', () => {
  import('./scroll-focus.js'); // 能捲的表格與公式框才讓鍵盤停留
  // 整串都是連結的清單：拉高到手指好按
  document.querySelectorAll('.fix-page :is(ul,ol):not(.fix-list)').forEach(l => {
    if ([...l.children].every(li => li.firstElementChild?.tagName === 'A' && li.textContent === li.firstElementChild.textContent)) l.classList.add('fix-links');
  });
  const h = [...document.querySelectorAll('.fix-page h2')].find(x => x.textContent.trim() === '想從頭學');
  if (h?.nextElementSibling?.tagName === 'UL') h.nextElementSibling.classList.add('fix-next');
});
