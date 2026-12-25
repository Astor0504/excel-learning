/* scroll-focus.js — 可以捲的表格、公式與程式碼框：Tab 停得到、方向鍵能捲、報讀有名稱。
 * 畫面放得下、不用捲的就不加，免得 Tab 多停一次。中文課（app.js）、出錯怎麼辦（fix.js）、英文版（en/en.js）共用。
 */
const BOX = '.table-scroll, .xc-data-wrap, .xc-demo-board, .sheet .scroll, main pre, .cd-card pre, .kb';
const EN = document.documentElement.lang === 'en';

function label(el) {
  if (el.matches('pre')) return EN ? 'Code, scrollable' : '公式或程式碼，可捲動';
  if (el.matches('.kb')) return '鍵盤圖，可左右捲動';
  const cap = el.querySelector('caption')?.textContent.trim();
  return EN ? `${cap || 'Table'}, scrollable` : `${cap || '表格'}，可左右捲動`;
}
function sync() {
  document.querySelectorAll(BOX).forEach(el => {
    if (!el.clientWidth) return; // 還收在別的分頁裡，打開時再量
    const s = getComputedStyle(el), scrolls = v => v === 'auto' || v === 'scroll';
    const on = (scrolls(s.overflowX) && el.scrollWidth > el.clientWidth + 1) || (scrolls(s.overflowY) && el.scrollHeight > el.clientHeight + 1);
    if (on) {
      el.tabIndex = 0;
      el.setAttribute('role', 'group');
      el.setAttribute('aria-label', label(el));
    } else if (el !== document.activeElement) ['tabindex', 'role', 'aria-label'].forEach(a => el.removeAttribute(a));
  });
}
let timer = 0;
const later = () => { timer ||= setTimeout(() => { timer = 0; sync(); }, 60); };
new MutationObserver(later).observe(document.body, { childList: true, subtree: true, attributes: true, attributeFilter: ['class', 'open'] });
addEventListener('resize', later);
document.fonts?.ready.then(later);
later();
