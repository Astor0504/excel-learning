/* lesson-tabs.js — 把 lesson 頁內容分成 4 個 tab（講解 / 練習 / 知識 / 參考）。
 * 必須排在 xlsx-integrator.js 之後：它一定會發出 ready（成功或失敗都會），
 * 在那之前不分頁，不然網路慢的時候練習會留在分頁外面。
 */
(function(){
  function init(){
    var lesson = document.querySelector('main.lesson');
    if (!lesson) return;
    if (lesson.dataset.tabsInited || lesson.hasAttribute('data-tabs-initialized')) return;

    var mdBody = lesson.querySelector('.md-body');
    if (!mdBody) return;
    lesson.dataset.tabsInited = '1';
    lesson.setAttribute('data-tabs-initialized', '1');

    var slug = document.body.getAttribute('data-lesson-slug') || 'default';
    var variant = document.body.getAttribute('data-lesson-variant') || '';
    var KEY = 'lesson-tab-' + slug + (variant ? ':' + variant : '');

    // 1. 蒐集 tab 內容
    var studyNodes = [];   // 原有講解（from .md-body 內容）
    var practiceNodes = [];// 互動 + 微任務
    var knowledgeNodes = [];// 深度知識 + VBA
    var referenceNodes = [];// 快捷鍵 + meta
    var metaNodes = [];    // 學習小檔案（放在講解最後）

    // 先把 .md-body 既有的子元素全部視為「講解」內容
    // 但排除後來 xlsx-integrator 插入的 .xc-section（這些會另外分派）
    Array.from(mdBody.children).forEach(function(n){
      if (n.classList && n.classList.contains('xc-section')) return;
      studyNodes.push(n);
    });
    var prefersStudy = variant !== 'command' && (
      studyNodes.length >= 3 ||
      studyNodes.some(function(n){
        var tag = n.tagName || '';
        return /^H[2-4]$/.test(tag)
          || tag === 'TABLE'
          || tag === 'PRE'
          || tag === 'BLOCKQUOTE'
          || tag === 'IMG'
          || (n.classList && (
            n.classList.contains('formula-demo')
            || n.classList.contains('mac-kb')
            || n.classList.contains('wps-callout')
          ));
      })
    );

    // 分派 xlsx-integrator 的 sections（可能在 .lesson 下面，不一定在 .md-body 裡）
    lesson.querySelectorAll('.xc-section[data-xc-type]').forEach(function(sec){
      var t = sec.getAttribute('data-xc-type');
      if (t === 'meta') metaNodes.push(sec);
      else if (t === 'demo') studyNodes.push(sec);
      else if (t === 'practice-inter' || t === 'practice-pro' || t === 'hands') practiceNodes.push(sec);
      else if (t === 'knowledge' || t === 'vba') knowledgeNodes.push(sec);
      else if (t === 'shortcuts') referenceNodes.push(sec);
    });

    // 清空 mdBody（準備重裝）
    while (mdBody.firstChild) mdBody.removeChild(mdBody.firstChild);

    // 2. 組 tabs 清單（僅保留有內容的 tab）
    var tabs = [
      { id: 'study', label: '講解', icon: '📖', nodes: studyNodes },
      { id: 'practice', label: '練習', icon: '🎯', nodes: practiceNodes },
      { id: 'knowledge', label: '知識', icon: '📚', nodes: knowledgeNodes },
      { id: 'reference', label: '參考', icon: '⌨️', nodes: referenceNodes },
    ].filter(function(t){ return t.nodes.length > 0; });

    if (tabs.length <= 1) {
      // 單 tab 無必要切分，把全部內容塞回去即可
      studyNodes.concat(practiceNodes,knowledgeNodes,referenceNodes).forEach(function(n){
        mdBody.appendChild(n);
      });
      metaNodes.forEach(function(n){ mdBody.appendChild(n); });
      return;
    }

    // 3. 學習小檔案跟著講解走，不擋在課文前面
    var home = tabs[0].nodes;
    metaNodes.forEach(function(n){ home.push(n); });

    // 4. 建 tab bar
    var bar = document.createElement('div');
    bar.className = 'lt-bar';
    bar.setAttribute('role', 'tablist');
    bar.setAttribute('aria-label', '本課分頁');
    var badges = {
      practice: countItems(practiceNodes, '.xc-task, .xc-hands-item'),
      knowledge: countItems(knowledgeNodes, '.xc-know, .xc-vba'),
      reference: countItems(referenceNodes, '.xc-sc-list li'),
    };

    tabs.forEach(function(t){
      var btn = document.createElement('button');
      btn.className = 'lt-tab';
      btn.type = 'button';
      btn.id = 'lt-tab-' + t.id;
      btn.setAttribute('data-tab', t.id);
      btn.setAttribute('role', 'tab');
      btn.setAttribute('aria-controls', 'lt-panel-' + t.id);
      var cnt = badges[t.id];
      btn.innerHTML = '<span class="lt-icon" aria-hidden="true">' + t.icon + '</span>' +
        '<span class="lt-label">' + t.label + '</span>' +
        (cnt ? '<span class="lt-badge">' + cnt + '</span>' : '');
      btn.addEventListener('click', function(){ show(t.id, true); });
      bar.appendChild(btn);
    });
    // 鍵盤：左右鍵換分頁，Home／End 到頭尾
    bar.addEventListener('keydown', function(e){
      var list = Array.from(bar.querySelectorAll('.lt-tab')), i = list.indexOf(document.activeElement);
      if (i < 0) return;
      var next = { ArrowRight: i + 1, ArrowLeft: i - 1, Home: 0, End: list.length - 1 }[e.key];
      if (next === undefined) return;
      e.preventDefault();
      var btn = list[(next + list.length) % list.length];
      btn.focus({ preventScroll: true });
      show(btn.getAttribute('data-tab'), true);
    });
    mdBody.appendChild(bar);

    // 5. 建 panel 並塞入對應節點
    var panels = {};
    tabs.forEach(function(t){
      var panel = document.createElement('div');
      panel.className = 'lt-panel';
      panel.id = 'lt-panel-' + t.id;
      panel.setAttribute('role', 'tabpanel');
      panel.setAttribute('aria-labelledby', 'lt-tab-' + t.id);
      panel.setAttribute('data-panel', t.id);
      t.nodes.forEach(function(n){ panel.appendChild(n); });
      mdBody.appendChild(panel);
      panels[t.id] = panel;
    });
    lesson.querySelectorAll('.xc-integrated').forEach(function(c){ c.remove(); }); // 內容都搬進分頁了，空殼拿掉

    // 6. 顯示：從 localStorage 讀；第一次進課時，若有練習 tab 就優先打開練習
    var saved = null;
    try { saved = localStorage.getItem(KEY); } catch(e){}
    var preferred = lesson.getAttribute('data-default-tab')
      || document.body.getAttribute('data-default-tab')
      || null;
    var initial = saved && panels[saved]
      ? saved
      : (preferred && panels[preferred]
        ? preferred
        : ((prefersStudy && panels.study)
          ? 'study'
          : (panels.practice ? 'practice' : tabs[0].id)));
    show(initial, false);

    function show(id, persist){
      Object.keys(panels).forEach(function(k){
        panels[k].classList.toggle('is-active', k === id);
      });
      bar.querySelectorAll('.lt-tab').forEach(function(b){
        var on = b.getAttribute('data-tab') === id;
        b.classList.toggle('is-active', on);
        b.setAttribute('aria-selected', on ? 'true' : 'false');
        b.tabIndex = on ? 0 : -1;
      });
      if (persist) {
        try { localStorage.setItem(KEY, id); } catch(e){}
        // 換分頁就從那一頁的開頭看起：分頁列停在頂端時，內容要接在它下面
        var stick = parseFloat(getComputedStyle(bar).top) || 0;
        var top = mdBody.getBoundingClientRect().top + panels[id].offsetTop - mdBody.offsetTop; // 不受淡入動畫的位移影響
        var gap = top - stick - bar.offsetHeight - 12;
        if (gap < 0 || gap > window.innerHeight * 0.6) {
          window.scrollTo({ top: window.pageYOffset + gap, behavior: 'smooth' });
        }
      }
    }

    function countItems(nodes, sel){
      var n = 0;
      nodes.forEach(function(x){ n += x.querySelectorAll(sel).length; });
      return n;
    }
  }

  if (window.__xcState === 'loading') document.addEventListener('xlsx-integrator:ready', init, { once: true });
  else init();
})();
