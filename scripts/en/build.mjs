// Builds the static English pages:  node scripts/en/build.mjs
// When the custom domain is ready, change SITE here and rebuild.
import { mkdirSync, writeFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { LESSONS } from './lessons.mjs';
const SITE = 'https://excel.coachxue.com';
const OUT = join(dirname(fileURLToPath(import.meta.url)), '../../en');
const esc = s => String(s).replace(/[&<>"]/g, c => ({ '&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;' }[c]));
const col = i => String.fromCharCode(65 + i);
const table = t => `<div class="table-scroll"><table><thead><tr>${t.head.map(h => `<th>${esc(h)}</th>`).join('')}</tr></thead><tbody>${t.rows.map(r => `<tr>${r.map(c => `<td>${esc(c)}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`;

function page({ path, zhPath, title, desc, type, depth, body, ld }) {
  const url = `${SITE}/en/${path}`, zh = `${SITE}/${zhPath === 'index.html' ? '' : zhPath}`;
  return `<!doctype html>
<html lang="en" data-theme="dark"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>${esc(title)}</title>
<meta name="description" content="${esc(desc)}">
<link rel="canonical" href="${url}">
<link rel="alternate" hreflang="en" href="${url}">
<link rel="alternate" hreflang="zh-Hant" href="${zh}">
<link rel="alternate" hreflang="x-default" href="${url}">
<meta property="og:type" content="${type}">
<meta property="og:title" content="${esc(title)}">
<meta property="og:description" content="${esc(desc)}">
<meta property="og:url" content="${url}">
<meta property="og:locale" content="en_US">
<meta name="twitter:card" content="summary">
<script type="application/ld+json">${JSON.stringify(ld).replace(/</g, '\\u003c')}</script>
<script>try{const t=localStorage.getItem('theme');if(t!==null)document.documentElement.dataset.theme=t||'light'}catch(e){}</script>
<link rel="preconnect" href="https://fonts.googleapis.com"><link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@500;600;700&family=JetBrains+Mono:wght@500;700&family=Noto+Sans+TC:wght@400;500;700;800&family=Noto+Serif+TC:wght@600;700;900&family=Space+Grotesk:wght@500;600;700&display=swap" media="print" onload="this.media='all'"><noscript><link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@500;600;700&family=JetBrains+Mono:wght@500;700&family=Noto+Sans+TC:wght@400;500;700;800&family=Noto+Serif+TC:wght@600;700;900&family=Space+Grotesk:wght@500;600;700&display=swap"></noscript>
<link rel="stylesheet" href="${depth}../styles.css">
<link rel="stylesheet" href="${depth}en.css">
<script defer src="/_vercel/insights/script.js"></script>
<script defer src="${depth}en.js"></script></head>
<body class="en-site">
<a class="skip-link" href="#main">Skip to main content</a>
<nav class="nav" aria-label="Site">
  <div class="brand"><a href="${depth}index.html"><span class="dot"></span><span>GRID / OPS</span></a></div>
  <div class="tools"><a class="btn" href="${depth}../${zhPath}" hreflang="zh-Hant" lang="zh-Hant">繁體中文</a><button class="btn" id="enTheme" type="button">Light mode</button></div>
</nav>
${body}
<footer class="en-footer"><a href="${depth}about.html">About and contact</a> · <a href="${depth}privacy.html">Privacy policy</a> · <a href="${depth}../${zhPath}" hreflang="zh-Hant" lang="zh-Hant">繁體中文</a></footer>
</body></html>
`;
}

const list = a => a.length < 2 ? `row ${a[0]}` : `rows ${a.slice(0, -1).join(', ')} and ${a.at(-1)}`;
function task(t, n) {
  const id = `q${n + 1}`, formula = /^=/.test(t.a?.[0] || '');
  const form = t.choices
    ? `<form class="en-choices"><fieldset aria-labelledby="${id}">${t.choices.map((c, k) => `<label><input type="radio" name="${id}" value="${k}"><span>${esc(c)}</span></label>`).join('')}</fieldset><button class="xc-btn primary">Check</button></form>`
    : `<form class="xc-input-row"><input class="xc-input" aria-labelledby="${id}" placeholder="${formula ? 'Type a formula' : 'Type the number'}"${formula ? '' : ' inputmode="decimal"'} autocomplete="off" autocapitalize="off" spellcheck="false"><button class="xc-btn primary">Check</button></form>`;
  const shown = t.shown || (typeof t.result === 'number' ? t.result.toLocaleString('en-US') : t.result);
  const and = a => a.length < 2 ? a[0] : `${a.slice(0, -1).join(', ')} and ${a.at(-1)}`;
  const answer = t.choices ? `<strong>${esc(t.choices[t.correct])}</strong>`
    : t.rule ? `<code>${esc(t.a[0])}</code> is TRUE for ${list(t.rule)}.`
    : t.names ? `<code>${esc(t.a[0])}</code> lists ${esc(and(t.names))}.`
    : formula ? `<code>${esc(t.a[0])}</code> returns <strong>${esc(shown)}</strong>` : `<strong>${esc(shown)}</strong>`;
  return `<section class="xc-task" data-answers="${esc(JSON.stringify(t.choices ? [String(t.correct)] : t.a))}"${t.abs ? ' data-abs="1"' : ''}>
<div class="xc-task-head"><span class="xc-task-num">${n + 1}</span></div>
<p class="xc-task-desc" id="${id}">${esc(t.q)}</p>
${form}
<div class="xc-feedback" role="status"></div>
<details class="en-more"><summary>Hint</summary><p>${esc(t.hint)}</p></details>
<details class="en-more"><summary>Answer</summary><p>${answer}</p><p>${esc(t.why)}</p></details>
</section>`;
}

function lesson(l, i) {
  const prev = LESSONS[i - 1], next = LESSONS[i + 1];
  const section = x => `<h2 id="${x.id}">${esc(x.h)}</h2>\n${x.table ? table(x.table) : ''}${x.code ? `<pre tabindex="0"><code>${esc(x.code)}</code></pre>${/^=.* # /m.test(x.code) || /^# .*\n=/m.test(x.code) ? '<p class="en-note">Skip lines that start with #, and don’t type text after a space and # on a formula line. A # that is part of a formula, such as H2#, stays.</p>' : ''}` : ''}${x.html || ''}`;
  const choose = { id: 'choose', h: l.choose.h, table: l.choose }, syntax = l.code && { id: 'syntax', h: l.code.h, code: l.code.text };
  const more = l.sections || [];
  // PivotTable lesson explains the idea before the reference table; formula lessons show syntax before the details
  const secs = (l.code && !['conditional-formatting', 'data-validation', 'tables-and-named-ranges', 'power-query', 'power-pivot-data-model'].includes(l.slug) ? [choose, syntax, ...more] : l.code ? [choose, ...more, syntax] : l.extra ? [...more, choose] : [choose, ...more]).concat(l.extra || []);
  const toc = [...secs.map(x => [x.id, x.h]), ['mistakes', l.points.h], ...(l.shortcuts ? [['shortcuts', 'Keyboard shortcuts']] : []), ['versions', 'Which versions work?'], ['practice', 'Practice'], ['goals', 'Check yourself']];
  const body = `<div class="layout">
<aside class="toc"><p class="toc-label">On this page</p><nav aria-label="On this page"><ul>${toc.map(([id, t]) => `<li><a href="#${id}">${esc(t)}</a></li>`).join('')}</ul></nav></aside>
<main class="lesson" id="main">
<div class="lesson-crumb"><a href="../index.html">All lessons</a></div>
<h1>${esc(l.h1)}</h1>
<div class="tldr"><strong>In short</strong><p>${esc(l.tldr)}</p></div>
<article class="md-body">
<p class="en-intro">${esc(l.intro)}</p>
${secs.map(section).join('\n')}
<h2 id="mistakes">${esc(l.points.h)}</h2>
${l.points.items.map(([h, p]) => `<h3>${esc(h)}</h3>${p}`).join('\n')}
${l.shortcuts ? `<h2 id="shortcuts">Keyboard shortcuts</h2>\n${table({ head: ['Action','Windows','Mac'], rows: l.shortcuts })}` : ''}
<h2 id="versions">Which versions work?</h2>
<p>${esc(l.compat)}</p>
<h2 id="practice">Practice</h2>
<p>${l.practiceIntro || 'Copy the table into cell A1 of a blank sheet and try each formula, or type your answer below.'}${l.tasks.some(t => /^=/.test(t.a?.[0] || '')) ? ' The checker compares your formula with the model answers, so a different formula that also works may not be recognized.' : ''}</p>
${l.data ? `<div class="xc-data-wrap"><div class="xc-data-cap en-cap"><span>${esc(l.data.caption)}</span><button class="xc-btn" type="button" id="enCopy">Copy table</button></div><div class="table-scroll"><table class="xc-data" id="enData"><thead><tr class="en-cols"><th></th>${l.data.head.map((_, c) => `<th>${col(c)}</th>`).join('')}</tr></thead><tbody>${[l.data.head, ...l.data.rows].map((r, n) => `<tr><th scope="row">${n + 1}</th>${r.map(c => n ? `<td>${esc(c)}</td>` : `<td><strong>${esc(c)}</strong></td>`).join('')}</tr>`).join('')}</tbody></table></div></div>` : ''}
<p class="en-score" aria-live="polite"><span id="enScore">0</span> of ${l.tasks.length} correct</p>
${l.tasks.map(task).join('\n')}
</article>
<div class="checklist" id="goals"><h3>Check yourself</h3>${l.goals.map((g, n) => `<label><input type="checkbox" data-key="${n}"><span class="box"></span><span class="txt">${esc(g)}</span></label>`).join('')}</div>
<div class="lesson-nav">${prev ? `<a class="btn" href="${prev.slug}.html">← ${esc(prev.title)}</a>` : `<a class="btn" href="../index.html">← All lessons</a>`}${next ? `<a class="btn primary" href="${next.slug}.html">${esc(next.title)} →</a>` : `<a class="btn primary" href="../index.html">All lessons →</a>`}</div>
</main></div>`;
  const path = `lessons/${l.slug}.html`;
  const url = `${SITE}/en/${path}`;
  const siteUrl = `${SITE}/en/`;
  const ld = {
    '@context': 'https://schema.org',
    '@graph': [
      { '@type': 'WebSite', '@id': `${siteUrl}#website`, name: 'GRID / OPS', url: siteUrl, inLanguage: 'en' },
      { '@type': 'WebPage', '@id': `${url}#webpage`, url, name: l.title, description: l.desc, inLanguage: 'en', isPartOf: { '@id': `${siteUrl}#website` }, breadcrumb: { '@id': `${url}#breadcrumb` }, mainEntity: { '@id': `${url}#article` } },
      { '@type': ['Article', 'LearningResource'], '@id': `${url}#article`, headline: l.h1, name: l.title, description: l.desc, url, inLanguage: 'en', isAccessibleForFree: true, learningResourceType: 'Lesson', teaches: l.goals, isPartOf: { '@id': `${siteUrl}#website` }, mainEntityOfPage: { '@id': `${url}#webpage` } },
      { '@type': 'BreadcrumbList', '@id': `${url}#breadcrumb`, itemListElement: [{ '@type': 'ListItem', position: 1, name: 'All lessons', item: siteUrl }, { '@type': 'ListItem', position: 2, name: l.title }] },
    ],
  };
  return page({ path, zhPath: `lessons/${l.zh}.html`, title: l.title, desc: l.desc, type: 'article', depth: '../', body, ld });
}

const indexTitle = 'Learn Excel with short, practical lessons';
const indexDesc = 'Free Excel lessons on formulas, lookups, PivotTables, conditional formatting and data validation, with small datasets and practice problems.';
const enSiteUrl = `${SITE}/en/`;
const indexLd = {
  '@context': 'https://schema.org',
  '@graph': [
    { '@type': 'WebSite', '@id': `${enSiteUrl}#website`, name: 'GRID / OPS', url: enSiteUrl, inLanguage: 'en' },
    { '@type': 'CollectionPage', '@id': `${enSiteUrl}#webpage`, url: enSiteUrl, name: indexTitle, description: indexDesc, inLanguage: 'en', isPartOf: { '@id': `${enSiteUrl}#website` }, mainEntity: { '@id': `${enSiteUrl}#itemlist` } },
    { '@type': 'ItemList', '@id': `${enSiteUrl}#itemlist`, name: indexTitle, itemListElement: LESSONS.map((l, idx) => ({ '@type': 'ListItem', position: idx + 1, name: l.title, url: `${enSiteUrl}lessons/${l.slug}.html` })) },
  ],
};
const index = page({ path: '', zhPath: 'index.html', title: indexTitle, desc: indexDesc, type: 'website', depth: '', ld: indexLd, body: `<main class="en-home" id="main">
<h1>Learn Excel by solving small, real problems</h1>
<p class="en-intro">Each lesson covers one topic, shows where people usually go wrong, and ends with practice you can check on the page.</p>
<ol class="en-list">${LESSONS.map(l => `<li><a href="lessons/${l.slug}.html"><h2>${esc(l.title)}</h2><p>${esc(l.tldr)}</p><span>${l.tasks.length} practice ${l.tasks.some(t => t.a) ? 'problems' : 'questions'}</span></a></li>`).join('')}</ol>
</main>` });

mkdirSync(join(OUT, 'lessons'), { recursive: true });
writeFileSync(join(OUT, 'index.html'), index);
LESSONS.forEach((l, i) => writeFileSync(join(OUT, 'lessons', l.slug + '.html'), lesson(l, i)));
console.log(`built ${LESSONS.length} lessons + index`);
