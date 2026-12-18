#!/usr/bin/env python3
"""從 scripts/fix/f*.json 產生 fix/*.html（Excel 出錯怎麼辦）和目錄 fix/index.html。
用法：python3 scripts/build_fix.py [--check]。改內容只改 JSON，重跑後再跑工作站的 tools/site_pages.py、tools/seo_apply.py。
"""
import glob, html, json, os, re, sys
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__))); OUT = f'{ROOT}/fix'
esc = lambda s: html.escape(str(s), quote=True)
TITLE = {os.path.basename(p)[:-5]: re.search(r'<h1>(.*?)</h1>', open(p, encoding='utf-8').read())[1] for p in glob.glob(f'{ROOT}/lessons/P*.html')}
FX = re.compile(r'(=[A-Z][A-Z.]*\((?:[^()"]|"[^"]*"|\((?:[^()"]|"[^"]*"|\((?:[^()"]|"[^"]*"|\([^()]*\))*\))*\))*\)|#(?:N/A|VALUE!|REF!|NAME\?|DIV/0!|SPILL!|溢出!))')
def rich(s): return ''.join(f'<code>{esc(x)}</code>' if i % 2 else esc(x) for i, x in enumerate(FX.split(str(s))))
def val(v): return {True: 'TRUE', False: 'FALSE'}[v] if isinstance(v, bool) else v

def page(title, desc, body):
    return f'''<!doctype html>
<html lang="zh-TW"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{esc(title)}</title>
<meta name="description" content="{esc(desc)}">
<script src="../fix.js"></script>
<link rel="stylesheet" href="../styles.css"><link rel="stylesheet" href="../fix.css">
<script defer src="/_vercel/insights/script.js"></script></head><body>
<nav class="nav"><div class="brand"><a href="../index.html" style="color:inherit;text-decoration:none;display:flex;align-items:center;gap:10px"><span class="dot"></span> Excel 學習地圖</a></div>
<div class="tools"><a class="btn" href="index.html">出錯怎麼辦</a></div></nav>
<main class="fix-page" id="main">
{body}
</main>
<footer>Excel 學習地圖</footer></body></html>
'''

def sheet(c):
    td = lambda v: f'<td class="n">{v}</td>' if isinstance(v, (int, float)) and not isinstance(v, bool) else f'<td>{esc(val(v))}</td>'
    h = f'<div class="sheet"><p>{rich(c["caption"])}</p><div class="scroll" tabindex="0"><table><thead><tr><th></th>' + ''.join(f'<th scope="col">{chr(65 + i)}</th>' for i in range(len(c['head']))) + '</tr></thead><tbody>'
    h += '<tr class="head"><th scope="row">1</th>' + ''.join(f'<td>{esc(x)}</td>' for x in c['head']) + '</tr>'
    h += ''.join(f'<tr><th scope="row">{i}</th>' + ''.join(map(td, r)) + '</tr>' for i, r in enumerate(c['rows'], 2))
    h += '</tbody></table></div>'
    if c.get('formula'):
        h += f'<pre tabindex="0">{esc(c["formula"])}</pre>'
    if 'expect' in c and c['expect'] != '':
        h += f'<p class="res">結果：<code>{esc(val(c["expect"]))}</code></p>'
    return h + f'<p style="margin:0">{rich(c["explain"])}</p></div>'

def article(d, al):
    n_all = len(al)
    b = f'<p><a href="index.html">← Excel 出錯怎麼辦</a></p><h1>{esc(d["seo_title"])}</h1><div class="fix-quick"><strong>先試這個</strong><p>{rich(d["quick"])}</p></div>'
    b += '<p><strong>排查重點</strong></p><ol>' + ''.join(f'<li><a href="#c{i}">{rich(c["h"])}</a></li>' for i, c in enumerate(d['causes'], 1)) + '</ol>'
    for i, c in enumerate(d['causes'], 1):
        b += f'<h2 id="c{i}">{i}. {rich(c["h"])}</h2><p><strong>怎麼確認：</strong>{rich(c["check"])}</p><h3>怎麼做</h3><ol>' + ''.join(f'<li>{rich(s)}</li>' for s in c['steps']) + '</ol>'
        if c.get('note'): b += f'<p>{rich(c["note"])}</p>'
        b += ''.join(map(sheet, c.get('cases') or []))
        if c.get('inline_link'):
            il = c['inline_link']
            b += f'<p>延伸閱讀：<a href="../lessons/{il["lesson"]}.html">{esc(il["text"])}</a></p>'
    b += '<h2>怎麼避免再發生</h2><ul>' + ''.join(f'<li>{rich(x)}</li>' for x in d['prevent']) + '</ul>'
    if d.get('compat', '').strip(): b += f'<h2>版本與相容性</h2><p>{rich(d["compat"])}</p>'
    if d.get('wps', '').strip(): b += f'<h2>用 WPS 的話</h2><p>{rich(d["wps"])}</p>'
    if d.get('faq'):
        b += '<h2>常見問答</h2>' + ''.join(f'<h3>{rich(item["q"])}</h3><p>{rich(item["a"])}</p>' for item in d['faq'])
    if d.get('practice'):
        b += '<h2>試試看</h2>' + ''.join(f'<section class="fq" data-correct="{q["correct"]}" data-why="{esc(q["why"])}"><h3>{i}. {rich(q["q"])}</h3>' + ''.join(f'<button type="button">{rich(x)}</button>' for x in q['choices']) + '<p class="fb" role="status"></p></section>' for i, q in enumerate(d['practice'], 1))
    if d.get('related_links'):
        b += '<h2>想從頭學</h2><ul>' + ''.join(f'<li><a href="../lessons/{x["lesson"]}.html">{esc(x["text"])}（{TITLE[x["lesson"]]}）</a></li>' for x in d['related_links']) + '</ul>'
    else:
        b += '<h2>想從頭學</h2><ul>' + ''.join(f'<li><a href="../lessons/{s}.html">{TITLE[s]}</a></li>' for s in d['related']) + '</ul>'
    b += '<h2>其他常見問題</h2><ul>' + ''.join(f'<li><a href="{x["slug"]}.html">{esc(x["seo_title"])}</a></li>' for x in al if x['id'] != d['id'] and (x['id'] - d['id']) % n_all <= 4) + '</ul>'
    b += '<h2>官方說明</h2><ul>' + ''.join(f'<li><a href="{esc(s["url"])}" rel="noopener" target="_blank">{esc(s["title"])}</a></li>' for s in d['sources']) + '</ul>'
    return page(d['seo_title'], d['description'], b)

def main(check):
    al = sorted((json.load(open(p, encoding='utf-8')) for p in glob.glob(f'{ROOT}/scripts/fix/f*.json')), key=lambda d: d['id'])
    if [d['id'] for d in al] != list(range(1, len(al) + 1)) or len(al) < 15: raise SystemExit('篇數不完整')
    files = {d['slug'] + '.html': article(d, al) for d in al}
    g = lambda ids: '<ul class="fix-list">' + ''.join(f'<li><a href="{d["slug"]}.html"><strong>{esc(d["seo_title"])}</strong><span>{esc(d["description"])}</span></a></li>' for d in al if d['id'] in ids) + '</ul>'
    files['index.html'] = page(f'Excel 出錯怎麼辦？{len(al)} 個常見錯誤與排錯做法', 'Excel 出現 #N/A、#VALUE!、#SPILL!，或樞紐分析表沒更新、條件式格式整列變色、CSV 亂碼？依畫面上看到的狀況找原因，每頁都有可照做的步驟與範例。',
        '<h1>Excel 出錯怎麼辦？</h1><p>找到跟你畫面最像的一項，照著步驟先確認原因再修。</p><h2>格子裡出現錯誤代碼</h2>' + g(range(1, 8)) + '<h2>沒有錯誤代碼，但結果不對</h2>' + g(range(8, 17)) + '<h2>進階格式與報表標示</h2>' + g(range(17, len(al) + 1)))
    n = 0; os.makedirs(OUT, exist_ok=True)
    for name, t in files.items():
        p = f'{OUT}/{name}'; old = open(p, encoding='utf-8').read() if os.path.exists(p) else ''
        for pat, tail in ((r'\n?<!-- seo:start -->.*?<!-- seo:end -->', '</head>'), (r'<!-- legal:start -->.*?<!-- legal:end -->', '</footer>')):
            m = re.search(pat, old, re.S)
            if m: t = t.replace(tail, m[0] + tail, 1)
        if t != old:
            n += 1
            if not check: open(p, 'w', encoding='utf-8').write(t)
    print(f'{len(files)} 頁，{"待更新" if check else "已更新"} {n} 頁'); return bool(check and n)
if __name__ == '__main__': sys.exit(main('--check' in sys.argv))
