"""Static checks for the built pages: python3 scripts/en/check_pages.py"""
import glob, json, os, re, sys
bad = 0; titles = {}; descs = {}
for f in sorted(glob.glob('en/lessons/*.html') + ['en/index.html']):
    s = open(f).read(); json.loads(re.search(r'ld\+json">(.*?)</script>', s)[1])
    miss = [h for h in re.findall(r'(?:href|src)="(?!http|#|/)([^"#]+)', s) if not os.path.exists(os.path.join(os.path.dirname(f), h))]
    ids = re.findall(r'\bid="([^"]+)', s); anch = [a for a in re.findall(r'href="#([^"]+)', s) if a not in ids]
    t = re.search('<title>(.*?)</title>', s)[1]; d = re.search('name="description" content="(.*?)"', s)[1]
    zh = set(re.findall(r'[一-鿿]+', s)) - {'繁體中文'}
    p = []
    if miss or anch: p.append(f'broken {miss + anch}')
    if len(ids) != len(set(ids)): p.append('duplicate ids')
    if s.count('<h1') != 1: p.append('h1')
    if zh: p.append(f'chinese {zh}')
    if 'undefined' in s or '[object' in s: p.append('undefined')
    if len(t) > 60 or not 110 <= len(d) <= 165: p.append(f'title {len(t)} desc {len(d)}')
    if t in titles or d in descs: p.append('duplicate title/desc')
    titles[t] = descs[d] = f; bad += bool(p)
    if p: print(f, p)
print(len(titles), 'pages checked,', bad, 'with problems'); sys.exit(bool(bad))
