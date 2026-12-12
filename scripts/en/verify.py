"""Recalculate every practice answer and compare it with the stated result.
Run from the Excel folder:  uvx --with formulas python scripts/en/verify.py
"""
import json, os, re, subprocess, sys, warnings
warnings.filterwarnings('ignore')
import numpy as np, formulas

here = os.path.dirname(os.path.abspath(__file__))
data = json.loads(subprocess.check_output(['node', '--input-type=module', '-e',
    f"import {{LESSONS}} from 'file://{here.replace(' ', '%20')}/lessons.mjs'; console.log(JSON.stringify(LESSONS))"]))

def run(formula, grid):
    f = formulas.Parser().ast(re.sub(r'(\d+)%', lambda m: str(int(m[1]) / 100), formula))[1].compile()
    args = []
    for ref in f.inputs:
        m = re.fullmatch(r'([A-Z])(\d+)(?::([A-Z])(\d+))?', ref.replace('$', ''))
        c1, r1 = ord(m[1]) - 65, int(m[2]) - 1
        c2, r2 = (ord(m[3]) - 65, int(m[4]) - 1) if m[3] else (c1, r1)
        block = np.array([[grid[r][c] for c in range(c1, c2 + 1)] for r in range(r1, r2 + 1)], dtype=object)
        args.append(block if m[3] else block[0, 0])
    out = f(*args)
    return np.asarray(out, dtype=object).ravel()[0]

checked = bad = 0
for lesson in data:
    grid = [lesson['data']['head']] + lesson['data']['rows']
    for task in lesson['tasks']:
        for answer in task['a']:
            checked += 1
            try: got = run(answer, grid)
            except Exception as e: got = f'ERROR {type(e).__name__}: {e}'
            want = task['result']
            ok = abs(float(got) - want) < 1e-6 if isinstance(want, (int, float)) and not isinstance(got, str) else str(got) == str(want)
            if not ok:
                bad += 1; print('FAIL', lesson['slug'], answer, '=>', got, '| expected', want)
print(f'{checked} formulas checked, {bad} failed')
sys.exit(bool(bad))
