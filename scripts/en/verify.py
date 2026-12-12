"""Recalculate every practice answer and compare it with the stated result.
Run from the Excel folder:  uvx --with formulas python scripts/en/verify.py
"""
import json, os, re, subprocess, sys, warnings
warnings.filterwarnings('ignore')
import datetime
import numpy as np, formulas, schedula

# The library's TRIM only strips the ends. Excel also reduces runs of spaces between words to one
# (support.microsoft.com, TRIM function), so use that definition here.
formulas.get_functions()['TRIM'] = lambda t: re.sub(' +', ' ', str(np.asarray(t, dtype=object).ravel()[0])).strip(' ')

here = os.path.dirname(os.path.abspath(__file__))
data = json.loads(subprocess.check_output(['node', '--input-type=module', '-e',
    f"import {{LESSONS}} from 'file://{here.replace(' ', '%20')}/lessons.mjs'; console.log(JSON.stringify(LESSONS))"]))

def cell(v):
    if v == '': return schedula.EMPTY
    # ISO dates become Excel serial numbers
    if isinstance(v, str) and re.fullmatch(r'\d{4}-\d\d-\d\d', v):
        return (datetime.date.fromisoformat(v) - datetime.date(1899, 12, 30)).days
    return v

def shift(formula, row):
    # Move references without a row $ from row 2 to the given row, as Excel does
    parts = formula.replace('ROW()', str(row)).split('"')
    for i in range(0, len(parts), 2):
        parts[i] = re.sub(r'(\$?[A-Z])(\d+)(?![\d(])', lambda m: f'{m[1]}{int(m[2]) + row - 2}', parts[i])
    return '"'.join(parts)

def expand(formula, d):
    if d: formula = re.sub(r'\b([A-Z]):([A-Z])\b', lambda m: f"{m[1]}1:{m[2]}{len(d['rows']) + 1}", formula)
    # Structured references and named values, as seen from row 2
    if d and 'table' in d:
        col = lambda n: chr(65 + d['head'].index(n))
        last = len(d['rows']) + 1
        formula = re.sub(r'(?:%s)?\[@(\w+)\]' % d['table'], lambda m: f'{col(m[1])}2', formula)
        formula = re.sub(r'%s\[(\w+)\]' % d['table'], lambda m: f'{col(m[1])}2:{col(m[1])}{last}', formula)
        for n, v in d.get('names', {}).items(): formula = formula.replace(n, str(v))
    return formula

def run(formula, grid, whole=False):
    f = formulas.Parser().ast(re.sub(r'(\d+)%', lambda m: str(int(m[1]) / 100), formula))[1].compile()
    args = []
    for ref in f.inputs:
        m = re.fullmatch(r'([A-Z])(\d+)(?::([A-Z])(\d+))?', ref.replace('$', ''))
        c1, r1 = ord(m[1]) - 65, int(m[2]) - 1
        c2, r2 = (ord(m[3]) - 65, int(m[4]) - 1) if m[3] else (c1, r1)
        block = np.array([[grid[r][c] for c in range(c1, c2 + 1)] for r in range(r1, r2 + 1)], dtype=object)
        args.append(block if m[3] else block[0, 0])
    out = f(*args)
    out = np.asarray(out, dtype=object)
    return out if whole else out.ravel()[0]

checked = bad = 0
def same(got, want):
    if isinstance(want, (int, float)) and not isinstance(got, str): return abs(float(got) - want) < 1e-6
    return str(got) == str(want)

for lesson in data:
    d = lesson.get('data')
    grid = d and [d['head']] + [[cell(v) for v in r] for r in d['rows']]
    for task in lesson['tasks']:
        if 'choices' in task:
            assert 0 <= task['correct'] < len(task['choices']); continue
        if 'rule' in task:
            for f in task['a']:
                checked += 1
                try: got = [r for r in range(2, len(grid) + 1) if bool(run(shift(f, r), grid))]
                except Exception as e: got = f'ERROR {type(e).__name__}: {e}'
                if got != task['rule']: bad += 1; print('FAIL', lesson['slug'], f, '=>', got, '| expected', task['rule'])
            continue
        if 'names' in task:
            for f in task['a']:
                checked += 1
                try: got = [str(r[0]) for r in run(f, grid, True)]
                except Exception as e: got = f'ERROR {type(e).__name__}: {e}'
                if got != task['names']: bad += 1; print('FAIL', lesson['slug'], f, '=>', got, '| expected', task['names'])
            continue
        fs = [task['check']] if 'check' in task else task['a']
        if 'check' in task and not task['a'][0].startswith('=') and float(task['a'][0]) != task['result']: bad += 1; print('FAIL answer/result differ', task['q'])
        for f in fs:
            checked += 1
            try: got = run(expand(f, d), grid)
            except Exception as e: got = f'ERROR {type(e).__name__}: {e}'
            if not same(got, task['result']): bad += 1; print('FAIL', lesson['slug'], f, '=>', got, '| expected', task['result'])
print(f'{checked} formulas checked, {bad} failed')
sys.exit(bool(bad))
