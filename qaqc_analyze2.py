import json, re

out = json.load(open('qaqc_output.json', encoding='utf-8'))
# lab_rows not saved in latest output; re-parse quickly
text = open('appendix_c_text.txt', encoding='utf-8').read()
lines = text.splitlines()

USCS_SINGLE = r'(?:GW|GP|GM|GC|SW|SP|SM|SC|ML|CL|OL|MH|CH|OH|PT)'
USCS_RE = re.compile('^' + USCS_SINGLE + '(?:-' + USCS_SINGLE + ')?$')

rows = []
for ln in lines:
    m = re.match(r'^\s*(BH-\d+)\s+(ss-\d+)\s+(\d+\.\d+-\d+\.\d+)\s+(\S+)\s+(.*)', ln)
    if not m:
        continue
    bh, sm, dp, w, rest = m.groups()
    toks = rest.split()
    ui = None
    for i, t in enumerate(toks):
        if USCS_RE.match(t):
            ui = i
            break
    uscs = toks[ui] if ui is not None else '?'
    desc = ' '.join(toks[ui + 1:]) if ui is not None else rest
    try:
        wv = float(w)
    except Exception:
        wv = None
    rows.append((bh, sm, dp, wv, uscs, desc))

print('=== water content >= 45% (sorted desc) ===')
hi = [r for r in rows if r[3] is not None and r[3] >= 45]
for bh, sm, dp, w, uscs, desc in sorted(hi, key=lambda r: -r[3]):
    print(f'{bh} {sm} {dp} w={w:.2f}% {uscs:6s} | {desc[:58]}')

print()
print('=== water content >= 60% ===')
for bh, sm, dp, w, uscs, desc in sorted([r for r in rows if r[3] is not None and r[3] >= 60], key=lambda r: -r[3]):
    print(f'{bh} {sm} {dp} w={w:.2f}% {uscs:6s} | {desc[:58]}')

print()
vals = [r[3] for r in rows if r[3] is not None]
print(f'water stats: n={len(vals)} min={min(vals):.2f} max={max(vals):.2f}')

print()
print('=== CE / SPT correction factor per borehole ===')
cur = None
seen = {}
for ln in lines:
    m = re.search(r'BOREHOLE NO:\s*(BH-\d+)', ln)
    if m:
        cur = m.group(1)
    m2 = re.search(r'CE:\s*([\d.]+)', ln)
    if m2 and cur:
        seen[cur] = m2.group(1)
for k in sorted(seen, key=lambda x: int(x.split('-')[1])):
    print(f'{k}: CE={seen[k]}')
