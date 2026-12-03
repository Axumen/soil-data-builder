import re, json

text = open('appendix_c_text.txt', encoding='utf-8').read()
lines = text.splitlines()

USCS_SINGLE = r'(?:GW|GP|GM|GC|SW|SP|SM|SC|ML|CL|OL|MH|CH|OH|PT)'
USCS_RE = re.compile(r'^' + USCS_SINGLE + r'(?:-' + USCS_SINGLE + r')?$')

def uscs_tokens(s):
    return [t for t in s.split() if USCS_RE.match(t)]

depth_re = re.compile(r'\((\d+\.\d+)-(\d+\.\d+)\s*m?\)')
samp_re = re.compile(r'\b(ss-\d+|cs-\d+)\b')
bh_header_re = re.compile(r'BOREHOLE NO:\s*(BH-\d+)')

# ---------------- Parse LAB index property tables ----------------
lab_rows = []
for ln in lines:
    m = re.match(r'^\s*(BH-\d+)\s+(ss-\d+|cs-\d+)\s+(\d+\.\d+-\d+\.\d+)\s+(.+)$', ln)
    if not m:
        continue
    bh, sample, depth, rest = m.groups()
    toks = rest.split()
    if not toks:
        continue
    water = toks[0]
    uscs_idx = None
    for i, t in enumerate(toks[1:], start=1):
        if USCS_RE.match(t):
            uscs_idx = i
            break
    if uscs_idx is None:
        lab_rows.append(dict(bh=bh, sample=sample, depth=depth, water=water,
                             LL='', PL='', PI='', USCS='', desc=' '.join(toks[1:]),
                             note='NO_USCS', raw=ln.strip()))
        continue
    mid = toks[1:uscs_idx]
    uscs = toks[uscs_idx]
    desc = ' '.join(toks[uscs_idx + 1:])
    LL = PL = PI = ''
    if len(mid) == 3:
        LL, PL, PI = mid
    elif len(mid) == 2 and mid[0] == 'Insufficient' and mid[1] == 'Sample':
        LL, PL, PI = 'Insufficient Sample', '', ''
    else:
        LL, PL, PI = (mid + ['', '', ''])[:3]
    lab_rows.append(dict(bh=bh, sample=sample, depth=depth, water=water,
                         LL=LL, PL=PL, PI=PI, USCS=uscs, desc=desc, raw=ln.strip()))

print(f"TOTAL LAB ROWS: {len(lab_rows)}")
print("DISTINCT LAB USCS:", sorted(set(r['USCS'] for r in lab_rows if r['USCS'])))

# ---------------- Parse BORING LOG with borehole tracking, block-based ----------------
boring = []       # list of blocks: {bh, d0, d1, samples, uscs, text, lineno}
cur_bh = None
block = None

def close_block():
    global block
    if block:
        boring.append(block)
        block = None

SECTION_TERMINATORS = [
    'End of Borehole', 'ADVANCED GEOTECHNICAL', 'GRAIN-SIZE DISTRIBUTION',
    'INDEX PROPERTY TESTS', 'PROJECT NAME:', 'UNCONFINED COMPRESSION TEST',
]

def is_terminator(ln):
    return any(t in ln for t in SECTION_TERMINATORS)

for i, ln in enumerate(lines):
    h = bh_header_re.search(ln)
    if h:
        cur_bh = h.group(1)
        close_block()
        continue
    if is_terminator(ln):
        close_block()
        continue
    m = depth_re.search(ln)
    if m:
        close_block()
        block = dict(bh=cur_bh, d0=m.group(1), d1=m.group(2),
                     samples=[], uscs=[], text=ln, lineno=i + 1)
        continue
    if block:
        block['text'] += ' ' + ln
close_block()

for b in boring:
    b['samples'] = samp_re.findall(b['text'])
    b['uscs'] = uscs_tokens(b['text'])

print(f"TOTAL BORING BLOCKS: {len(boring)}")

# Index boring blocks by (bh, sample)
boring_idx = {}
for b in boring:
    for s in b['samples']:
        boring_idx.setdefault((b['bh'], s), []).append(b)

# ---------------- Cross checks ----------------
pi_mismatch = []
water_outlier = []
uscs_mismatch = []
depth_mismatch = []
missing_in_boring = []
lab_dup_samples = []
seen_lab = {}

def num(x):
    try:
        return float(x)
    except Exception:
        return None

for r in lab_rows:
    bh, sample = r['bh'], r['sample']
    LLn, PLn, PIn = num(r['LL']), num(r['PL']), num(r['PI'])
    if LLn is not None and PLn is not None and PIn is not None:
        calc = LLn - PLn
        if abs(calc - PIn) > 0.09:
            pi_mismatch.append(dict(bh=bh, sample=sample, depth=r['depth'],
                                    LL=r['LL'], PL=r['PL'], PI=r['PI'], calc=round(calc, 2)))
    w = num(r['water'])
    if w is not None and (w < 0 or w > 200):
        water_outlier.append(dict(bh=bh, sample=sample, depth=r['depth'], water=r['water']))

    key = (bh, sample)
    if key in seen_lab:
        lab_dup_samples.append(dict(bh=bh, sample=sample, d1=seen_lab[key]['depth'], d2=r['depth']))
    seen_lab[key] = r

    bents = boring_idx.get(key)
    if not bents:
        missing_in_boring.append(dict(bh=bh, sample=sample, depth=r['depth']))
        continue
    d0_lab = num(r['depth'].split('-')[0]); d1_lab = num(r['depth'].split('-')[1])
    best = None
    for b in bents:
        bd0, bd1 = num(b['d0']), num(b['d1'])
        if bd0 is not None and bd1 is not None and abs(bd0 - d0_lab) < 0.11 and abs(bd1 - d1_lab) < 0.11:
            best = b
            break
    if best is None:
        best = bents[0]
        depth_mismatch.append(dict(bh=bh, sample=sample, lab=r['depth'],
                                   boring=f"{best['d0']}-{best['d1']}",
                                   boring_raw=best['text'].strip()))
    lab_uscs = set(r['USCS'].split('-')) if r['USCS'] else set()
    bor_uscs = set(best['uscs'])
    if lab_uscs and bor_uscs and lab_uscs != bor_uscs:
        uscs_mismatch.append(dict(bh=bh, sample=sample, depth=r['depth'],
                                  lab=r['USCS'], boring='-'.join(sorted(bor_uscs)),
                                  boring_raw=best['text'].strip()[:120],
                                  lab_desc=r['desc']))

# boring samples without lab
all_lab_keys = set((r['bh'], r['sample']) for r in lab_rows)
boring_no_lab = []
for (bh, s), bents in sorted(boring_idx.items()):
    if (bh, s) not in all_lab_keys:
        boring_no_lab.append(dict(bh=bh, sample=s, count=len(bents), first=bents[0]['text'].strip()[:100]))

out = dict(pi_mismatch=pi_mismatch, water_outlier=water_outlier,
           uscs_mismatch=uscs_mismatch, depth_mismatch=depth_mismatch,
           missing_in_boring=missing_in_boring, boring_no_lab=boring_no_lab,
           lab_dup_samples=lab_dup_samples)
json.dump(out, open('qaqc_output.json', 'w', encoding='utf-8'), indent=2, ensure_ascii=False)

def dump(title, lst, fn):
    print(f"\n=== {title} ({len(lst)}) ===")
    for d in lst:
        print(fn(d))

dump("PI (LL-PL) MISMATCHES", pi_mismatch,
     lambda d: f"{d['bh']} {d['sample']} {d['depth']} LL={d['LL']} PL={d['PL']} PI={d['PI']} (calc {d['calc']})")
dump("USCS MISMATCHES (lab vs boring)", uscs_mismatch,
     lambda d: f"{d['bh']} {d['sample']} {d['depth']} lab={d['lab']} boring={d['boring']}")
dump("DEPTH MISMATCHES", depth_mismatch,
     lambda d: f"{d['bh']} {d['sample']} lab={d['lab']} boring={d['boring']}")
dump("MISSING IN BORING", missing_in_boring,
     lambda d: f"{d['bh']} {d['sample']} {d['depth']}")
dump("BORING SAMPLES WITHOUT LAB", boring_no_lab,
     lambda d: f"{d['bh']} {d['sample']} ({d['count']}) | {d['first']}")
dump("DUPLICATE LAB SAMPLE KEYS", lab_dup_samples,
     lambda d: f"{d['bh']} {d['sample']} {d['d1']} vs {d['d2']}")
dump("WATER OUTLIERS", water_outlier,
     lambda d: f"{d['bh']} {d['sample']} {d['depth']} water={d['water']}")
