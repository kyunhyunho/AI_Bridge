import json, sys, math, re
from collections import Counter
sys.stdout.reconfigure(encoding='utf-8')
S = r'C:\Users\7310k\AppData\Local\Temp\claude\b3c8de77bcefb6ef\514891f0-5375-489b-832d-435a9a65ebc1\scratchpad'
D = json.load(open(S + r'\sp3i_data.json', encoding='utf-8'))
short = lambda p: p.split('.')[-1] if p else None
WG = ('WorldGridMaterial', 'DefaultMaterial', None)
POS, DIM_R, DIM_A = float(sys.argv[1]) if len(sys.argv) > 1 else 2.0, 0.05, 1.0

def rows(bp):
    v = D[bp]; L = v['loc']; out = []
    for r in v['rows']:
        if r.get('mesh'):
            r = dict(r); r['rc'] = [r['wc'][i] - L[i] for i in range(3)]; r['bp'] = bp; out.append(r)
    return out
std = [r for bp in D if 'STD' in bp for r in rows(bp)]
tg = rows('BP_SP3i_WKNDR_EXT')
dist = lambda a, b: math.sqrt(sum((a[i] - b[i]) ** 2 for i in range(3)))
def dimok(a, b): return all(abs(x - y) <= max(DIM_R * max(x, y), DIM_A) for x, y in zip(a, b))
def score(s, t): return dist(s['rc'], t['rc']) + sum(abs(x - y) for x, y in zip(s['we'], t['we']))
mats = lambda r: [short(m) for m in r['eff']]
def ext_ok(ms): return all(m not in WG and (m.startswith('MT_EXT_') or m.startswith('MT_Carpaint') or not re.match(r'MT_(INT|Seat|Door|Wheel|Button)', m)) for m in ms)

out = []
for t in tg:
    c = [s for s in std if len(s['slots']) == len(t['slots']) and dist(s['rc'], t['rc']) <= POS and dimok(s['we'], t['we'])]
    c.sort(key=lambda s: score(s, t))
    cur = mats(t); state = 'empty' if all(m in WG for m in cur) else 'set'
    if not c:
        conf, new, src, why = 'X', None, None, '크기·위치가 같은 STD 부품 없음'
    else:
        ms = Counter(tuple(mats(s)) for s in c)
        best = c[0]; new = mats(best); src = best['bp'].replace('BP_SP3i_', '') + '/' + best['comp']
        if len(ms) == 1 and ext_ok(new):
            conf, why = 'OK', f'후보 {len(c)}개 재질 일치 · 위치차 {dist(best["rc"], t["rc"]):.1f}cm'
        elif len(ms) == 1:
            conf, why = 'REVIEW', '원본 재질이 EXT 그룹 아님/미지정: ' + ','.join(map(str, new))
        else:
            conf, why = 'REVIEW', '후보 재질이 갈림: ' + ' / '.join(f'{k[0]}({v})' for k, v in ms.items())
    out.append(dict(comp=t['comp'], cur=cur, new=new, src=src, conf=conf, why=why, state=state,
                    new_paths=(c[0]['eff'] if c else None)))
# validation on already-set parts
val = [o for o in out if o['state'] == 'set']
agree = [o for o in val if o['conf'] == 'OK' and o['new'] == o['cur']]
disagree = [o for o in val if o['conf'] == 'OK' and o['new'] != o['cur']]
print('POS', POS, Counter((o['conf'], o['state']) for o in out))
print('validation: set', len(val), 'OK-agree', len(agree), 'OK-disagree', len(disagree))
for o in disagree: print('  DISAGREE', o['comp'], o['cur'], '->', o['new'], o['src'])
json.dump(out, open(S + r'\sp3i_match2.json', 'w', encoding='utf-8'), ensure_ascii=False)
