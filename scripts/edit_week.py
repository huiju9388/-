"""주간 수기 영역 갱신 — 기간 표기, 월별 페이지 진행일, MD 카드·막대·차트, TOP10.
usage: python3 scripts/edit_week.py <pgm.csv> <직전 M/D> <이번 M/D> <월> <경과일> <월일수> <컷 YYYY-MM-DD> [직전 월]
 예) python3 scripts/edit_week.py pgm.csv 12/6 12/13 12 13 31 2026-12-13
"""
import json, re, sys, os
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE); import top10
CSV, PV, NV, MO, EL, TOT, CUT = sys.argv[1:8]
OMO = sys.argv[8] if len(sys.argv) > 8 else MO
R = os.path.dirname(HERE) + '/'; P = R + 'appliance-%s-77ac0c66.html'
OLDP, NEWP = f'1~{OMO}월(~{PV})', f'1~{MO}월(~{NV})'
rd = lambda f: open(f, encoding='utf-8').read()
def wr(f, s): open(f, 'w', encoding='utf-8').write(s)
def rep1(s, a, b, f):
    assert s.count(a) == 1, (f, a); return s.replace(a, b)
for f in ['dashboard', 'md', 'monthly', 'search', 'ranking']:
    s = rd(P % f); n = s.count(OLDP); s = s.replace(OLDP, NEWP); wr(P % f, s); print(f, 'period', n)
f = P % 'monthly'; s = rd(f)
s = rep1(s, f'{OMO}월은 {PV}까지 진행중', f'{MO}월은 {NV}까지 진행중', f)
if OMO != MO:
    tb = f'''<button onclick="showMonth('{OMO}')" id="tab-{OMO}" class="tab-btn">{OMO}월</button>'''
    s = rep1(s, tb, tb + f'''\n    <button onclick="showMonth('{MO}')" id="tab-{MO}" class="tab-btn">{MO}월</button>''', f)
s, c = re.subn(r'var CUR_MONTH_DAYS = \{elapsed:\d+, total:\d+\};', f'var CUR_MONTH_DAYS = {{elapsed:{EL}, total:{TOT}}};', s); assert c == 1
wr(f, s)
md = json.load(open(R + 'data/dashboard-data.json'))['mdData']
f = P % 'md'; s = rd(f)
names = {'ko': '권오석', 'ma': '마영호', 'kim': '김응도', 'lim': '임동진', 'baek': '백혜정', 'jang': '장환희'}
for k, nm in names.items():
    t = md[k]['total']
    pat = re.compile(r'(<div class="kpi-name" style="color:#[0-9a-fA-F]+;margin-bottom:0;">' + nm + r'</div>.*?letter-spacing:-1px;">)[^<]*(</div>\s*<div style="font-size:11px;color:#8A97B0;margin:4px 0 10px;">)[^<]*(</div>.*?<span class="need-val" style="color:#[0-9a-fA-F]+;">)([0-9.]+만)( [^<]*</span>.*?<span class="need-val" style="color:#0E9E6A;">)[^<]*(</span>)', re.S)
    s, c = pat.subn(lambda m: m.group(1) + t['sales'] + m.group(2) + f"{t['cnt']}건 · {t['weight']}" + m.group(3) + t['perMin'] + m.group(5) + f"{t['margin']} · {t['perMargin']}/분" + m.group(6), s)
    assert c == 1, (nm, c)
pm = {names[k]: float(md[k]['total']['perMin'].replace('만', '')) for k in names}
order = sorted(pm, key=lambda n: -pm[n]); mx = pm[order[0]]
seg_i = s.index('분당취급고 비교 (VAT포함)'); seg_j = s.index('<!-- 참고: 퇴사/이동 인원 -->'); seg = s[seg_i:seg_j]
cur_order = re.findall(r'cat-name" style="width:50px;">([^<]+)<', seg)
assert cur_order == order, ('막대 순서 변경 필요', cur_order, order)
for i_, n in enumerate(order):
    medal = {0: ' 🏆', 1: ' 🥈'}.get(i_, ' ')
    seg, c = re.subn(r'(cat-name" style="width:50px;">' + n + r'</div>\s*<div class="cat-bars">.*?cat-bar-fill" style="width:)\d+(%;background:#[0-9A-F]+;"><span class="cat-bar-label" style="color:#fff;">)[0-9.]+만원/분[^<]*',
                     lambda m: m.group(1) + str(round(pm[n] / mx * 100)) + m.group(2) + f'{pm[n]:.1f}만원/분{medal}', seg, flags=re.S)
    assert c == 1, n
s = s[:seg_i] + seg + s[seg_j:]
j = md['jang']['total']
s, c = re.subn(r'\(~' + re.escape(PV) + r' 누적 \d+건 · [0-9.]+억\)', f"(~{NV} 누적 {j['cnt']}건 · {j['sales']})", s); assert c == 1
s = re.sub(r'장환희는 표본\(\d+건\) 확대 중', f"장환희는 표본({j['cnt']}건) 확대 중", s)
s = rep1(s, f"'{OMO}월(~{PV})'],", (f"'{OMO}월','{MO}월(~{NV})']," if OMO != MO else f"'{MO}월(~{NV})'],"), f)
for k, nm in names.items():
    arr = ','.join(f'{v:.1f}' for v in md[k]['monthly']['sales'])
    s, c = re.subn(r"(\{ label:'" + nm + r"', data:\[)[^\]]*(\])", lambda m: m.group(1) + arr + m.group(2), s); assert c == 1
wr(f, s)
f = P % 'ranking'; s = rd(f)
i = s.index('<div id="top10-list">') + len('<div id="top10-list">\n'); j_ = s.index('    <!-- /top10-list -->')
s = s[:i] + top10.cards(top10.top(CSV, CUT)) + '\n' + s[j_:]; wr(f, s)
print('done; jang', j['cnt'], j['sales'])
