"""상품 랭킹 TOP10 카드 생성 (appliance-ranking). edit_week.py 에서 사용."""
import pandas as pd, re

def top(csv, cut, n=10, year=None):
    year = year or int(str(cut)[:4])
    d = pd.read_csv(csv, dtype=str); d = d[d['팀명'] == '가전팀'].copy()
    d['dt'] = pd.to_datetime(d['일자'], format='%Y/%m/%d', errors='coerce')
    d = d[(d.dt >= f'{year}-01-01') & (d.dt <= cut)]
    num = lambda c: pd.to_numeric(d[c].str.replace(',', ''), errors='coerce').fillna(0)
    d['s'] = num('예상 취급액'); d['m'] = num('한계이익'); d['w'] = num('가중(분)'); d['mo'] = d.dt.dt.month
    out = []
    for k, x in d.groupby('편성코드명'):
        out.append(dict(key=k, n=len(x), s=x.s.sum()/1e8, m=x.m.sum()/1e8, w=x.w.sum(),
                        cat=x['MD\n 분류'].mode()[0], months=sorted(set(x.mo))))
    out.sort(key=lambda r: -r['s']); return out[:n]

def mlabel(ms):
    runs = []
    for m in ms:
        if runs and m == runs[-1][1] + 1: runs[-1][1] = m
        else: runs.append([m, m])
    return '·'.join(f"{a}~{b}" if b > a else f"{a}" for a, b in runs) + '월'

def name(k):
    m = re.match(r'\[(.+?)\](.*)', k); return f"{m.group(1)} {m.group(2).strip()}" if m else k

def cards(rows):
    mx = rows[0]['s']; H = []
    for i, r in enumerate(rows, 1):
        H.append(f'''      <div class="rank-card">
        <div class="rank-badge r{i}">{i}</div>
        <div class="rank-info">
          <div class="rank-cat-badge cat-{r['cat']}">{r['cat']}</div>
          <div class="rank-name">{name(r['key'])}</div>
          <div class="rank-meta">{r['n']}회 · {mlabel(r['months'])} 편성 · 가중분 {r['w']:,.0f}분</div>
        </div>
        <div class="rank-bars">
          <div class="rank-bar-row">
            <span class="rank-bar-label">취급고</span>
            <div class="rank-bar-track"><div class="rank-bar-fill" style="width:{round(r['s']/mx*100)}%;background:#2563EB;"><span class="rank-bar-val">{r['s']:.2f}억</span></div></div>
          </div>
          <div class="rank-bar-row">
            <span class="rank-bar-label">한계이익</span>
            <div class="rank-bar-track"><div class="rank-bar-fill" style="width:{round(r['m']/r['s']*100)}%;background:#0E9E6A;"><span class="rank-bar-val">{r['m']:.2f}억</span></div></div>
          </div>
        </div>
        <div class="rank-metrics">
          <div class="rank-metric"><div class="rm-label">분당취급고</div><div class="rm-val" style="color:#0A8558;">{r['s']*1e4/r['w']:.1f}만</div></div>
          <div class="rank-metric"><div class="rm-label">분당이익</div><div class="rm-val" style="color:#0A8558;">{r['m']*1e4/r['w']:.1f}만</div></div>
          <div class="rank-metric"><div class="rm-label">이익률</div><div class="rm-val" style="color:#8A97B0;">{r['m']/r['s']*100:.1f}%</div></div>
        </div>
      </div>
''')
    return '\n'.join(H)
