"""
연도 전환 스크립트 — 마감 연도를 보관하고 새 연도를 연다.
=================================================================
언제: 새해 첫 주 업데이트 때, 마감 연도의 12월 마지막 주(12/31까지) PGM 실적을 반영해 배포한 '직후' 1회 실행.
      (12월 실현실적이 나중에 들어오면 archive/<연도>/data/dashboard-data.json 에 직접 반영)

하는 일:
  1) 사이트 루트의 페이지(appliance-*.html)와 data/ 를 archive/<마감연도>/ 로 복사 (보관본, 이후 수정하지 않음)
     - 보관본 페이지는 ../../assets/year.js 를 쓰도록 경로만 바꿈 → 연도 버튼·보관본 안내 띠가 자동으로 붙음
  2) years.json 갱신: current = 새 연도, archived 에 마감 연도 추가
  3) 루트 페이지의 연도 표기(“SK스토아 · 2026년”, “2026 KPI 진척도 — 26년 경영계획” 등)를 새 연도로 바꿈
  4) 루트 data/dashboard-data.json 을 새 연도용으로 초기화
     - lyShare(전년 월별 편성비중): 마감 연도 실현실적 가중분(없으면 PGM 가중분) ÷ 전사 가용분(일수×1,440)
     - realizedMonthData / planMonthData 비우고, currentMonthProgress 는 1월로
     - kpiTarget·weightTargets 는 그대로 두므로 반드시 새 연도 경영계획 값으로 교체할 것(아래 체크리스트 출력)

사용법:
  python3 scripts/rollover_year.py --close 2026 --open 2027            # 실제 실행
  python3 scripts/rollover_year.py --close 2026 --open 2027 --dry-run  # 무엇을 할지 출력만
"""
import argparse, json, os, re, shutil, glob, calendar

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def num(v):
    try:
        return float(re.sub(r'[^0-9.\-]', '', str(v)) or 0)
    except ValueError:
        return 0.0


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--close', type=int, required=True)
    ap.add_argument('--open', type=int, required=True)
    ap.add_argument('--dry-run', action='store_true')
    a = ap.parse_args()
    C, O = a.close, a.open
    yc, yo = str(C)[2:], str(O)[2:]
    yp = os.path.join(ROOT, 'years.json')
    years = json.load(open(yp, encoding='utf-8'))
    assert years.get('current') == C, f"years.json current={years.get('current')} 인데 --close {C} — 이미 전환했거나 연도가 다릅니다"
    arc = os.path.join(ROOT, 'archive', str(C))
    assert not os.path.exists(arc), f"{arc} 가 이미 있습니다"
    pages = sorted(glob.glob(os.path.join(ROOT, 'appliance-*.html')))
    log = []

    # 1) 보관본
    log.append(f"[보관] {len(pages)}개 페이지 + data/ → archive/{C}/")
    if not a.dry_run:
        os.makedirs(os.path.join(arc, 'data'))
        for p in pages:
            s = open(p, encoding='utf-8').read()
            s = re.sub(r'<script src="assets/year\.js" data-year="\d{4}"></script>',
                       f'<script src="../../assets/year.js" data-year="{C}"></script>', s)
            open(os.path.join(arc, os.path.basename(p)), 'w', encoding='utf-8').write(s)
        for f in glob.glob(os.path.join(ROOT, 'data', '*')):
            shutil.copy2(f, os.path.join(arc, 'data'))

    # 2) years.json
    years['current'] = O
    years['archived'] = sorted(set(years.get('archived', []) + [C]))
    years['upcoming'] = None
    years.pop('upcomingNote', None)
    log.append(f"[years.json] current={O}, archived={years['archived']}")
    if not a.dry_run:
        json.dump(years, open(yp, 'w', encoding='utf-8'), ensure_ascii=False, indent=2)

    # 3) 루트 페이지 연도 표기
    reps = [
        (f'data-year="{C}"', f'data-year="{O}"'),
        (f'SK스토아 · {C}년', f'SK스토아 · {O}년'),
        (f'{C} KPI 진척도 — {yc}년 경영계획', f'{O} KPI 진척도 — {yo}년 경영계획'),
        (f'{C}년 1~', f'{O}년 1~'),
    ]
    for p in pages:
        s0 = s = open(p, encoding='utf-8').read()
        for x, y in reps:
            s = s.replace(x, y)
        if s != s0:
            log.append(f"[표기] {os.path.basename(p)}")
            if not a.dry_run:
                open(p, 'w', encoding='utf-8').write(s)

    # 4) 루트 dashboard-data 초기화 + 전년 편성비중
    dp = os.path.join(ROOT, 'data', 'dashboard-data.json')
    d = json.load(open(dp, encoding='utf-8'))
    R, M = d.get('realizedMonthData') or {}, d.get('monthData') or {}
    ly = {}
    for m in range(1, 13):
        src = R.get(str(m)) or M.get(str(m))
        w = num(src['total'].get('weight')) if src and src.get('total', {}).get('weight') else 0
        if w:
            ly[m] = round(w / (calendar.monthrange(C, m)[1] * 1440) * 100, 1)
    log.append(f"[전년 편성비중] {ly}")
    d['lyShare'] = ly
    # 전년 말 효율(최근 실현 2개월 한계이익 ÷ 가중분, 만/분) — 새해 실현실적이 나오기 전 시뮬레이션 효율로 사용
    rm = sorted(int(k) for k in R)[-2:]
    ew = sum(num(R[str(m)]['total'].get('weight') or (M.get(str(m)) or {}).get('total', {}).get('weight')) for m in rm)
    es = sum(num(R[str(m)]['total']['margin']) for m in rm)
    if ew:
        d['lyEff'] = round(es * 1e4 / ew, 2)
        log.append(f"[전년 말 효율] {rm}월 기준 분당 한계이익 {d['lyEff']}만")
    d['realizedMonthData'], d['planMonthData'] = {}, {}
    d['currentMonthProgress'] = {"month": 1, "daysElapsed": 1, "daysInMonth": 31}
    d['year'] = O
    if not a.dry_run:
        json.dump(d, open(dp, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)

    print('\n'.join(log))
    print(f"""
=== {O}년 시작 전 꼭 채울 것 ===
 1. data/dashboard-data.json kpiTarget  : {yo}년 연간 목표(취급고·매출·매출총이익·한계이익)
 2. weightTargets                       : {yo}년 경영계획 시트를 plan.csv 로 받아 build_all.py 실행 시 자동 생성
 3. planMonthData                       : {yo}년 월별 계획(취급고·매출·한계이익·가중분)
 4. 핵심 협력사·MD 명단·신상품 연간 목표 개수 등 연도별 설정 확인
 5. 첫 주 빌드: python3 build_all.py --today {O}-01-03 --year {O}
""")


if __name__ == '__main__':
    main()
