"""
사내 시스템 '방송결과조회(PGM별)' 원본(CSV/엑셀) → '26년 가전팀 PGM 실적' 시트 형식(76칸) 변환
=================================================================================
희주 형이 하던 편집 규칙 (2026-12-21, 12/14~12/20 원본과 시트 225행 대조로 확인 — 76칸 모두 일치)
  1) 맨 위 제목·조회조건 줄과 맨 아래 '합계' 줄 제거
  2) 167칸 중 76칸만 시트 순서대로 남김 — '(전체)', '(전체/방송중)', '(전체/미리주문)' 값 사용
     ((연동)·(비연동)·PD·상품코드 등 나머지 91칸은 버림)
  3) 맨 앞 3칸 추가: 연도·월 = 방송일의 연·월, 주차 = 그 주 월요일이 속한 달의 몇 번째 월요일인지
     (예: 11/30(월)~12/6 → '11월5주차', 12/7~12/13 → '12월1주차')
  4) 숫자 천단위 쉼표 제거, % 값은 소수로(43% → 0.43)
  5) 팀 필터 없음 — 전 팀 행을 그대로 둠(대시보드가 '팀명=가전팀'으로 거름)

사용: python3 raw_to_pgm.py <원본.csv|xlsx> <출력.csv> [--check 시트.csv]
"""
import sys, csv, re
import pandas as pd

# 시트 칸 이름 ← 원본 칸 이름 (원본 이름의 줄바꿈·연속 공백은 공백 1칸으로 정리해서 비교)
MAP = [
    ('일자', '방송일'), ('요일', '요일'), ('시간', '방송시간'), ('다원', '다원방송'), ('프로그램명', '프로그램명'),
    ('영상코드', '영상코드'), ('영상명', '영상명'), ('편성코드', '편성코드'), ('편성코드명', '편성코드명'),
    ('MD\n 분류', 'MD분류명'), ('노출분', '노출분'), ('가중(분)', '가중분'),
    ('총 주문량', '(전체)총주문량'), ('목표 취급액', '(전체)목표취급액'), ('예상 취급액', '(전체)예상취급액'),
    ('예상취급액(V-)', '(전체)예상취급액(V-)'), ('가준분당 취급액', '(전체)가중분당 취급액'),
    ('목표매출액(V-)', '(전체)목표매출액(V-)'), ('예상매출액(V-)', '(전체)예상매출액(V-)'), ('가중분당매출액', '(전체)가중분당 매출액'),
    ('목표매출총이익액', '(전체)목표매출총이익액'), ('예상매출총이익액(V-)', '(전체)예상매출총이익액(V-)'),
    ('가중분당매출총이익액', '(전체)가중분당 매출총이익액'), ('예상매출총이익률', '(전체)예상매출총이익율 배송료 제외'),
    ('PG수수료', '(전체)PG수수료'), ('무이자 수수료', '(전체)무이자수수료'), ('청구할인', '(전체)청구할인'),
    ('제휴수수료', '(전체)제휴수수료'), ('배송보관비', '(전체)배송보관비'), ('양품화비', '(전체)양품화비'),
    ('주문상담비', '(전체)주문상담비'), ('적립금', '(전체)적립금'), ('사은품', '(전체)사은품'), ('제휴포인트', '(전체)제휴포인트'),
    ('변동비계', '(전체)변동비계'), ('한계이익목표', '(전체)한계이익목표'), ('한계이익', '(전체)한계이익'),
    ('가중분당 한계이익', '(전체)가중분당 한계이익'), ('한계이익율', '(전체)한계이익율(%)'),
    ('방송 중 총 주문량', '(전체/방송중)총주문량'), ('방송 중 목표 취급액', '(전체/방송중)목표취급액'),
    ('방송 중 예상취급액', '(전체/방송중)예상취급액'), ('방송 중 예상취급액(V-)', '(전체/방송중)예상취급액(V-)'),
    ('방송 중 목표매출액(V-)', '(전체/방송중)목표매출액(V-)'), ('방송 중 예상매출액(V-)', '(전체/방송중)예상매출액(V-)'),
    ('방송 중 예상매출총이익액(V-)', '(전체/방송중)목표매출총이익액'),       # 시트 칸 이름은 '예상'이지만 실제 값은 '목표'
    ('방송 중 예상매출총이익액(V-)', '(전체/방송중)매출총이익액(V-)'),
    ('방송중 PG수수료', '(전체/방송중)PG수수료'), ('방송중 무이자 수수료', '(전체/방송중)무이자수수료'),
    ('방송중 청구할인', '(전체/방송중)청구할인'), ('방송중 제휴 수수료', '(전체/방송중)제휴수수료'),
    ('방송중 배송 보관비', '(전체/방송중)배송보관비'), ('방송중 양품화비', '(전체/방송중)양품화비'),
    ('방송중 주문상담비', '(전체/방송중)주문상담비'), ('방송중 적립금', '(전체/방송중)적립금'), ('방송중 사은품', '(전체/방송중)사은품'),
    ('방송중 제휴포인트', '(전체/방송중)제휴포인트'), ('방송중 변동비', '(전체/방송중)변동비계'),
    ('방송중 한계이익 목표', '(전체/방송중)한계이익목표'), ('방송중 한계이익', '(전체/방송중)한계이익'),
    ('방송중 한계이익률', '(전체/방송중)한계이익율(%)'),
    ('미리주문 총 주문량', '(전체/미리주문)총주문량'), ('미리주문 예상취급액', '(전체/미리주문)예상취급액'),
    ('미리주문 예상취급액(V-)', '(전체/미리주문)예상취급액(V-)'), ('미리주문 예상매출액(V-)', '(전체/미리주문)예상매출액(V-)'),
    ('미리주문 예상매출총이익액(V-)', '(전체/미리주문)매출총이익액(V-)'),
    ('거래형태', '거래형태'), ('정액수수료', '정액수수료(원)'), ('모바일광고비', '모바일광고비'), ('MD', 'MD명'),
    ('신상품 구분', '신상품구분'), ('팀명', 'MD팀'), ('방송 수수료', '방송수수료'),
]
SHEET_COLS = ['연도', '월', '주차'] + [a for a, _ in MAP]
TEXT = {'일자', '요일', '시간', '다원', '프로그램명', '영상코드', '영상명', '편성코드', '편성코드명', 'MD\n 분류',
        '거래형태', 'MD', '신상품 구분', '팀명'}

clean = lambda h: re.sub(r'\s+', ' ', str(h)).strip()


def read_raw(path):
    if path.lower().endswith(('.xlsx', '.xls')):
        # 구글 시트/엑셀에 올리면 날짜가 날짜형, 숫자가 숫자형으로 바뀌므로 원본 CSV와 같은 글자로 되돌림
        import datetime as _dt, math as _m
        def _cell(v):
            if v is None or (isinstance(v, float) and _m.isnan(v)): return ''
            if isinstance(v, (pd.Timestamp, _dt.datetime, _dt.date)): return v.strftime('%Y/%m/%d')
            if isinstance(v, float) and v.is_integer(): return str(int(v))
            return str(v)
        g = [[_cell(v) for v in r] for r in pd.read_excel(path, header=None, dtype=object).values.tolist()]
    else:
        for enc in ('utf-8-sig', 'cp949'):
            try:
                g = list(csv.reader(open(path, encoding=enc))); break
            except UnicodeDecodeError:
                continue
    hi = next(i for i, r in enumerate(g) if r and str(r[0]).strip() == 'No')
    hdr = [clean(h) for h in g[hi]]
    rows = [r[:len(hdr)] for r in g[hi + 1:] if r and str(r[0]).strip() not in ('', '합계')]
    return hdr, rows


def num(v):
    v = str(v).strip().replace(',', '')
    if v == '':
        return ''
    if v.endswith('%'):
        f = float(v[:-1]) / 100
        return ('%.6f' % f).rstrip('0').rstrip('.') if f != int(f) else str(int(f))
    try:
        f = float(v)
        return str(int(f)) if f == int(f) else ('%.6f' % f).rstrip('0').rstrip('.')
    except ValueError:
        return v


def convert(path):
    hdr, rows = read_raw(path)
    idx = {}
    for h_i, h in enumerate(hdr):
        idx.setdefault(h, h_i)                       # 같은 이름이 여러 개면 첫 번째
    miss = [r for _, r in MAP if clean(r) not in idx]
    if miss:
        raise SystemExit(f'원본에 없는 칸: {miss}  — 사내 시스템 출력 양식이 바뀌었는지 확인 필요')
    out = []
    for r in rows:
        rec = {}
        for i, (s, raw) in enumerate(MAP):
            v = r[idx[clean(raw)]]
            rec[i] = str(v).strip() if s in TEXT else num(v)
        d = pd.Timestamp(rec[0].replace('/', '-'))
        mon = d - pd.Timedelta(days=d.weekday())
        out.append([str(d.year), str(d.month), f'{mon.month}월{(mon.day - 1) // 7 + 1}주차'] + [rec[i] for i in range(len(MAP))])
    return pd.DataFrame(out, columns=SHEET_COLS)


if __name__ == '__main__':
    src, dst = sys.argv[1], sys.argv[2]
    df = convert(src)
    df.to_csv(dst, index=False, encoding='utf-8-sig')
    print(f'변환 {len(df)}행 · 방송일 {df["일자"].min()} ~ {df["일자"].max()} · 가전팀 {(df["팀명"] == "가전팀").sum()}행 → {dst}')
    if '--check' in sys.argv:
        sh = pd.read_csv(sys.argv[sys.argv.index('--check') + 1], dtype=str).fillna('')
        sh = sh[(sh['일자'] >= df['일자'].min()) & (sh['일자'] <= df['일자'].max())].reset_index(drop=True)
        bad = []
        for j, c in enumerate(SHEET_COLS):
            a = [num(x) if c not in TEXT and c not in ('연도', '월', '주차') else str(x).strip() for x in sh.iloc[:, j]]
            b = list(df.iloc[:, j])
            if len(a) != len(b) or a != b:
                bad.append((c, sum(1 for x, y in zip(a, b) if x != y)))
        print(f'[대조] 시트 {len(sh)}행 vs 변환 {len(df)}행 · 다른 칸: {bad if bad else "없음(76칸 모두 일치)"}')
