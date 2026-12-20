# 가전팀 대시보드 — 데이터 생성 스크립트

매주 월요일 대시보드 업데이트 시 사용. 이 폴더가 생기기 전까지는 매번 대화 기록을 검색해서
로직을 기억으로 재현했음 (2026-07-20 이전). 이제부터는 스크립트를 그대로 실행하면 된다.

## 매주 실행 절차

1. **원본 데이터 3개 다운로드** (Google Drive)
   - PGM 실적: fileId `1figvjnk_pR6sq3cc2vC-rs_29K92GnPTIddEdzQCUyY` → `pgm.csv`로 저장
   - 경쟁사 편성: fileId `1qMHEjeHpFbhxDrdQqmBirOEKI9l8S0EJUUe4Rz_lZJ8` (시트 KT알파/SSG) → `competitor.xlsx`로 저장
   - 가중분 목표: fileId `1dTDL0L-ZilM7mBYq8QZ85iyE3gvtBygrsEByLs8dVOU` → 변경 있을 때만 확인
   - (파싱 방법은 이 저장소가 아니라 Claude 메모리에 기록돼 있음 — Google Drive 다운로드 결과가
     `json.loads(raw[0]['text'])['content']` base64 이중 인코딩이라는 점)

2. **현재 배포본 dashboard-data.json도 받아둔다** (kpiTarget/weightTargets 고정값 유지용)
   ```
   GET https://api.github.com/repos/huiju9388/-/contents/data/dashboard-data.json?ref=main
   → current_dashboard-data.json 으로 저장
   ```

3. **스크립트 실행**
   ```
   python3 build_all.py --today 2026-07-19   # 이번 주 일요일 날짜
   ```
   `pgm.csv`, `competitor.xlsx`, `current_dashboard-data.json`이 스크립트와 같은 폴더에 있어야 함.
   `output/` 폴더에 5개 JSON 생성됨.

4. **검증 (필수)** — 배포 전에 항상:
   - `output/dashboard-data.json`의 `monthData` 1~(지난달)월이 현재 배포본과 완전히 일치하는지 확인
   - 불일치하면 절대 배포하지 말고 원인 파악 먼저

5. **GitHub 배포** — `deploy.py` 참고 (Contents API로 SHA 재조회 후 PUT)

6. **스크립트가 자동으로 안 하는 것** (매번 손으로 확인/작업)
   - HTML 5개 페이지의 날짜 태그 `(~M/D)` 갱신 (sed로 일괄 치환 가능)
   - `appliance-ranking-77ac0c66.html`의 TOP10 카드 재생성 (search-data.json 상위 10개 기준,
     `#top10-list` ~ `<!-- /top10-list -->` 사이 블록 교체)
   - **`appliance-md-77ac0c66.html`의 상단 요약 카드 5개(권오석/마영호/김응도/임동진/백혜정)** —
     JSON이 아니라 HTML에 직접 박힌 하드코딩 값(취급고/방송횟수/가중분/분당취급고/한계이익/분당한계이익).
     `<div class="kpi-card">` 블록 5개를 매주 `mdData`의 `total` 값으로 교체 필요. 안 하면 몇 주째
     예전 숫자가 그대로 남는다 (2026-07-20에 실제로 이 문제를 겪음 — 최대 23.7억 차이). 분당취급고
     1위 트로피(🏆) 위치도 매번 재확인. 정수란 인수인계 이력 문구(과거 고정 기록)는 갱신 대상 아님.
   - **`appliance-md-77ac0c66.html`의 "분당취급고 비교" 바 차트(요약카드 아래, MD별 월별 추이 차트
     다음 섹션)** — 이것도 하드코딩. `.cat-row` 5개 각각의 `.cat-bar-fill` width%(최댓값 대비 비율)와
     `.cat-bar-label` 텍스트(예: "281.4만원/분 🏆")를 `mdData`의 `total.perMin` 기준으로 갱신 필요.
     🏆(1위)·🥈(2위) 이모지 위치도 순위 바뀌면 함께 이동. 2026-08-03에 요약카드만 갱신하고 이 섹션은
     놓칠 뻔했다 — 매주 요약카드 갱신할 때 반드시 같이 확인할 것.
   - **`appliance-dashboard-77ac0c66.html`의 `#weeklyCompareInsights`(주간 실적 비교 리뷰
     인사이트 텍스트)** — 최신 완료 주차 vs 직전 주차의 `weeklyData`(total/cats)를 비교해서
     증감율을 직접 계산 후 "개선된 점"/"부족한 점" 각 3~4개 불릿으로 수동 작성. 인사이트 제목의
     "(N월N주차)" 라벨도 매주 최신 주차로 갱신.
   - 오버뷰 페이지 `#weeklyCompareInsights` — 주간 비교 인사이트 텍스트는 항상 지미가 데이터 보고
     수동 작성 (사용자 명시적 선호, 규칙기반 자동생성 금지)
   - `weightTargets`는 26년 경영계획 시트(fileId 1R5IssmGlKpcH9KeUmpoYEcYf4qlcnZ1o60WykwQTnuY, text/csv)를
     `plan.csv`로 받아 스크립트 폴더에 두면 build_all.py가 '● 가중분 전체 합계' 섹션에서 직접 생성
     (전사 분수는 달력 기준 일수x1,440분으로 자동 계산). plan.csv가 없으면 이전 배포본 값을 이월.
     (예전 별도 '가중분 목표 시트'는 삭제되어 더 이상 사용 안 함)
   - **`realizedMonthData`/`planMonthData`/`currentMonthProgress`는 build_all.py가 생성하지 않는 수동 필드.**
     배포 전 baseline(`current_dashboard-data.json`)에서 복사해 병합하지 않으면 KPI 진척도 카드가 깨짐.
   - **매주 업데이트 후 다른 페이지에도 하드코딩된 부분이 남아있는지 한 번씩 훑어볼 것.** 지금까지
     오버뷰(인사이트 텍스트는 원래 의도된 수동 영역), 상품랭킹(TOP10), MD실적(요약카드) 세 군데에서
     하드코딩을 발견했다 — 다른 페이지에도 비슷한 게 더 있을 수 있으니 `grep -n "억\|만"` 정도로
     JSON fetch 콜백 밖에 있는 숫자가 있는지 가끔 점검.

## 핵심 협력사 트래커 (2026-07-28 신설)

`appliance-corevendor-77ac0c66.html` / `data/corevendor-data.json` — 마이하우스·코지마·히트락(벤더사 에코센스)
3개 핵심 협력사의 자사 편성 vs 지정 경쟁사 편성을 월별로 비교. 마이하우스·코지마는 KT알파, 히트락은 SSG와 비교
(벤더마다 실제 경쟁 채널이 다름).

- `build_all.py`의 `VENDOR_DEFS`에 벤더별 별칭(aliases) 리스트로 관리. 새 별칭 발견 시 코드 아래쪽이 아니라
  이 리스트에 한 줄만 추가하면 됨 (예: 벤더사명과 판매 브랜드명이 다른 케이스 — 에코센스=히트락처럼).
- `build_corevendor()`가 브랜드/정제상품명/상품명 3개 컬럼을 alias로 OR 검색 — 편성코드명(브랜드 태그) 한
  컬럼만 보면 벤더명↔브랜드명 불일치를 놓치니 주의.
- **마이하우스는 "AM"(저압냄비) 서브브랜드도 포함** — 2026-08-03에 이 별칭이 빠져서 경쟁사 편성을
  "0건·소강"으로 잘못 판단한 적 있음(형님이 직접 발견). `contains_any`는 단어경계 매칭
  (`(?<![A-Za-z0-9가-힣])별칭(?![A-Za-z0-9가-힣])`)으로 수정돼 있어 "AM" 같은 짧은 영문 별칭을 추가해도
  "팬암/아만/CAM" 같은 오탐은 나지 않음. **짧은 영문 별칭을 새로 추가할 때도 이 매칭 방식 덕분에 안전
  하지만, 그래도 추가 후엔 반드시 실제 매칭된 행을 한 번 찍어서 확인할 것.**
- **수동 갱신 필요**: `risk`(침투율로 자동 산출됨)와 달리 `trendLabel`, `flags`는 스크립트가 빈 값으로만
  채움 — 매주 지미가 수치 보고 직접 채워넣어야 함 (오버뷰 `weeklyCompareInsights`와 같은 패턴). `penetration`도
  최신월이 데이터 며칠치뿐이면(예: 8월 2일치) 왜곡되니 그럴 땐 직전 완결월 기준으로 수동 재계산해서 덮어쓸 것.
- 사이드바 nav에 "🛡️ 핵심 협력사" 링크가 8개 페이지 전체에 추가되어 있음 — 신규 페이지 만들 때는 항상
  전체 페이지 nav에 링크 추가하는 것 잊지 말 것.

## 핵심 규칙 (절대 위반 금지)
- 취급고는 **항상 컬럼17 (예상 취급액, VAT포함)**. 컬럼18(V-)은 사용 금지.
- 신상품 비중 공식 지표(팀 목표 관리용)는 **단순 태그 기준**. "생애귀속"(같은 상품명이 한번이라도
  신상품 태그를 받으면 전체 생애 실적을 그 상품에 귀속)은 `newproduct-data.json`의 MD 기여도
  분석에만 사용 — 이 두 방식을 섞어서 team-level 신상품 비중으로 쓰면 안 됨.
- 대형가전은 KT알파/SSG 카테고리 매핑이 없어서 경쟁사 관련 파일(competitor-data.json,
  product-heatmap-data.json)에서는 제외. dashboard-data.json/search-data.json에는 포함.
- 8월부터 MD 카테고리 고정 담당제 폐지됨. `MDMAP`/`CATLABEL`의 "cat" 설명 문구는 더 이상
  실제 담당을 의미하지 않을 수 있으니 매번 형님께 최신 업무 분장 확인 후 필요시 스크립트 상단 갱신.

## 파일 구성
- `build_all.py` — 5개 JSON 전체 생성 (핵심 로직)
- `deploy.py` — GitHub Contents API 업로드 헬퍼

## 연도 전환 (2026 → 2027, 이후 매년 동일)

화면 왼쪽 위 **연도 버튼**(`assets/year.js` + `years.json`)으로 연도를 오갑니다.
- 사이트 루트 = 진행 중인 연도, `archive/<연도>/` = 마감된 연도의 확정본(읽기 전용, 상단에 보관본 안내 띠)
- 진행 연도 화면에는 전년 보관본이 있으면 자동으로 **전년 비교**가 붙습니다
  (개요 월별 차트의 전년 취급고 선, 월별 실적 페이지의 '전년 동월 비교' 표)

전환 순서(새해 첫 주):
1. 마감 연도 마지막 주 반영: `python3 build_all.py --today <연도>-12-31 --year <연도>` → 평소처럼 배포
2. `python3 scripts/rollover_year.py --close 2026 --open 2027` (먼저 `--dry-run` 으로 확인)
   - 루트 페이지·data → `archive/2026/` 보관, `years.json` 갱신, 루트 연도 표기 변경
   - 전년 월별 편성비중(`lyShare`)·전년 말 효율(`lyEff`)을 `data/dashboard-data.json` 에 기록
3. 새 연도 목표 입력: `kpiTarget`, `planMonthData`, `weightTargets`(새 경영계획 시트 → plan.csv)
4. 첫 주 빌드: `python3 build_all.py --today 2027-01-03 --year 2027`
5. 마감 연도 12월 실현실적이 나중에 나오면 `archive/2026/data/dashboard-data.json` 의 `realizedMonthData` 에만 추가

연도 관련 메모
- `build_all.py --year` 생략 시 `--today` 의 연도로 집계. 주간 비교는 해당 연도 + 1/1이 걸친 첫 주만 사용하고,
  같은 주차 라벨(예: '12월5주차')이 겹치면 오래된 주에 'YY년 ' 접두를 붙여 구분
- 경쟁사 시트의 SSG 전년 12월말 오기재 행(YYYYMM=전년12, 날짜=올해 12월)은 자동 제외
- 편성 운영맵 공휴일 목록(`HOLIDAYS`, appliance-heatmap)은 매년 초 다음 해 공휴일 추가

## 주간 수기 영역 갱신 (edit_week.py)
빌드 후 `data/` 를 덮어쓴 다음 실행: 기간 표기·월별 진행일·MD 카드/막대/차트·TOP10 카드를 한 번에 갱신
```
python3 scripts/edit_week.py <pgm.csv> <직전 M/D> <이번 M/D> <월> <경과일> <월일수> <컷 YYYY-MM-DD> [직전 월(월이 바뀐 주)]
python3 scripts/edit_week.py pgm.csv 12/6 12/13 12 13 31 2026-12-13
```
주간 인사이트 문구는 수치 확인 후 직접 작성.

## 사내 시스템 원본 → PGM 실적 시트 변환 (raw_to_pgm.py)
'방송결과조회(PGM별)' 원본(CSV/엑셀)을 시트 형식 76칸으로 바꿈. 편집 규칙은 파일 맨 위 설명 참고.
```
python3 scripts/raw_to_pgm.py 원본.csv 변환.csv --check pgm.csv   # 시트에 이미 있는 기간이면 대조까지
```
