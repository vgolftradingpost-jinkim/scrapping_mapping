# Shopify Mapping 프로젝트 지침

## 기본 규칙
- 항상 한국어로 답해줘
- 골프 클럽 데이터는 엑셀 형식으로 변환해줘
- 일본어 상품명은 영어로 번역해줘
- 엑셀 파일 생성 시 데이터 셀 배경색은 항상 무색(배경 없음)으로 설정해줘
- **모든 작업은 이 04 scrapping_mapping 폴더 내에서만 수행**

---

## 폴더 구조
```
04 scrapping_mapping/
├── gpr/                    ← GolfPartner 작업
│   ├── excel-results/      ← 수집 원본 + 정제 결과 저장
│   ├── input/              ← 레퍼런스 DB
│   ├── scripts/            ← gpr_refine.py, gpr_mapping.py
│   └── workthrough/        ← project-workthrough.md
├── gdo/                    ← GolfDigest Online 작업
│   ├── excel-results/
│   ├── input/
│   ├── scripts/            ← gdo_refine.py, gdo_mapping.py, gdo_save_raw.py
│   └── workthrough/        ← project-workthrough.md
├── kor/                    ← KOR (구 GFD) 작업
│   ├── excel-results/
│   ├── input/
│   └── scripts/            ← kor_refine.py, kor_mapping.py
└── shared/
    └── input/              ← 공통 레퍼런스 파일
```

---

## GPR (GolfPartner) 작업

**트리거**: "GPR", "GolfPartner 즐겨찾기에서 ... 날짜 데이터"

### 최근 작업 현황 (2026-04-26 기준)
| 파일 | 상태 |
|------|------|
| `GolfPartner_Bookmarks_20260421.xlsx` | ✅ 수집 완료 (46개 상품) |
| `GPR_Shopify_Ready_20260421_new.xlsx` | ✅ 정제 완료 (46개 상품) — `_new` 접미사: 탐색기에서 이름 변경 필요 |

### 작업 흐름
1. Chrome 콘솔 JavaScript로 즐겨찾기 데이터 수집 (날짜 필터링)
2. 상품 상세 페이지 병렬 수집
3. `gpr/excel-results/GolfPartner_Bookmarks_YYYYMMDD.xlsx` 저장
4. Python 정제 스크립트 실행

### 정제 스크립트 실행
```bash
cd gpr/scripts
python gpr_refine.py "../excel-results/GolfPartner_Bookmarks_YYYYMMDD.xlsx" "../excel-results/GPR_Shopify_Ready_YYYYMMDD.xlsx"
```

> ⚠️ **파일 저장 제한**: 마운트 폴더에서 동일 파일명이 이미 존재하면 덮어쓰기 불가. 이 경우 `_new` 등 다른 이름으로 저장 후 탐색기에서 수동 이름 변경.

### 핵심 기술 사항
- GolfPartner.jp는 **Shift-JIS** 인코딩 → `arrayBuffer()` + `TextDecoder('shift-jis')` 필수
- 페이지네이션 URL: `bookmark.aspx?p={n}&ps=20`
- 날짜 CSS 클래스: `.updt_`
- 상품 링크 패턴: `/shop/g/g{ID}/`

### 상세 SOP
→ `gpr/workthrough/project-workthrough.md` 참조

---

## GDO 즐겨찾기 전체 삭제

**트리거**: "GDO 즐겨찾기 모두 제거해줘", "GDO 즐겨찾기 삭제해줘"

### 핵심 방법 (2026-05-12 확정)
- GDO 페이지 내 `trash(stkno, stkseq)` JS 함수를 **직접 호출** → form POST로 삭제
- 마우스 클릭/팝업 불필요. **Claude in Chrome MCP** (javascript_tool)로 실행

### 삭제 루프 (건수가 0이 될 때까지 반복)
```javascript
// 삭제 1건
const btn = document.querySelector('p.tooltip-t > a[id]');
const m = document.body.innerText.match(/全(\d+)件/);
const parts = btn.id.split('_');
trash(parts[0], parts[1]);
JSON.stringify({deleted: btn.id, remaining_before: m ? m[1] : '?'});
```
→ 3초 대기 (페이지 reload 대기) → 반복

### 완료 확인
```javascript
const m = document.body.innerText.match(/全(\d+)件/);
JSON.stringify({remaining: m ? m[1] : '0'});
// "お気に入りが登録されておりません。" 표시되면 완료
```

### 상세 SOP
→ `gdo/workthrough/delete_favorites.md` 참조

---

## GDO (GolfDigest Online) 작업

**트리거**: "GDO", "GDO 즐겨찾기에서 데이터"

### 최근 작업 현황 (2026-08-20 기준)
| 파일 | 상태 |
|------|------|
| `GDO_Raw_20260820.xlsx` | ✅ 수집 완료 (16개 상품, 1페이지) |
| `GDO_Shopify_Ready_20260820.xlsx` | ✅ 정제 완료 (16개, 교차검증 pass=16/fail=0, validate 통과, 회귀테스트 green) |
| `GDO_Raw_20260712.xlsx` / `GDO_Shopify_Ready_20260712.xlsx` | (이전) 104개 |

### 작업 흐름 (v4.1 — 2026-05-09 확정)
1. GDO 총 건수 확인 → 페이지 수 계산 (`ceil(건수/20)`)
2. **Claude in Chrome MCP**로 STEP A(목록 1~N페이지) 수집
3. STEP B: 상세 페이지 5개씩 병렬 수집
4. STEP C: 병합 데이터를 `gdo_raw_data.json`으로 브라우저 다운로드
5. **JSON 파일을 Cowork 채팅창에 드래그앤드롭 업로드** (필수!)
6. `run_today.py` 실행 → `GDO_Raw_YYYYMMDD.xlsx` 생성
7. `gdo_refine.py` 실행 → `GDO_Shopify_Ready_YYYYMMDD.xlsx` 생성

### ⚠️ 핵심 주의사항
- **Chrome 콘솔 붙여넣기 불가** → 반드시 **Claude in Chrome MCP** (javascript_tool) 사용
- **Python requests 사용 불가** → Akamai CDN 봇 차단됨
- **수집 페이지 수**: 고정값 아님 → 총 건수 확인 후 동적 계산 (186건=10페이지)
- **Downloads 폴더 bash 접근 불가** → JSON은 반드시 **Cowork 채팅창에 업로드**
- **bash Python 불안정 시** → Agent 서브태스크로 별도 환경에서 실행
- **🚨 마운트 내 .py 수정은 `Edit`/`Write` 도구 금지 (v4.6, 2026-07-12)** → 파일 끝(tail)이 잘려 SyntaxError 발생. **오직 bash로만 수정** (heredoc 문자열 치환 → `py_compile` 검증 → `cp`). 원본 복구는 git: `git show HEAD:경로 > 대상`
  - ❌ 과거의 `replace(b'\x00',b'')` null 바이트 제거 명령은 **사용 금지** (정상 파일 손상 위험, v4.5 폐기)

### gdo_refine.py 데이터 품질 규칙 (v4.1 기준)
- **(2026-07-12 추가) Putter 길이 `可変`**: 조절식 퍼터 → PRODUCT NAME `Adjustable`, SPEC `Adjustable length`
- **(2026-07-12 추가) Wilson 브랜드**: `ウイルソン`(큰 イ) / `ウィルソン`(작은 ィ) 둘 다 `Wilson` 매핑 (gdo_mapping.JP_BRAND_MAP)
- **SPEC 순서**: shaft → flex → length(Putter만) → N wood/hybrid → degrees → set_contents → Men's/Women's right/left-handed
- **PRODUCT NAME 연도**: 제거 (예: `SIM2 MAX (2021)` → `SIM2 MAX`). SPEC 연도는 유지
- **브랜드 중복 방지**: 모델명 추출 시 영문 브랜드명과 일치하는 세그먼트 제거
- **인접 중복 제거**: `STEALTH 2 Stealth2` → `STEALTH 2` (공백 제거 소문자 비교)
- **판별 불능 Flex**: `判別不能` → `??` 표시 (PRODUCT NAME: `/ ??`, SPEC: `??-flex`)
- **Iron Set pcs**: `'5本'` 및 번역된 `'5pcs'` 패턴 모두 처리
- **nan degrees 방지**: `math.isnan()` 체크로 Iron Set 등 loft 없는 경우 degrees 생략
- **Set Contents 필터**: `parse_set_contents`에서 `'No'`,`'Yes'` 반환 시 빈 문자열 처리

### 정제 스크립트 실행
```bash
cd gdo/scripts
# Raw Excel 생성 (업로드된 JSON 사용)
python run_today.py
# Shopify Ready 정제
python gdo_refine.py "../excel-results/GDO_Raw_YYYYMMDD.xlsx" "../excel-results/GDO_Shopify_Ready_YYYYMMDD.xlsx"
```

### 핵심 기술 사항
- GDO는 **UTF-8** 인코딩 (일반 fetch 가능)
- 페이지네이션 URL: `CFaViewFavorite.jsp?SORT=01&p={n}`
- 날짜 정보: 상세 페이지의 `販売開始日` 사용 (목록에 없음)
- 상품 URL 패턴: `https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO={ID}` (2026-08-20 확인)
- `run_today.py`: uploads/excel-results 폴더의 JSON을 읽어 openpyxl로 직접 Excel 생성

### (2026-08-20 추가) v4.7 — 다운로드/업로드 없는 소량 수집 경로
- **STEP C 대체**: 건수가 적으면(≈20건 이하) JSON 브라우저 다운로드+채팅 업로드 없이 `javascript_tool`로 `window._gdo_raw`를 **4~5건씩 슬라이스해 직접 회수** → 연결 폴더의 `gdo/excel-results/gdo_raw_data.json`으로 저장 후 `run_today.py` 실행
- **Python 실행 위치**: 연결된 로컬 폴더(`device_bash`)에 python3 + openpyxl/pandas 존재 → 스크립트를 **로컬에서 직접 실행**하면 결과 xlsx가 `excel-results/`에 바로 생성됨 (스테이징/커밋 불필요)
- **페이지네이션 주의**: 마지막 페이지 이후 `?p=N+1`도 **같은 목록을 다시 반환**함 → 수집 후 `goodsNo` 기준 **중복 제거 필수**
- **진입 URL**: `/en/gdogolfshop/favorite/CFaViewFavorite.jsp?car=gr-header-favorite-noinfo` (영문 경로도 정상). 단 fetch BASE는 일본어 경로(`/gdogolfshop/favorite/...`) 유지 — 상세 파싱이 `商品管理コード` 등 일본어 라벨 기준이므로

### 상세 SOP
→ `gdo/workthrough/project-workthrough.md` 참조

---

## KOR (한국 INVOICE) 작업

**트리거**: "KOR", "KOR INVOICE", "kor_refine.py"

### 개요
- 입력: 한국 INVOICE 엑셀(`kor/input/YYYYMMDD_*.xls`, 예: `20260625_Golfzary.xls`)의 **`패킹리스트`** 시트
- 출력: `kor/excel-results/KOR_Shopify_Ready_YYYYMMDD.xlsx` (**6컬럼**: `BOX | NO | TYPE | PRODUCT NAME | SPECIFICATION | PRICE`)
- Iron Set 위주 + Wedge 혼재 가능. PRICE는 원화(KRW)
- **TYPE 판정 (2026-11-27)**: 세트 구성 개수(pcs)가 1개면 단품(`Single Iron` 또는 `Wedge`), 2개 이상이면 `Iron Set`. Type 컬럼은 보조 판단용
- **BOX/NO**: 원본 패킹리스트의 Box NO(ffill 채움)/No를 별도 컬럼으로 분리 (PRODUCT CODE 미사용)

### 핵심 정제 규칙
- PRODUCT NAME: `{Brand} Iron Set / {Model}[ (year≥2020)] / {N}pcs / [Lefty /] {Flex} [/ Women]`
  - 단품이면 `{N}pcs` 자리에 `#7 Iron`(Single Iron) 또는 `PW`/`#10(PW)`(Wedge)
  - 모델명 없으면 `Classic`
  - L flex 또는 FLEX가 `L`로 시작 → Women 간주(Flex 생략 + `/ Women`)
  - FLEX에 `Left hand`/`Lefty` → `/ Lefty` (Flex 앞 삽입)
  - **XXIO**: 브랜드 XXIO + 모델 `mp###` → `XXIO N` (÷100, 예 `mp800`→`XXIO 8`)
- **SPEC 순서 (2026-07-12 정정)**: `{Shaft} shaft, {flex-full}, {N}pcs (#...), {gender}'s {hand}-handed` — **flex가 pcs보다 앞** (GDO/공통 규칙과 통일). 이전 버전은 pcs가 flex보다 앞이라 뒤바뀌어 있었음
- SPEC 샤프트: `{샤프트모델명} {소재} shaft` (모델명 없으면 `{소재} shaft`)
  - 소재: FLEX에 Graphite 있으면 Graphite, 아니면 Steel
- **Wedge(간단형)**: PRODUCT NAME `{Brand} Wedge / {loft}.0°`, SPEC `{loft}.0 degrees, Men's right-handed`

### 신규 입력 포맷 `KOR_raw` (2026-08-21 추가)
발주처가 이미 컬럼 분리된 양식을 보내기 시작 → `kor/scripts/kor_raw_reader.py`가 전담.
`kor_refine.py`의 `process_file`이 **시트명으로 자동 분기** (`패킹리스트` 없으면 KOR_raw 경로).

컬럼: `No | Box | Type | Brand | Model | Etc | Iron pcs | Shaft | Material | Flex | P_KOR | P_CAD | Product name`

| 항목 | 규칙 |
|------|------|
| 모델명 | `Model` 컬럼 기준 + 문자 뒤 공백+숫자 결합(`SIM 2`→`SIM2`, `AP 1`→`AP1`). Product name에서 뽑은 모델과 다르면(정보손실/오분리) **Product name 채택** (`APEX 6`→`APEX PRO`, `AP 1`→`AP1 718`, `JPX 921`→`JPX921 TOUR`) |
| PRICE | **`P_CAD` 원본 값 그대로** (반올림 없음). 기존 패킹리스트 포맷은 `P_KOR` 원화 정수 — 혼동 주의 |
| Lefty/Women | `Etc` 컬럼(`Lefty`/`Women`) + `Flex`가 `L`이면 Women |
| Flex | `Flex` 컬럼 직접 사용 (`SR`→`R(S)`) |
| 세트구성 | `Iron pcs` 컬럼(`7pcs (4,5,6,7,8,9,P)`) 파싱 |
| 오타보정 | `MODEL_TYPO`(STEATH→STEALTH), `SHAFT_TYPO`(Dyanmic→Dynamic) — 새 오타 발견 시 여기에 추가 |

### 입력 포맷 변형 `KOR_raw v2` (2026-09-12 등장)
발주처가 컬럼을 또 바꿔서 보냄. **기존 스크립트는 이 양식을 자동 인식하지 못함** (사용자 결정: 일회성 처리, 리더 정식 확장은 보류)

컬럼: `NO | Code | Type | Gen | Brand | Product | Model | Iron (pcs) | Shaft | Flex | P_CAD | BOX | P_KWN`

| 항목 | 기존 `KOR_raw` | v2 |
|------|---------------|-----|
| 상품코드 | 없음 | **`Code` 신규** (26095002 등 → Shopify SKU로 사용 가능) |
| 레프티/여성 | `Etc` | `Gen` |
| 상품명 | `Product name` | `Product` |
| 소재 | `Material` 별도 컬럼 | **`Shaft` 문자열 끝에 포함** (`N.S.PRO 950GH Neo Steel`) → 끝 `Steel`/`Graphite` 분리 필요 |
| 세트구성 | `6pcs (5,6,…)` | `6pcs (#5,6,…)` — `#` 포함. 로프트 토큰이 `48`(별표 없음)로 와서 `48°` 변환 시 보정 필요 |
| 가격 | `P_KOR`(원) / `P_CAD` | `P_CAD` / `P_KWN` (철자 주의) |
| Type 값 | `Iron Set` | `Iron` ⚠️ **세트인데도 `Iron`** → 단품 판정에 Type을 쓰면 안 되는 이유 |

> 같은 양식이 계속 들어오면 `kor_raw_reader.py`에 컬럼 별칭(`Gen`≡`Etc`, `Product`≡`Product name`)과 소재 자동분리를 정식 반영할 것. Wedge 규칙까지 바꾸면 `tests/golden/kor_golden.xlsx` 갱신 필요.

### 2026-09-12 작업 (일회성)

| 파일 | 상태 |
|------|------|
| `kor/input/20260912_KOR_raw.xlsx` | ✅ 붙여넣기 데이터 → 입력 xlsx 복원 (24건) |
| `kor/excel-results/KOR_Shopify_Ready_20260912.xlsx` | ✅ 정제 완료 (Iron Set 22 + Wedge 2, validate 통과, 24행 교차검증 이상 없음) |
| `kor/scripts/kor_20260912_oneoff.py` | 일회성 스크립트 (원본 데이터 내장, 재실행 가능) |

사용자 확정 사항 (이번 건 한정):
- **출력 7컬럼**: `BOX | NO | CODE | TYPE | PRODUCT NAME | SPECIFICATION | PRICE` (CODE 추가)
- **Wedge에 샤프트/플렉스 포함** — 기존 간단형(로프트만)과 다름
  예) NAME `SPOTIN Wedge / 52.0° / S`, SPEC `Dynamic Gold S200 Steel shaft, Stiff-flex, 52.0 degrees, Men's right-handed`
- **PRICE는 `P_CAD` 원본 유지** — No.7 SPOTIN 52°가 `50`(동일 원가 ₩500,000인 No.12는 `523`)이라 오타 의심되나 **보정하지 않음**. 발주처 확인 대상
- 세트 토큰 `48` → `48°` 보정 적용 (2026-08-22 로프트 토큰 표준)

### 정제 스크립트 실행
```bash
cd kor/scripts
# .xls 읽기 위해 xlrd 필요: pip install pandas openpyxl xlrd
# 기존 패킹리스트 포맷
python kor_refine.py "../input/20260625_Golfzary.xls" "../excel-results/KOR_Shopify_Ready_20260625.xlsx"
# 신규 KOR_raw 포맷 (동일 명령, 시트명으로 자동 분기)
python kor_refine.py "../input/20260821_KOR_raw.xlsx" "../excel-results/KOR_Shopify_Ready_20260821.xlsx"
```

> ⚠️ 세션 중간에 폴더명을 변경(예: gfd→kor)하면 마운트 캐시 불일치로 마운트 폴더에 엑셀 직접 저장이 안 될 수 있음 → **새 세션**에서 작업하면 정상 저장됨
> ⚠️ **(2026-09-12 확인) `device_bash` 마운트 불가** — Windows 9월 8일 업데이트 영향으로 로컬 Linux 워크스페이스가 기동되지 않음(`no Plan9 drive shares mounted`). 이 기간에는 **로컬 python 직접 실행 경로(v4.7)를 쓸 수 없고**, `device_stage_files`로 스크립트·입력을 클라우드 컨테이너에 올려 실행한 뒤 `device_commit_files`로 결과를 되돌려야 함
> 상세 SOP → `kor/workthrough/project-workthrough.md` 참조

---

## 공통 출력 형식 (Shopify 5컬럼)

| 컬럼 | 내용 |
|------|------|
| PRODUCT CODE | 상품코드 |
| TYPE | Wood / Driver / Hybrid / Iron Set / Single Iron / Wedge / Putter / Shaft |
| PRODUCT NAME | `{Brand} {Type} / {Model} / {Number(loft)} / [Lefty /] {Flex} [/ Women]` |
| SPECIFICATION | `[{Model,}] {Shaft} shaft, [{length}",] [{N wood/hybrid,}] [{degrees} degrees,] {flex-full}, {gender}'s {hand}-handed` |
| PRICE | JPY 가격 |

### PRODUCT NAME 규칙 요약
- 연도: 2020년 이상만 표기
- Driver: `10.0°` / Wood: `3W(15.0°)` / Hybrid: `7H(31.0°)` / Putter: `34"` (항상 소숫점 1자리)
- Single Iron: `#7 Iron` (로프트 미표기) / 단품 웨지: `PW(46.0°)`, `#10(PW)` — 아래 「단품 아이언」 절 참조
- Women + L flex → Flex 생략, `/ Women`만 표기
- Lefty: `/ Lefty`를 Flex 앞에 삽입

### SPECIFICATION 규칙 요약
- Length: **Putter 타입만** 표시
- Putter: SPEC 첫 번째에 모델명 삽입
- 성별 기본값: `Men's` / 손잡이 기본값: `right-handed`
- Wood/Hybrid 번수: degrees 앞에 삽입 (`5 wood`, `7 hybrid`)

---

## Hybrid 번수 매핑 (공통, 2026-08-21 개정)

`shared/common/hybrid.py` `resolve_hybrid_number(number, loft, default)` — 우선순위 2단계

**1순위: 원본 `番手`가 유효한 유틸 번수(2~9)면 그대로 사용**
- 인식 형식: `U4` / `4U` / `4H` / `4` (전각 `４Ｕ`는 NFKC 정규화 후 인식)
- **제조사마다 번수 체계가 달라 같은 로프트에 다른 번수가 나오는 것은 정상** (예: 21°가 FOURTEEN은 `3H`, PING은 `4H`)
- **1번 유틸(`U1`/`1H`)은 실물이 없으므로 유효 범위에서 제외** → 2순위로 넘어감

**2순위: 番手가 번수가 아니면 로프트 도수에서 산출**
- Titleist 등 일부 상품은 番手 자리에 도수(`21`, `25`)가 들어와 `21(21.0°)` / `21 hybrid` 중복 출력됨
- 두 자리 이상 값은 번수로 인정하지 않음

**기준표 B** (2순위에서 사용, `hybrid_number_from_loft`)

| 로프트 | 번수 |
|--------|------|
| 17-18° | 2H |
| 19-20° | 3H |
| 21-23° | 4H |
| 24-26° | 5H |
| 27-29° | 6H |
| 30-32° | 7H |

- 범위(17~32°) 밖이거나 파싱 불가 → 원본 `番手` 폴백
- PRODUCT NAME(`4H(21.0°)`)과 SPECIFICATION(`4 hybrid`) 양쪽에 동일 적용 (**한쪽만 고치면 불일치**)
- 적용 스크립트: `gdo_refine.py`, `gpr_refine.py` (KOR은 Iron Set/Single Iron/Wedge만 다루므로 해당 없음)
- `NUMBER_NORMALIZE`는 GDO·GPR 양쪽 모두 `U8/U9/8U/9U/8H/9H`까지 확장됨
- 회귀 커버: `tests/fixtures/GDO_Raw_20260801.xlsx` (Hybrid 34건) → `GDO-Hybrid` 케이스

---

## 단품 아이언 (Single Iron) — 2026-11-27 확정

Shopify 상품 타입 정리(2026-11-26)에 맞춰 단품 아이언 출력 규칙을 변경.
공통 모듈: `shared/common/single_iron.py` (3사 공통, Hybrid 번수 규칙과 같은 방식)

| 항목 | 규칙 |
|------|------|
| TYPE | 옛 `Iron` → **`Single Iron`** (`validate.py` 허용 목록에서 `Iron` 제거 → 옛 표기 자동 검출) |
| PRODUCT NAME | `{Brand} Single Iron / {Model} / #7 Iron / [Lefty /] {Flex} [/ Women]` — **로프트 미표기** |
| SPECIFICATION | `{Shaft} shaft, {flex-full}, #7 Single Iron, {degrees} degrees, {gender}'s {hand}-handed` |
| 웨지로 보낼 번호 | `PW` `AW` `SW` `GW` `LW`, `#10`(=PW), `#11`(=AW). 전각·단독 `P/A/S/G` 포함 (단독 `L`은 Ladies flex 혼동으로 제외) |
| 웨지 Title | 기존 형식 그대로 `{Brand} Wedge / {Model} / PW(46.0°) / {Flex}` |
| `#10`/`#11` | `{Brand} Wedge / {Model} / #10(PW) / {Flex}` — **로프트는 SPEC에만** |
| 유틸리티 아이언 | `ユーティリティアイアン` / `Utility Iron` / `Driving Iron` 등은 **Hybrid가 아니라 Single Iron** |
| 번호 정규화 | `7` / `#7` / `7I` / `I7` / `７Ｉ` → `#7` |

### 사이트별 적용 지점
- **GDO**: `gdo_mapping.get_club_type()` — `is_utility_iron()`을 **`ユーティリティ` 매칭보다 먼저** 호출(순서 바꾸면 유틸리티 아이언이 Hybrid로 오분류). `gdo_refine.resolve_club_type()`이 단품 아이언→웨지 승격 담당
- **GPR**: `gpr_mapping.CLUB_TYPE_MAP`의 `アイアン` → `Single Iron`. `gpr_refine.resolve_type_en()`이 유틸리티 아이언·웨지 승격 담당
- **KOR**: `kor_refine.build_iron_row()` / `kor_raw_reader.build_iron_row_raw()`
  - ⚠️ **판정은 세트 구성 개수(pcs)가 1개일 때만 단품**. Type 컬럼은 보조 판단용 — `KOR_raw v2` 양식은 **아이언 세트도 Type을 `Iron`으로** 보내므로 Type만 보면 세트가 전부 오분류됨
  - 패킹리스트(병합형)는 `split_name()`이 모델명 끝 숫자(`SIM 2`, `APEX 6`)와 혼동되지 않는 표기만 단품으로 인식: `#7` / `7I` / `PW`·`AW`·`SW`·`GW`·`LW`. **콤마 없는 맨숫자(`M2 7`)는 의도적으로 제외** → 실제 단품 샘플이 들어오면 표기 형태를 확인해 추가할 것
  - KOR 입력에는 로프트 컬럼이 없어 단품 웨지 Title은 `PW`까지만 (로프트 괄호 없음)
- **`run_today.py`의 `CLUB_TYPE_TRANS`는 변경하지 않음** — 이 맵은 TYPE이 아니라 **상품명 텍스트 번역용**이라 `Single Iron`으로 바꾸면 `Single`이 모델명에 섞여 들어감

### 회귀 커버
- fixture 생성: `python tests/make_single_iron_fixtures.py` (실수집 데이터에 단품 0건이라 합성)
- 케이스: `GDO-SingleIron` / `GPR-SingleIron` / `KOR-SingleIron` / `KOR-raw-SingleIron`
- `KOR-raw-SingleIron`에는 **Type=`Iron`인 세트 행**이 포함되어 오분류를 자동 검출

---

## Flex 매핑 (공통)

| 원본 | PRODUCT NAME | SPECIFICATION |
|------|-------------|---------------|
| S / Ｓ | S | Stiff-flex |
| R / Ｒ | R | Regular-flex |
| L / Ｌ | L (Women시 생략) | Ladies-flex |
| A / Ａ | A | Senior-flex |
| SR / ＳＲ | R(S) | Stiff-Regular |
| X / Ｘ | X | Extra-Stiff-flex |
| S200/S300/S400 | S | Stiff-flex |
| R200/R300/R400 | R | Regular-flex |
| X100/X200 | X | Extra-Stiff-flex |
| 미상/판별불능/빈값 | ?? | ??-flex |

**미상 flex 공통 규칙 (2026-07-18, shared/common/flex.py `resolve_flex_short`)**
- Putter: flex 항상 미표기 (NAME/SPEC 모두)
- Wedge: 있으면 그대로 반영(S/R/`Wedge-flex` 등), 미상/판별불능 → **미표기** (?? 아님)
- 그 외: 미상 → `??` (NAME `/ ??`, SPEC `??-flex`)
- GDO 원본 Flex `WEDGE` → NAME 생략, SPEC `Wedge-flex`만 표기 (gdo_mapping)

---

## 2026-07-18 리팩터링 (v5.0)

### 규칙 변경 (3사 공통화)
- **미상 flex → `??`**: Putter 제외(미표기), Wedge는 있으면 반영·미상 시 미표기(S 강제 폐지). `shared/common/flex.py resolve_flex_short()`
- **세트구성 표기 통일**: `{N}pcs(#5,6,7,8,9,PW)` (GDO식). GPR `5I`→`5`, KOR `P/A/S`→`PW/AW/SW`. `shared/common/set_contents.py`
- **세트 토큰 표준 (2026-08-22 확장)**: `G`→`GW`(갭웨지), 두 자리 숫자+`*`→도수 표기(`48*`→`48°`). `W`(PING 웨지)·`U`(유틸)는 원본 유지
- **브랜드 매핑 단일화**: `shared/common/brand.py` — JP_BRAND_MAP(GDO 슈퍼셋: ウイルソン/PXG 등 포함), BRAND_EN_FIX(KOR `Ping`→`PING` 등), get_brand(startswith 우선 + 부분매칭 fallback, `ピンク` 오탐 방어)
- **Putter 규칙 통일**: flex·degrees 미표기, 可変→`Adjustable`/`Adjustable length` (GDO·GPR 공통)
- **GDO degrees**: Iron Set/Putter 제외 (GPR과 통일)
- **GPR 수정**: 빈 flex `-flex` 버그 해결, 모델명 끝 번수 제거 순서 수정(레프티 제거 후), XXIO 모델 판별불가 시 브랜드 중복 방지
- **엑셀 스타일 통일**: 3사 모두 Arial/헤더 1F4E79/thin 테두리/데이터 셀 무배경

### 회귀 테스트 (복구 완료)
- 입력: `tests/fixtures/` (git 추적) — GDO_Raw_20260604 / GDO_Raw_20260801 / GolfPartner_Bookmarks_20260517 / 20260625_Golfzary.xls
  + 단품 아이언 합성 fixture 4종 (`*_SingleIron_20261127.*`, 생성: `tests/make_single_iron_fixtures.py`)
- **규칙 변경 시 표준 절차**: ①`python tests/run_regression.py` 실패 확인 → ②diff 검토 → ③`--update-golden` → ④재실행 green 확인
- **정제 작업 완료 시마다 회귀 테스트 1회 실행**

### 출력 자동 검증 (`shared/common/validate.py`)
- 각 refine 스크립트 말미 자동 실행: 일본어 잔존/nan/단독 -flex/미처리 마커/TYPE/PRICE/SPEC 어미 점검
- 단독 실행: `python shared/common/validate.py <output.xlsx>`

### 기타
- `requirements.txt` 추가 (pandas/openpyxl/xlrd)
- `gdo_save_raw.py` → LEGACY 표기 (run_today.py로 대체)
- **레퍼런스 DB `00 Trade_DB_2602.xlsx` — 2026-11-27 미사용 분류**
  - 과거 거래 가격 참조용(6,297행, `CODE|TYPE|PRODUCT NAME|SPECIFICATION|PRICE`)이었으나 **파이프라인 코드에서 읽는 곳이 없어** 미사용으로 정리
  - `shared/input/`, `gpr/input/` 두 사본을 `_to_delete/trade_db/{shared_input,gpr_input}/`로 이동 (두 폴더는 비게 됨)
  - 복원이 필요하면 `_to_delete/trade_db/` 또는 GitHub 이력에서 가져올 것
  - 미정리 상태로 남은 품질 문제(다시 쓸 경우 먼저 처리): 단품 아이언 164행이 TYPE `Etc`로 남아 있음(`Single iorn` 오타 22행 포함), TYPE 끝 공백·대소문자 13행, TYPE과 타이틀 표기 불일치 46행, 타이틀 번호 위치가 신규 `#7 Iron` 형식과 다름
