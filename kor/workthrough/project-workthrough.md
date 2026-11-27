# KOR INVOICE → Shopify 변환 업무 프로세스

작성일: 2026-06-26
관련 스크립트: `kor/scripts/kor_refine.py`, `kor/scripts/kor_mapping.py`

> ℹ️ 이 프로젝트는 기존 "GFD(Vancouver rev)" 형식을 폐기하고, 한국 INVOICE 엑셀을 새 입력 소스로 사용하는 신규 프로세스입니다. (입력 형식이 완전히 달라 스크립트를 새로 작성)

---

## 1. 개요

한국에서 발행한 INVOICE 엑셀 파일을 Shopify 업로드 전용 6컬럼 형식으로 변환합니다.

- **입력 파일**: `kor/input/YYYYMMDD_*.xls` (예: `20260625_Golfzary.xls`)
- **처리 시트**: `패킹리스트` (영문 데이터 시트)
- **출력 파일**: `kor/excel-results/KOR_Shopify_Ready_YYYYMMDD.xlsx`
- **출력 컬럼(6개)**: `BOX | NO | TYPE | PRODUCT NAME | SPECIFICATION | PRICE`
- **데이터 특성**: Iron Set 위주이며 Wedge 혼재 가능 (Type 컬럼으로 분기)

---

## 2. 입력 파일 구조 (`패킹리스트` 시트)

헤더는 2번째 행(`header=1`)에 위치. 사용 컬럼:

| 컬럼 | 예시 | 용도 |
|------|------|------|
| Type | `Iron` | 데이터 행 판별 (값 있으면 처리, total/빈행 제외) |
| Brand | `Mizuno`, `TaylorMade` | 브랜드명 |
| Product name | `P790(2021)  5,6,7,8,9,P` | 모델명 + 세트구성 혼재 → 분리 필요 |
| FLEX | `Steel Dynamic Gold S200 S200` | 소재 + 샤프트명 + 플렉스 혼재 → 분리 필요 |
| Price (won) | `600000` | 원화 가격 (KRW) |

> 같은 파일의 `DPL-K`(한국어 원본), `인보이스`(거래 헤더), `사진`(빈 시트)는 사용하지 않음.

---

## 3. 스크립트 실행 방법

```bash
cd kor/scripts
python kor_refine.py "../input/20260625_Golfzary.xls" "../excel-results/KOR_Shopify_Ready_20260625.xlsx"
```

> 필요 라이브러리: `pip install pandas openpyxl xlrd` (`.xls` 읽기에 xlrd 필요)

---

## 4. 6컬럼 출력 규칙

| 컬럼 | 규칙 |
|------|------|
| BOX | 원본 패킹리스트의 Box NO (박스 첫 행에만 있던 값을 forward fill로 전 행에 채움) |
| NO | 원본 패킹리스트의 No (Iron은 순번, Wedge는 `**`→빈칸) |
| TYPE | 항상 `Iron Set` |
| PRODUCT NAME | `{Brand} Iron Set / {Model}[ (year)] / {N}pcs / {Flex}` |
| SPECIFICATION | `{ShaftModel} {Material} shaft, {flex-full}, {N}pcs (#...), {gender}'s right-handed` |
| PRICE | `Price (won)` 정수 (KRW) |

### PRODUCT NAME 세부 규칙
- 모델명이 없으면 → `Classic` (예: Cleveland → `Cleveland Iron Set / Classic / ...`)
- 연도: `(2020)` 이상만 표기 (`P790(2021)` → `P790 (2021)`)
- **L flex → Women 간주**: Flex 표기 생략하고 끝에 `/ Women` 추가

### SPECIFICATION 세부 규칙
- **조립 순서 (2026-07-12 정정)**: `{Shaft} shaft, {flex-full}, {N}pcs (#...), {gender}'s {hand}-handed` — **flex를 pcs보다 앞**에 배치(GDO/공통 규칙과 통일). 이전엔 `spec_parts=[shaft_disp, set_label]`로 pcs가 flex보다 앞이라 뒤바뀜 → `spec_parts=[shaft_disp]` 후 flex, pcs 순으로 append하도록 수정
- 샤프트 표기 순서: **`{샤프트모델명} {소재} shaft`**
  - 예: `Dynamic Gold S200 Steel shaft`, `N.S.PRO 950R Steel shaft`
  - 샤프트 모델명이 없으면 소재만: `Graphite shaft` / `Steel shaft`
- 소재 판별: FLEX 셀에 `Graphite` 포함 → Graphite, 그 외 → Steel
- 세트구성: 첫 항목에만 `#` 부착 (`5,6,7,8,9,P` → `#5,6,7,8,9,P`)
- 변칙 세트구성(`P/S`, `W,U` 등)은 원본 유지
- 성별 기본 `Men's`(L flex만 `Women's`), 손잡이 기본 `right-handed`

---

## 5. FLEX 셀 파싱 (소재 / 샤프트명 / 플렉스)

`parse_flex()` 처리 흐름:
1. `Graphite` 포함 여부 → 소재 결정
2. 소재 단어(Steel/Graphite) 제거 → 나머지 = 샤프트명 후보
3. 끝 토큰에서 플렉스 약자 추출
   - `S200/S300/S400` → S, `R200/R300/R400` → R, `X100/X200` → X
   - `950SR` → SR, `950R`/`850R`/`105X` → 끝 글자
   - 순수 `S/R/L/A/X/SR` → 그대로
4. 끝 토큰이 **순수 플렉스(S/R/L 등)** 면 샤프트명에서 제거 (등급코드는 유지)
5. 중복 토큰 제거 (`S200 S200` → `S200`)

### Flex 매핑

| 원본 등급 | 약자(NAME) | 정식(SPEC) |
|----------|-----------|-----------|
| S, S200, S300, S400 | S | Stiff-flex |
| R, R200, R300, 950R, 850R, 750R | R | Regular-flex |
| L | L (→ Women) | Ladies-flex |
| A | A | Senior-flex |
| SR, 950SR | R(S) | Stiff-Regular |
| X, X100, 105X | X | Extra-Stiff-flex |

---

## 6. Product name 파싱 (모델명 / 세트구성)

`split_name()`: 끝부분의 콤마 나열(`[0-9PASWU/]` 패턴)을 세트구성으로 분리, 앞부분을 모델명으로.
- 세트구성 개수 = pcs (`5,6,7,8,9,P` → 6pcs)
- 모델명 비면 `Classic`
- 모델명 내 `(연도)` 추출 후 2020 이상만 표기

---

## 7. 출력 엑셀 스타일

- 헤더: Arial 11pt Bold, 흰색 글자, 남색(#1F4E79) 배경
- 데이터 셀: Arial 10pt, **배경색 없음(무색)**
- BOX / NO / TYPE / PRICE: 가운데 정렬, PRODUCT NAME / SPECIFICATION: 왼쪽 정렬 + 줄바꿈
- 컬럼 너비: BOX 8 / NO 8 / TYPE 12 / PRODUCT NAME 60 / SPECIFICATION 90 / PRICE 12, 1행 고정

---

## 7-1. 타입/특수 규칙 (2026-06-26 확장)

### Wedge (간단형)
- Product name이 로프트만 있음 (`52 degrees`) → PRODUCT NAME `{Brand} Wedge / {loft}.0°`
- SPEC: `{loft}.0 degrees, Men's right-handed` (샤프트·플렉스 없음)

### FLEX 앞 `L` = Ladies → Women
- `L 41g Graphite` 처럼 FLEX가 `L`로 시작하면 여성용으로 간주
- PRODUCT NAME: Flex 생략 + `/ Women`, SPEC: `Ladies-flex, Women's right-handed`
- 샤프트명은 `L` 제거 후 나머지 (`41g Graphite shaft`)

### `Left hand` = Lefty
- FLEX에 `Left hand`/`Lefty` 포함 → PRODUCT NAME에 `/ Lefty`(Flex 앞), SPEC `... left-handed`
- 해당 텍스트는 샤프트명에서 제거

### XXIO 전용 규칙 (구 GDO/GFD 규칙 계승)
- 브랜드가 XXIO(대소문자 무관)이고 모델명이 `mp{N}00` 패턴이면 → `XXIO {N}` (숫자 ÷ 100)
  - `mp800` → XXIO 8, `mp900` → XXIO 9, `mp1000` → XXIO 10, `mp1100` → XXIO 11, `mp1200L` → XXIO 12
- mp 패턴이 아니면 원본 모델명 유지. 브랜드는 항상 `XXIO`로 표준화
- 구현: `kor_mapping.apply_xxio_rule(brand, model)`

---

## 8. 작업 히스토리

| 날짜 | 파일 | 비고 |
|------|------|------|
| 2026-06-26 | KOR_Shopify_Ready_20260611.xlsx | 신규 프로세스 최초 변환 (32건, 전량 Iron Set) |
| 2026-06-26 | KOR_Shopify_Ready_20260625.xlsx | Wedge·L→Women·Lefty·XXIO 규칙 추가 (40건: Iron 32 + Wedge 8) |
| 2026-08-21 | KOR_Shopify_Ready_20260821.xlsx | 컬럼 분리형 `KOR_raw` 포맷 대응 (`kor_raw_reader.py` 신설) |
| 2026-09-12 | KOR_Shopify_Ready_20260912.xlsx | `KOR_raw v2` 변형 — **일회성 스크립트로 처리** (24건: Iron Set 22 + Wedge 2, 7컬럼) |

---

## 9. 주의사항

1. **`.xls` 읽기**: 구형 xls 포맷이라 `xlrd` 필요
2. **헤더 위치**: `패킹리스트` 시트 헤더는 2번째 행 → `header=1`
3. **데이터 행 판별**: `Type` 컬럼 값 유무로 판단 (total 합계행/빈행 자동 제외)
4. **타입 확장 시**: 현재 Iron 전용. Driver/Wood/Putter 등이 들어오면 `_get_num_field` 류 로직 추가 필요

---

## 2026-07-18 규칙 변경 (v5.0 공통화)

- **미상 flex → `??`**: FLEX 셀 판별 실패 시 NAME `/ ??`, SPEC `??-flex` (`shared/common/flex.py resolve_flex_short`)
- **세트구성 표준화**: `6pcs (#7,8,9,P,A,S)` → `6pcs(#7,8,9,PW,AW,SW)` — P→PW, A→AW, S→SW (`shared/common/set_contents.py`)
- **브랜드 casing**: `Ping`→`PING` 등 `shared/common/brand.py BRAND_EN_FIX` 적용
- **출력 검증**: `shared/common/validate.py`가 kor_refine 말미 자동 실행
- 정제 후 `python tests/run_regression.py` 1회 실행 (fixtures: `tests/fixtures/20260625_Golfzary.xls`)

---

## 2026-09-12 — `KOR_raw v2` 일회성 처리

### 배경
발주처가 붙여넣기 텍스트로 24건을 전달. 컬럼 구성이 기존 `KOR_raw`와 달라 `kor_raw_reader.py`가 그대로 읽지 못함.

입력 컬럼: `NO | Code | Type | Gen | Brand | Product | Model | Iron (pcs) | Shaft | Flex | P_CAD | BOX | P_KWN`

| 항목 | 기존 `KOR_raw` | v2 | 대응 |
|------|---------------|-----|------|
| 상품코드 | 없음 | `Code` | 출력에 `CODE` 컬럼 추가 |
| 레프티/여성 | `Etc` | `Gen` | 컬럼명만 다름, 값 규칙 동일 |
| 상품명 | `Product name` | `Product` | 모델명은 `Model` 컬럼이 이미 정제되어 있어 그대로 사용 |
| 소재 | `Material` 별도 | `Shaft` 끝에 포함 | 정규식 `\s*\b(steel\|graphite)\b\s*$`로 분리 |
| 세트구성 | `6pcs (5,6,…)` | `6pcs (#5,6,…)` | `#` 제거 후 토큰 정규화. 2자리 숫자 단독(`48`)은 `48*`로 보정해 `48°` 출력 |
| 가격 | `P_KOR`/`P_CAD` | `P_CAD`/`P_KWN` | `P_CAD` 원본 그대로 |
| Type | `Iron Set` | `Iron` | `wedge` 여부로만 분기하므로 영향 없음 |

### 사용자 확정 사항 (이번 건 한정 — 기존 스크립트 미변경)
1. **처리 방식**: 기존 `kor_refine.py`/`kor_raw_reader.py`는 그대로 두고 일회성 스크립트 `kor/scripts/kor_20260912_oneoff.py`로 처리 (원본 24행이 스크립트에 내장되어 재실행 가능)
2. **출력 7컬럼**: `BOX | NO | CODE | TYPE | PRODUCT NAME | SPECIFICATION | PRICE`
3. **Wedge에 샤프트/플렉스 포함** (기존 간단형과 다름)
   - NAME: `SPOTIN Wedge / 52.0° / S`
   - SPEC: `Dynamic Gold S200 Steel shaft, Stiff-flex, 52.0 degrees, Men's right-handed`
   - SPEC 순서는 공통 규칙(shaft → flex → degrees → gender/hand) 준수
4. **PRICE는 P_CAD 원본 유지** — No.7 SPOTIN 52°가 `50`. 동일 원가(₩500,000)인 No.12는 `523`이라 오타 의심되나 사용자 지시로 보정하지 않음 → **발주처 확인 필요**

### 검증 결과
- `shared/common/validate.py` 통과 ✓
- 24행 교차검증 이상 없음: pcs 개수 ↔ 토큰 수, NAME↔SPEC의 pcs·Lefty·Women 일치, CODE/BOX/PRICE ↔ 원본 대조, SPEC 어미, 한글·`nan`·`--flex` 잔존 없음
- 분포: BOX 1/2/3 각 8건, Iron Set 22 + Wedge 2, P_CAD 합계 9,741

### 실행 환경 이슈
`device_bash` 로컬 워크스페이스가 기동 실패 (`no Plan9 drive shares mounted`, Windows 9월 8일 업데이트 영향). 로컬 python 직접 실행 불가 →
`device_stage_files`로 `shared/common/*`, `kor/scripts/*`를 클라우드 컨테이너에 올려 실행 → `device_commit_files`로 결과 반환하는 경로 사용.

### 다음에 같은 양식이 오면
`kor_raw_reader.py`에 아래를 정식 반영 검토:
- 컬럼 별칭 매핑 (`Gen`≡`Etc`, `Product`≡`Product name`, `Iron (pcs)`≡`Iron pcs`)
- `Material` 컬럼 없을 때 `Shaft` 끝에서 소재 자동 분리
- `Code` 있으면 `CODE` 컬럼 출력 (없으면 기존 6컬럼 — 하위호환)
- Wedge 샤프트/플렉스 표기 → **이 변경은 `tests/golden/kor_golden.xlsx` 갱신 필요** (①회귀 실패 확인 → ②diff 검토 → ③`--update-golden` → ④재실행 green)

---

## 2026-11-27 — 단품 아이언 TYPE/Title 변경 (Single Iron)

Shopify 상품 타입 정리(2026-11-26) 반영. 상세 규칙은 루트 `CLAUDE.md` 「단품 아이언 (Single Iron)」 절 참조.

| 항목 | 변경 전 | 변경 후 |
|------|---------|---------|
| TYPE | `Iron` | `Single Iron` |
| PRODUCT NAME | `{Brand} Iron / {Model} / #7(34.0°) / {Flex}` | `{Brand} Single Iron / {Model} / #7 Iron / {Flex}` (로프트 미표기) |
| SPEC | 번수 라벨 없음 | `#7 Single Iron` 라벨 추가 |
| PW·AW·SW·GW·LW·#10·#11 단품 | `Iron` | `Wedge` (`#10`은 `#10(PW)`, 로프트는 SPEC에만) |
| 유틸리티 아이언 | Hybrid 오분류 가능 | `Single Iron` |

- 공통 모듈: `shared/common/single_iron.py`
- 회귀 케이스 추가 → `python tests/run_regression.py` 로 확인

### KOR 적용 지점
- `kor_refine.build_iron_row()` / `kor_raw_reader.build_iron_row_raw()`
- **판정 기준: 세트 구성 개수(pcs)가 1개일 때만 단품.** Type 컬럼은 보조 판단용
  - ⚠️ `KOR_raw v2`(2026-09-12 등장) 양식은 **아이언 세트도 Type을 `Iron`으로** 보냄 → Type만 보고 판정하면 세트가 전부 단품으로 오분류됨
- 패킹리스트(병합형) `split_name()`은 모델명 끝 숫자(`SIM 2`, `APEX 6`, `MP-4`)와 혼동되지 않는 표기만 단품으로 인식
  - 인식: `#7` / `7I` / `PW`·`AW`·`SW`·`GW`·`LW`
  - **미인식(의도적): 콤마 없는 맨숫자 `M2 7`** → 실제 단품 샘플이 들어오면 표기를 확인해 추가할 것
- `kor_raw_reader._strip_single_token()`: 단품 행의 Product name 꼬리 번호를 모델명 추출 전에 제거 (`mp900 7` → `mp900` → XXIO 규칙 정상 적용)
- KOR 입력에는 로프트 컬럼이 없어 단품 웨지 Title은 `PW`까지만 (로프트 괄호 없음)
- 회귀 케이스: `KOR-SingleIron`, `KOR-raw-SingleIron` (후자는 Type=`Iron` 세트 행 포함)
- 159행 「현재 Iron 전용」 메모: 단품(`Single Iron`)·웨지 분기가 추가되었으므로 갱신됨
