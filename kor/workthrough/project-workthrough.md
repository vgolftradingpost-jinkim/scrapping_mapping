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
