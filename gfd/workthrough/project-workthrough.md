# GFD (Golf Five Discount) → Shopify 변환 업무 프로세스

작성일: 2026-04-10
관련 스크립트: `gfd/scripts/gfd_refine.py`, `gfd/scripts/gfd_mapping.py`

---

## 1. 개요

GFD(Golf Five Discount) 시스템에서 내보낸 엑셀 파일을 Shopify 업로드 전용 5컬럼 형식으로 변환하는 작업 프로세스입니다.

- **입력 파일**: `gfd/input/YYMMDD GFD_NN.xlsx` (GFD 원본 데이터)
- **출력 파일**: `gfd/excel-results/GFD_Shopify_Ready_YYYYMMDD.xlsx`
- **처리 시트**: `Vancouver (rev)` 우선, 없으면 첫 번째 시트

---

## 2. 폴더 구조

```
gfd/
├── excel-results/       ← 변환 완료 결과 저장
│   ├── GFD_Shopify_Ready_20260328_v1.xlsx
│   ├── GFD_Shopify_Ready_20260328_v2.xlsx
│   └── GFD_Shopify_Ready_20260328_v3.xlsx
├── input/               ← GFD 원본 엑셀 파일
│   └── 260322 GFD_51.xlsx
├── scripts/
│   ├── gfd_refine.py    ← 메인 처리 스크립트
│   └── gfd_mapping.py   ← 매핑 사전 및 유틸리티 함수
└── workthrough/
    └── project-workthrough.md  ← 이 문서
```

---

## 3. 스크립트 실행 방법

```bash
cd gfd/scripts
python gfd_refine.py "../input/입력파일.xlsx" "../excel-results/GFD_Shopify_Ready_YYYYMMDD.xlsx"
```

**실행 예시:**
```bash
python gfd_refine.py "../input/260322 GFD_51.xlsx" "../excel-results/GFD_Shopify_Ready_20260328_v1.xlsx"
```

---

## 4. 입력 파일 컬럼 구조 (Vancouver (rev) 시트)

| 컬럼 | 헤더명 | 스크립트 내 용도 |
|------|--------|-----------------|
| C1  | Item Code | product_code |
| C4  | Manufacturer (JP) | brand_jp (영문 없을 때 fallback) |
| C6  | Manufacturer (EN) | brand_en (Sheet4 XLOOKUP 결과) |
| C7  | Model | model (이미 영문) |
| C8  | Type (JP) | type_jp (영문 매핑 실패 시 fallback) |
| C9  | Type (EN) | type_en → Shopify TYPE 변환 |
| C10 | Shaft | shaft (기본 샤프트명) |
| C12 | Loft | loft (소수 각도) |
| C14 | Stiffness | flex (플렉스 등급) |
| C15 | Length | length (인치, Putter만 표시) |
| C21 | Selling Price (Tax Included) | price (세금 포함 판매가, 반올림) |
| C24 | Reshaft Name | reshaft (있으면 C10 대체) |
| C25 | Left-Handed | lefty (○ → Lefty) |
| C26 | Ladies | women (○ → Women) |
| C32 | Number of Clubs | num_clubs (아이언 세트 개수) |
| C33 | Set Contents | set_contents (세트 구성 "5-9P" 등) |

> ⚠️ 브랜드(C6)와 타입(C9)은 Sheet4에 XLOOKUP 수식으로 영문 변환된 값이므로, `data_only=True`로 읽어야 계산값이 포함됩니다.

---

## 5. 처리 흐름 (gfd_refine.py)

```
입력 엑셀 로드 (openpyxl, data_only=True)
         ↓
'Vancouver (rev)' 시트 선택 (없으면 첫 번째 시트)
         ↓
각 행 처리 (2행부터):
  ├─ 브랜드: C6(EN) 있으면 사용, 없으면 C4(JP) 그대로
  ├─ 모델명 정제 (clean_model)
  │    ├─ 전각 → 반각 변환 (NFKC)
  │    ├─ 일본어 색상 → 영문 (COLOR_MAP)
  │    ├─ 일본어 단어 → 영문 (MODEL_WORD_MAP)
  │    └─ 남은 일본어 문자 제거
  ├─ 클럽 타입 → Shopify TYPE (CLUB_TYPE_MAP)
  ├─ 샤프트: C24(Reshaft) 있으면 우선, 없으면 C10 (SHAFT_TRANSLATE_MAP 번역)
  ├─ 플렉스: FLEX_SHORT_MAP 변환 (S200→S, X100→X 등)
  ├─ 로프트, 길이: float 변환
  ├─ 가격: float → round
  ├─ Lefty: ○/O → True
  ├─ Women: ○/O → True
  └─ 세트 구성: parse_iron_set_contents("5-9P", 6) → "6pcs (#5,6,7,8,9,P)"
         ↓
PRODUCT NAME 생성 (build_product_name)
SPECIFICATION 생성 (build_specification)
         ↓
Shopify 5컬럼 엑셀 저장 (openpyxl)
```

---

## 6. 출력 형식 (Shopify 5컬럼)

| 컬럼 | 내용 |
|------|------|
| PRODUCT CODE | Item Code 원본 |
| TYPE | Driver / Wood / Hybrid / Iron Set / Iron / Wedge / Putter / Full Set |
| PRODUCT NAME | `{Brand} {Type} / {Model} / {번호/로프트} / [Lefty /] {Flex} [/ Women]` |
| SPECIFICATION | `{Shaft} shaft[, {length}"][, {클럽번수},] {loft} degrees, {flex-full}, {gender}'s {hand}-handed[, {세트구성}]` |
| PRICE | 세금 포함 판매가 (JPY, 정수) |

---

## 7. PRODUCT NAME 생성 규칙

### 기본 형식
```
{Brand} {Type} / {Model} / {번호/로프트} / [Lefty /] {Flex} [/ Women]
```

### 타입별 번호/로프트 표기

| 타입 | 표기 형식 | 예시 |
|------|----------|------|
| Driver | `{loft}°` | `10.5°` |
| Wood | `{N}W({loft}°)` | `3W(15.0°)` |
| Hybrid | `{N}H({loft}°)` | `4H(22.0°)` |
| Wedge | `{loft}°` | `52.0°` |
| Iron Set | `{n}pcs` | `6pcs` |
| Putter | `{length}"` | `34"` |

### 특수 규칙
- **Women + L-flex**: Flex 표시 생략, `/ Women`만 추가
- **Lefty**: `/ Lefty`를 Flex 앞에 삽입
- 각도는 항상 소숫점 1자리 (예: `10.0°`)

---

## 8. SPECIFICATION 생성 규칙

### 기본 형식
```
{Shaft} shaft[, {length}"][, {클럽번수},] [{loft} degrees,] {flex-full}, {gender}'s {hand}-handed
```

### 타입별 특이 사항

| 타입 | 특이 사항 |
|------|----------|
| Putter | `{Shaft} shaft` 뒤에 `{length}"` 삽입, 모델명을 SPEC 맨 앞에 삽입 |
| Wood | loft 앞에 `3 wood,` / `5 wood,` 삽입 |
| Hybrid | loft 앞에 `3 hybrid,` / `4 hybrid,` 삽입 |
| Iron Set | loft(degrees) 표시 안 함, flex 뒤에 `6pcs (#5,6,7,8,9,P)` 형식 삽입 |
| Driver | loft만 표시 (번수 없음) |
| Wedge | loft만 표시 (번수 없음) |

### 성별/손잡이
- 기본값: `Men's right-handed`
- Women=True → `Women's right-handed`
- Lefty=True → `...'s left-handed`

---

## 9. 주요 매핑 사전 (gfd_mapping.py)

### 클럽 타입 매핑 (CLUB_TYPE_MAP)

| GFD 원본 (EN) | Shopify TYPE |
|--------------|-------------|
| Iron Set | Iron Set |
| FW | Wood |
| Utility | Hybrid |
| Wedge | Wedge |
| Driver | Driver |
| Putter | Putter |
| Full Set | Full Set |

> 일본어 타입(C8)은 영문 매핑 실패 시 fallback으로 사용

### 플렉스 매핑 (FLEX_SHORT_MAP / FLEX_FULL_MAP)

| 원본 | 약자 | 정식 영문 |
|------|------|---------|
| S, S300, S200, S400 | S | Stiff-flex |
| R, R200, R300 | R | Regular-flex |
| L | L | Ladies-flex |
| A | A | Senior-flex |
| SR | R(S) | Stiff-Regular |
| X, X100 | X | Extra-Stiff-flex |
| 04 | S | Stiff-flex |
| R-2 | R | Regular-flex |
| S-1 | S | Stiff-flex |

### Wood/Hybrid 로프트 → 클럽 번호 (Men's 기준)

| 로프트 범위 | Wood | 로프트 범위 | Hybrid |
|------------|------|------------|--------|
| 11.0~13.5° | 2W | 16.0~18.0° | 2H |
| 13.5~17.0° | 3W | 18.0~21.0° | 3H |
| 17.0~20.0° | 5W | 21.0~23.5° | 4H |
| 20.0~23.5° | 7W | 23.5~26.5° | 5H |
| 23.5~28.0° | 9W | 26.5~29.0° | 6H |
|            |    | 29.0~34.0° | 7H |

> Women's는 로프트 기준이 +1.5~3° 높음

---

## 10. 샤프트명 처리 규칙

1. **Reshaft Name(C24) 우선**: 내용이 있으면 C10(Shaft) 대신 사용
2. **일본어 번역** (SHAFT_TRANSLATE_MAP):
   - `ダイナミックゴールド` → `Dynamic Gold`
   - `NSプロ` → `NS Pro`
   - `スチール` → `Steel` 등
3. **소문자 뒤 숫자 공백 추가**: `NS Pro950GH` → `NS Pro 950GH`
4. **남은 일본어 문자 제거**

---

## 11. Iron Set 세트 구성 파싱 (parse_iron_set_contents)

| 원본 Set Contents | 변환 결과 |
|-----------------|----------|
| 5-9P (6개) | `6pcs (#5,6,7,8,9,P)` |
| 6-9PA (7개) | `7pcs (#6,7,8,9,P,A)` |
| 7-9PS (5개) | `5pcs (#7,8,9,P,S)` |
| 5-910 (6개) | `6pcs (#5,6,7,8,9,10)` (Honma 10-iron) |
| 6-9W (5개) | `5pcs (#6,7,8,9,W)` |

> 개수(num_clubs)가 있으면 pcs에 우선 사용

---

## 12. 출력 엑셀 스타일

- 헤더: Arial 11pt Bold, 흰색 글자, 남색(#1F4E79) 배경
- 데이터 셀: Arial 10pt, **배경색 없음(무색)**
- PRODUCT CODE, TYPE, PRICE: 가운데 정렬
- PRODUCT NAME, SPECIFICATION: 왼쪽 정렬, 자동 줄바꿈
- 컬럼 너비: 22 / 12 / 65 / 85 / 12
- 1행 고정 (`freeze_panes = 'A2'`)

---

## 13. 주의사항 및 트러블슈팅

1. **`data_only=True` 필수**: C6(브랜드 EN), C9(타입 EN)은 Sheet4를 XLOOKUP하는 수식이므로, 계산값을 읽으려면 반드시 `data_only=True` 옵션 사용
2. **전각 문자 정규화**: 일본어 전각 영숫자(Ａ, Ｓ, ＦＷ 등)는 NFKC 정규화로 반각 변환 후 매핑
3. **샤프트 없음 처리**: Shaft가 `-`, `nan`, 빈 문자열이면 SPECIFICATION에서 shaft 부분 생략
4. **빈 행 스킵**: Item Code(C1)가 비어있으면 해당 행 건너뜀
5. **가격 반올림**: C21 값은 float → round()로 정수 변환

---

## 14. 작업 히스토리

| 날짜 | 파일 | 비고 |
|------|------|------|
| 2026-03-28 | GFD_Shopify_Ready_20260328_v1.xlsx | 최초 변환 |
| 2026-03-28 | GFD_Shopify_Ready_20260328_v2.xlsx | 수정 재변환 |
| 2026-03-28 | GFD_Shopify_Ready_20260328_v3.xlsx | 최종본 |
