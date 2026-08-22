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

### 최근 작업 현황 (2026-07-12 기준)
| 파일 | 상태 |
|------|------|
| `GDO_Raw_20260712.xlsx` | ✅ 수집 완료 (104개 상품, 6페이지) |
| `GDO_Shopify_Ready_20260712.xlsx` | ✅ 정제 완료 (104개, 교차검증 pass=104/fail=0) |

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
- 상품 URL 패턴: `CSfGoodsPage_001.jsp?GOODS_NO={ID}`
- `run_today.py`: uploads 폴더의 JSON을 읽어 openpyxl로 직접 Excel 생성

### 상세 SOP
→ `gdo/workthrough/project-workthrough.md` 참조

---

## KOR (한국 INVOICE) 작업

**트리거**: "KOR", "KOR INVOICE", "kor_refine.py"

### 개요
- 입력: 한국 INVOICE 엑셀(`kor/input/YYYYMMDD_*.xls`, 예: `20260625_Golfzary.xls`)의 **`패킹리스트`** 시트
- 출력: `kor/excel-results/KOR_Shopify_Ready_YYYYMMDD.xlsx` (**6컬럼**: `BOX | NO | TYPE | PRODUCT NAME | SPECIFICATION | PRICE`)
- Iron Set 위주 + Wedge 혼재 가능 (Type 컬럼으로 분기). PRICE는 원화(KRW)
- **BOX/NO**: 원본 패킹리스트의 Box NO(ffill 채움)/No를 별도 컬럼으로 분리 (PRODUCT CODE 미사용)

### 핵심 정제 규칙
- PRODUCT NAME: `{Brand} Iron Set / {Model}[ (year≥2020)] / {N}pcs / [Lefty /] {Flex} [/ Women]`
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
> 상세 SOP → `kor/workthrough/project-workthrough.md` 참조

---

## 공통 출력 형식 (Shopify 5컬럼)

| 컬럼 | 내용 |
|------|------|
| PRODUCT CODE | 상품코드 |
| TYPE | Wood / Driver / Hybrid / Iron Set / Iron / Wedge / Putter / Shaft |
| PRODUCT NAME | `{Brand} {Type} / {Model} / {Number(loft)} / [Lefty /] {Flex} [/ Women]` |
| SPECIFICATION | `[{Model,}] {Shaft} shaft, [{length}",] [{N wood/hybrid,}] [{degrees} degrees,] {flex-full}, {gender}'s {hand}-handed` |
| PRICE | JPY 가격 |

### PRODUCT NAME 규칙 요약
- 연도: 2020년 이상만 표기
- Driver: `10.0°` / Wood: `3W(15.0°)` / Hybrid: `7H(31.0°)` / Putter: `34"` (항상 소숫점 1자리)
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
- 적용 스크립트: `gdo_refine.py`, `gpr_refine.py` (KOR은 Iron Set/Wedge 전용이라 해당 없음)
- `NUMBER_NORMALIZE`는 GDO·GPR 양쪽 모두 `U8/U9/8U/9U/8H/9H`까지 확장됨
- 회귀 커버: `tests/fixtures/GDO_Raw_20260801.xlsx` (Hybrid 34건) → `GDO-Hybrid` 케이스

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
- 입력: `tests/fixtures/` (git 추적) — GDO_Raw_20260604 / GolfPartner_Bookmarks_20260517 / 20260625_Golfzary.xls
- **규칙 변경 시 표준 절차**: ①`python tests/run_regression.py` 실패 확인 → ②diff 검토 → ③`--update-golden` → ④재실행 green 확인
- **정제 작업 완료 시마다 회귀 테스트 1회 실행**

### 출력 자동 검증 (`shared/common/validate.py`)
- 각 refine 스크립트 말미 자동 실행: 일본어 잔존/nan/단독 -flex/미처리 마커/TYPE/PRICE/SPEC 어미 점검
- 단독 실행: `python shared/common/validate.py <output.xlsx>`

### 기타
- `requirements.txt` 추가 (pandas/openpyxl/xlrd)
- `gdo_save_raw.py` → LEGACY 표기 (run_today.py로 대체)
