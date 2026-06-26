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
- **⚠️ Write 도구로 .py 수정 후** → bash 실행 전 null 바이트 제거 필수:
  ```bash
  python3 -c "p='파일경로'; open(p,'wb').write(open(p,'rb').read().replace(b'\x00',b''))"
  ```

### gdo_refine.py 데이터 품질 규칙 (v4.1 기준)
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
- SPEC 샤프트: `{샤프트모델명} {소재} shaft` (모델명 없으면 `{소재} shaft`)
  - 소재: FLEX에 Graphite 있으면 Graphite, 아니면 Steel
- **Wedge(간단형)**: PRODUCT NAME `{Brand} Wedge / {loft}.0°`, SPEC `{loft}.0 degrees, Men's right-handed`

### 정제 스크립트 실행
```bash
cd kor/scripts
# .xls 읽기 위해 xlrd 필요: pip install pandas openpyxl xlrd
python kor_refine.py "../input/20260625_Golfzary.xls" "../excel-results/KOR_Shopify_Ready_20260625.xlsx"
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
- Women + L flex → Flex 생략, `/ Women`만 표