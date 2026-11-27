# Golf Data GPR — Project Workthrough

> **목적**: GolfPartner.jp 즐겨찾기 상품 데이터를 수집 → Shopify CSV 형식으로 변환·정제
> **대상 사이트**: https://www.golfpartner.jp/shop/customer/bookmark.aspx
> **프로젝트 경로**: `04 scrapping_mapping/gpr/`
> **최종 업데이트**: 2026-05-17 (v4.0)

---

## 폴더 구조

```
04 scrapping_mapping/gpr/
├── excel-results/
│   ├── GolfPartner_Bookmarks_YYYYMMDD.xlsx   ← Step 1 수집 원본 (18컬럼)
│   └── GPR_Shopify_Ready_YYYYMMDD.xlsx       ← Step 2 정제 결과 (5컬럼)
│   (레퍼런스 DB 00 Trade_DB_2602.xlsx: 2026-11-27 미사용 분류 → _to_delete/trade_db/)
├── scripts/
│   ├── gpr_mapping.py                        ← 매핑 사전 (브랜드/타입/Flex/XXIO 모델)
│   └── gpr_refine.py                         ← 데이터 정제 메인 스크립트
└── workthrough/
    └── project-workthrough.md               ← 이 문서
```

---

## 전체 작업 흐름

```
[GolfPartner.jp 즐겨찾기 — 로그인 상태 Chrome]
        ↓  STEP A  Claude in Chrome MCP — 날짜 필터로 URL 목록 수집
        ↓  STEP B  Claude in Chrome MCP — 상품 상세 12개 필드 병렬 수집
        ↓  STEP C  Cowork — GolfPartner_Bookmarks_YYYYMMDD.xlsx 저장
        ↓  STEP D  Python — gpr_refine.py 실행
[GPR_Shopify_Ready_YYYYMMDD.xlsx]
```

---

## STEP A — 즐겨찾기 URL 목록 수집

### 사전 준비
- GolfPartner.jp에 **로그인된 Chrome 탭** 필요
- Cowork에서 **Claude in Chrome MCP** 연결 확인

### javascript_tool 실행 스크립트

```javascript
(async () => {
  const TARGET_DATE = '2026/04/21';  // ← 수집 날짜 변경
  const PS = 20;
  let allItems = [];

  for (let p = 1; p <= 10; p++) {
    const url = `/shop/customer/bookmark.aspx?p=${p}&ps=${PS}`;
    const buf = await fetch(url).then(r => r.arrayBuffer());
    const html = new TextDecoder('shift-jis').decode(buf);
    const doc = new DOMParser().parseFromString(html, 'text/html');

    const items = doc.querySelectorAll('.desc_');
    if (items.length === 0) break;

    let foundDate = false;
    items.forEach(item => {
      const dateEl = item.querySelector('.updt_');
      const dateText = dateEl ? dateEl.textContent.trim() : '';
      if (dateText.includes(TARGET_DATE)) {
        foundDate = true;
        const link = item.querySelector('a[href*="/shop/g/"]');
        const href = link ? link.getAttribute('href') : '';
        const fullUrl = href ? 'https://www.golfpartner.jp' + href : '';
        const nameEl = item.querySelector('.pdname_') || item.querySelector('h2') || link;
        const nameJp = nameEl ? nameEl.textContent.trim() : '';
        allItems.push({ nameJp, url: fullUrl, date: dateText });
      }
    });

    if (!foundDate && p > 1) break;
  }

  window._gprItems = allItems;
  return JSON.stringify({ count: allItems.length, items: allItems });
})()
```

**기술 포인트**:
- GolfPartner.jp는 **Shift-JIS** 인코딩 → `arrayBuffer()` + `TextDecoder('shift-jis')` 필수
- 페이지네이션 URL: `bookmark.aspx?p={페이지}&ps=20`
- `window._gprItems`에 저장 → STEP B에서 그대로 사용

---

## STEP B — 상품 상세 페이지 수집

### ⚠️ 핵심 주의사항 — shaft 필드 중복 매핑 문제

GolfPartner 상세 페이지에는 `シャフト` th가 **3번 등장**한다:
1. 첫 번째: **실제 샤프트명** (예: `TM1-213(フェアウェイ)`) ← 이것을 사용
2. 두 번째: 동일 샤프트명 (반복)
3. 세 번째: 상태 등급 알파벳 (`B`, `C` 등) ← 이것이 덮어써지지 않도록 **`seen` Set 사용**

### javascript_tool 실행 스크립트

```javascript
(async () => {
  const items = window._gprItems;
  const productUrls = items.map(i => i.url);
  const dateMap = {};
  items.forEach(i => { dateMap[i.url] = { nameJp: i.nameJp, date: i.date }; });

  const FIELD_MAP = {
    'シャフト': 'shaft',
    'メーカーフレックス': 'mfrFlex',
    'クラブ種別': 'clubType',
    '番手': 'number',
    '状態（総合ランク）ランクについて': 'condition',
    '補足コメント': 'suppComments',
    '発売時クラブセット組合せ内容': 'launchSet',
    '本商品クラブセット組合せ内容': 'productSet',
    '年式': 'modelYear',
    'ヘッドロフト角(°)': 'loftAngle',
    'シャフト長(インチ)': 'shaftLength',
  };

  const BATCH = 5;
  const results = [];

  for (let i = 0; i < productUrls.length; i += BATCH) {
    const batch = productUrls.slice(i, i + BATCH);
    const batchResults = await Promise.all(batch.map(async (url) => {
      try {
        const buf = await fetch(url).then(r => r.arrayBuffer());
        const html = new TextDecoder('shift-jis').decode(buf);
        const doc = new DOMParser().parseFromString(html, 'text/html');

        const data = { url, ...dateMap[url] };

        // 상품코드: 텍스트에서 추출
        const bodyText = doc.body.textContent;
        const codeMatch = bodyText.match(/商品コード[：:\s]*([0-9]{10,})/);
        data.productCode = codeMatch ? codeMatch[1] : url.match(/g(\d+)/)?.[1] || '';

        // ★ 첫 번째 매칭만 사용 (seen Set으로 중복 th 방지)
        const seen = new Set();
        doc.querySelectorAll('th').forEach(th => {
          const key = th.textContent.trim();
          if (FIELD_MAP[key] && !seen.has(key)) {
            seen.add(key);
            const td = th.nextElementSibling;
            data[FIELD_MAP[key]] = td ? td.textContent.trim() : '';
          }
        });

        // 영문 상품명 (h1)
        const h1El = doc.querySelector('h1');
        data.nameEn = h1El ? h1El.textContent.trim() : '';

        // 가격
        const priceAreaEl = doc.querySelector('.price_area_');
        if (priceAreaEl) {
          const priceMatch = priceAreaEl.textContent.match(/([0-9,]+)円/);
          data.priceJpy = priceMatch ? priceMatch[1].replace(/,/g, '') : '';
        } else {
          const priceEl = doc.querySelector('.price_');
          data.priceJpy = priceEl ? priceEl.textContent.replace(/[^\d]/g, '') : '';
        }

        return data;
      } catch(e) {
        return { url, error: e.message };
      }
    }));
    results.push(...batchResults);
  }

  window._gprDetails = results;
  return JSON.stringify({ count: results.length, sample: results[0] });
})()
```

---

## STEP C — Excel 저장

수집 결과를 Cowork에 드래그앤드롭으로 업로드하거나, JSON으로 브라우저 다운로드 후 업로드.

### 업로드 후 Python으로 Excel 생성

```python
# (Cowork 샌드박스에서 실행)
import json, unicodedata, re, openpyxl
from openpyxl.styles import PatternFill, Font
from openpyxl.utils import get_column_letter

with open('/path/to/gpr_data_YYYYMMDD.json', 'r', encoding='utf-8') as f:
    data = json.load(f)

def extract_shaft_from_h1(name_en, club_type_jp):
    """nameEn(h1 전체 텍스트)에서 실제 샤프트명 추출"""
    text = unicodedata.normalize('NFKC', name_en).strip()
    text = text.split('中古クラブを')[0].strip()
    ct = unicodedata.normalize('NFKC', club_type_jp).strip()
    if ct in text:
        idx = text.rfind(ct)
        shaft_part = text[idx + len(ct):].strip()
        if shaft_part:
            return shaft_part
    return None

# shaft 필드 교정 (단일 알파벳 A~E는 상태등급이므로 h1에서 재추출)
for item in data:
    shaft_raw = unicodedata.normalize('NFKC', item.get('shaft', '')).strip()
    if re.match(r'^[A-E]$', shaft_raw):
        new_shaft = extract_shaft_from_h1(item.get('nameEn', ''), item.get('clubType', ''))
        if new_shaft:
            item['shaft'] = new_shaft

# Excel 생성
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "GolfPartner Bookmarks"

headers = [
    "No.", "Product Name (English)", "Product Name (Japanese)", "Product URL",
    "Price (JPY)", "Update Date", "Product Code", "Shaft", "Manufacturer Flex",
    "Club Type", "Number", "Condition", "Supplementary Comments",
    "Club Set Combinations at Launch", "Contents of This Product Club Set",
    "Model Year", "Head Loft Angle (°)", "Shaft Length (inches)"
]
no_fill = PatternFill(fill_type=None)
ws.append(headers)
for cell in ws[1]:
    cell.font = Font(bold=True); cell.fill = no_fill

for i, item in enumerate(data, 1):
    row = [
        i, item.get('nameEn',''), item.get('nameJp',''), item.get('url',''),
        int(item['priceJpy']) if item.get('priceJpy','').isdigit() else '',
        item.get('date','').replace('更新日: ',''),
        item.get('productCode',''), item.get('shaft',''), item.get('mfrFlex',''),
        item.get('clubType',''), item.get('number',''), item.get('condition',''),
        item.get('suppComments',''), item.get('launchSet',''), item.get('productSet',''),
        item.get('modelYear',''), item.get('loftAngle',''), item.get('shaftLength',''),
    ]
    ws.append(row)
    for cell in ws[ws.max_row]:
        cell.fill = no_fill

col_widths = [5, 60, 40, 50, 12, 22, 16, 20, 16, 18, 8, 10, 20, 20, 20, 10, 16, 18]
for i, width in enumerate(col_widths, 1):
    ws.column_dimensions[get_column_letter(i)].width = width

out_path = "gpr/excel-results/GolfPartner_Bookmarks_YYYYMMDD.xlsx"
wb.save(out_path)
```

---

## STEP D — 정제 스크립트 실행

```bash
cd "C:\Users\redru\Desktop\01 Work_ai\04 scrapping_mapping\gpr\scripts"

python gpr_refine.py \
  "../excel-results/GolfPartner_Bookmarks_YYYYMMDD.xlsx" \
  "../excel-results/GPR_Shopify_Ready_YYYYMMDD.xlsx"
```

---

## 출력 형식 (Shopify 5컬럼)

| 컬럼 | 내용 | 예시 |
|------|------|------|
| PRODUCT CODE | GolfPartner 상품코드 | 2100411442166 |
| TYPE | Shopify 상품 유형 | Wood / Driver / Iron Set |
| PRODUCT NAME | 표준화 상품명 | TaylorMade Wood / RBZ STAGE 2 / 7W / R |
| SPECIFICATION | 상세 스펙 | TM1-213 shaft, 7 wood, 23.0 degrees, Regular-flex, Men's right-handed |
| PRICE | JPY 가격 | 9707 |

### PRODUCT NAME 규칙

```
{Brand} {Type} / {Model} / {Number(loft)} / [Lefty /] {Flex} [/ Women]
```

- 연도: 2020 이상만 표기 (예: `XXIO (2022)`)
- Driver: `10.0°` (항상 소숫점 1자리)
- Wood: `3W(15.0°)`, `5W(18.0°)` — 번수 + 각도 함께 표기
- Hybrid: `7H(31.0°)`, `3H(19.0°)` — 번수 + 각도 함께 표기 (U7→7H 자동 변환)
- Single Iron (단품): `#6 Iron` — 번호만, 로프트 미표기 (2026-11-27 변경, 이전: `#6(26.5°)`)
- Wedge: `SW(58-12.0°)`, `AW(54-14.0°)` — 번호 + 각도
- Iron Set: 번수 표기 없음 (SPEC에 세트구성 표시)
- Putter: `Brand Putter / Model / 34"` — **PT, インチ 사용 금지**, flex 표시 없음
  - 형식: `{Brand} Putter / {Model명(영문)} / {길이}"` (예: `TaylorMade Putter / Spider FCG BLACK/WHITE Small Slant / 34"`)
  - 길이는 `shaft_length` 필드 우선, 없으면 number 필드에서 인치 값 추출
- Women + L flex → Flex 생략, `/ Women`만 표기
- Lefty: `/ Lefty`를 Flex 앞에 삽입

### SPECIFICATION 규칙

```
{Shaft} shaft, [{length}",] [{N wood|N hybrid,}] [{degrees} degrees,] {flex-full} [, {set-contents}], {gender}'s {hand}-handed
```

- Length: **Putter 타입만** 표시 (다른 클럽 종류 생략)
- degrees: 항상 소숫점 1자리
- **Putter: flex(`-flex`) 및 degrees 표시 금지** (해당 필드 완전 생략)
- Wood/Hybrid 번수: degrees 앞에 삽입 (`5 wood`, `7 hybrid`)
- 세트구성: 전각 → 반각 변환 (`７Ｉ，８Ｉ` → `7I, 8I`), 세트구성 내 일본어(ウェッジ→W, パター→PT) 번역
- shaft 없음: `Pure stock shaft` / 리샤프트·순정특주: `Custom shaft`
- Putter: SPEC **첫 번째**에 모델명(영문) 삽입

**출력 예시:**

```
Driver:   Air Speeder shaft, 10.5 degrees, Stiff-flex, Men's right-handed
Wood:     TM1-213 shaft, 3 wood, 15.0 degrees, Regular-flex, Men's right-handed
Hybrid:   XXIO MP1200L shaft, 7 hybrid, 31.0 degrees, Ladies-flex, Women's right-handed
Iron Set: Dynamic Gold shaft, Stiff-flex, Men's right-handed, 5pcs, #5-#9
Putter:   Spider FCG BLACK/WHITE Small Slant, Steel shaft, 34.0", Men's right-handed
Putter:   SCOTTY CAMERON select NEWPORT M1 MALLET, Steel shaft, 34.0", Men's right-handed
```

---

## 매핑 규칙 요약 (gpr_mapping.py)

### 브랜드 매핑 주요 규칙

| 일본어 | 영문 | 비고 |
|--------|------|------|
| ダンロップ + XXIO | XXIO | ダンロップ = Dunlop → XXIO 브랜드 |
| ダンロップ + SRIXON | SRIXON | SRIXON 우선 감지 (최우선 체크) |
| 本間ゴルフ | HONMA | |
| テーラーメイド | TaylorMade | |
| キャロウェイ | Callaway | |
| ナイキ | Nike | |
| マジェスティゴルフ | Majesty | |

### XXIO 모델명 결정 우선순위

```
1순위: 샤프트명 기반 (MP 패턴)
   MP1400* → XXIO 14  /  MP1300* → XXIO 13  /  MP1200* → XXIO 12
   MP1100* → XXIO 11  /  MP1000* → XXIO 10  /  MP900* → XXIO 9
   MP800*  → XXIO 8   /  MP700*  → XXIO 7   /  MP600* → XXIO 6
   MP500*  → XXIO 5   /  MP400*  → XXIO 4   ← v3.2에서 MP400 추가

2순위: 일본어 상품명에서 연도 추출 (2020 이상)
   '（2024）' 패턴 → XXIO (2024)
```

> ⚠️ **전각 샤프트명 주의**: GolfPartner 샤프트 데이터는 전각 일본어 문자로 수집됨  
> 예: `ＸＸＩＯ　ＭＰ４００Ｌ` (전각) → NFKC 정규화 후 `XXIO MP400L` (반각)  
> `get_xxio_model_from_shaft()`는 `unicodedata.normalize('NFKC', ...)` 적용 → **gpr_mapping.py 수정 시 이 로직 반드시 유지**

### shaft 정제 규칙 (clean_shaft_name)

| 입력 | 출력 |
|------|------|
| `TM1-213(フェアウェイ)` | `TM1-213` |
| `XXIO MP1100L(DR)` | `XXIO MP1100L` |
| `純正特注シャフト` / `リシャフト` | `Custom shaft` |
| 샤프트명 없음 / 빈 값 | `Pure stock shaft` |
| `スチール（ブラック）` | `Steel` |
| `スチール` | `Steel` |
| `カーボン` / `グラファイト` | `Carbon` / `Graphite` |
| `オリジナル` | `Original` |

### Putter 모델명 일본어 번역 규칙 (PUTTER_JP_MAP — gpr_mapping.py)

Putter의 `get_model()` 결과에는 `translate_putter_jp()`가 추가로 적용된다.

| 일본어 | 영문 |
|--------|------|
| スモールスラント | Small Slant |
| ラージスラント | Large Slant |
| クランクネック | Crank Neck |
| シングルベンド | Single Bend |
| ダブルベンド | Double Bend |
| センターシャフト | Center Shaft |
| フローネック | Flow Neck |
| ミッドベンド | Mid Bend |
| ショートスラント | Short Slant |
| スチール | Steel |
| プラチナム | PLATINUM |
| ツアー | Tour |
| セレクト | select |
| ニューポート | NEWPORT |
| マレット | MALLET |

> ⚠️ **Putter 수정 시 체크리스트**  
> 1. PRODUCT NAME: `Brand Putter / Model / 34"` — PT·インチ·flex 없음  
> 2. SPECIFICATION: flex(-flex) 없음, degrees 없음, 모델명 맨 앞에 삽입  
> 3. 새로운 일본어 형태·부품명 발견 시 → `PUTTER_JP_MAP`에 추가

### Flex 매핑

| 원본 | PRODUCT NAME | SPECIFICATION |
|------|-------------|---------------|
| S / Ｓ | S | Stiff-flex |
| R / Ｒ | R | Regular-flex |
| L / Ｌ | L (Women시 생략) | Ladies-flex |
| A / Ａ | A | Senior-flex |
| SR / ＳＲ | R(S) | Stiff-Regular |
| X / Ｘ | X | Extra-Stiff-flex |
| S200 / S300 / S400 | S | Stiff-flex |
| R200 / R300 / R400 | R | Regular-flex |
| X100 / X200 | X | Extra-Stiff-flex |
| Other / その他 | R | Regular-flex |

---

## 알려진 이슈 및 해결책

| 이슈 | 원인 | 해결책 |
|------|------|--------|
| shaft가 `B`/`C` 등 단일 알파벳으로 수집 | 상세 페이지에 `シャフト` th가 3번 등장, 마지막 값(상태등급)이 덮어씀 | STEP B 스크립트에서 `seen` Set 사용, 첫 번째 매칭만 취득 |
| TYPE이 일본어로 출력 (`フェアウェイウッド`) | CLUB_TYPE_MAP에 일본어 키 미등록 | gpr_mapping.py에 일본어 키 추가 완료 |
| SRIXON이 XXIO로 매핑 | `ダンロップ SRIXON` 표기 시 ダンロップ 브랜드로 먼저 매칭 | get_brand()에서 SRIXON 최우선 체크 추가 |
| PRODUCT NAME 모델명에 h1 전체 텍스트 | get_model()이 name_en(h1 전체)을 사용 | name_jp 기반 추출로 변경 |
| 일본어 깨짐 | fetch 기본 UTF-8 디코딩 | `arrayBuffer()` + `TextDecoder('shift-jis')` |
| 마운트 폴더 파일 저장 실패 (새 파일) | Cowork 마운트 폴더에서 신규 .xlsx 생성 시 간헐적 차단 | gpr_refine.py를 outputs 임시 폴더에 먼저 저장 후, bash cp로 마운트 폴더에 복사; 동일 파일명이 이미 존재(하드링크 잔여)하면 다른 이름(예: `_new`)으로 생성하고 탐색기에서 수동 이름 변경 |
| XXIO MP400 상품이 `XXIO`로 표시 (숫자 없음) | `XXIO_SHAFT_MODEL_MAP`에 `mp400` 미등록 + 전각 샤프트명 정규화 누락 | gpr_mapping.py에 `('mp400', 'XXIO 4')` 추가, `get_xxio_model_from_shaft()`에 NFKC 정규화 적용 (v3.2 완료) |
| Claude in Chrome 브라우저 다운로드 파일이 bash에서 접근 불가 | MCP javascript_tool의 `a.click()` 방식은 샌드박스 외부 Downloads 폴더에 저장됨 → bash 접근 불가 | shaft_map만 추출해 JS 결과값에서 직접 읽는 방식 사용. 방법: `JSON.stringify(shaftMap).slice(0, 2500)` → `slice(2500)` 두 번에 나눠 출력 후 Python에 직접 임베드 |
| Edit 도구로 gpr_mapping.py 수정 시 null 바이트 삽입 | Cowork Edit 도구가 간헐적으로 null byte(`\x00`)를 파일에 삽입 → SyntaxError | **gpr_mapping.py 수정 시에는 반드시 bash heredoc 방식 사용**: `cat > file.py << 'PYEOF' ... PYEOF` |
| `__pycache__` stale .pyc 파일로 코드 변경이 반영 안 됨 | bash 샌드박스에서 `__pycache__` 삭제 불가(Operation not permitted), 구 .pyc 캐시 우선 로드 | `importlib.util.spec_from_file_location()`으로 `.py` 파일 직접 로드하거나, 새 Python 프로세스(heredoc)로 실행하여 캐시 우회 |
| Python 스크립트 파일이 부분 저장(truncation)으로 SyntaxError 발생 | bash heredoc + Python 스크립트로 파일 내용 교체 시, write 도중 파일이 중간에 잘릴 수 있음 | 파일 전체를 `cat > file.py << 'PYEOF'` 로 재작성한 후, `python3 -B -c "import gpr_refine; print('문법 OK')"` 로 반드시 문법 검증 수행 |
| Putter PRODUCT NAME에 일본어 잔여(スモールスラント 등) | PUTTER_JP_MAP 번역 사전 미적용, get_model()에서 Putter 전용 번역 함수(translate_putter_jp) 미호출 | gpr_mapping.py에 PUTTER_JP_MAP 추가, gpr_refine.py의 get_model()에 `if type_en_check == 'Putter': model = translate_putter_jp(model)` 추가 |
| Putter PRODUCT NAME에 `PT`, `インチ` 잔여 | Putter number field 처리 로직 미분리, 길이 추출 로직 없음 | get_number_field()에 Putter 분기 추가 (shaft_length 필드 우선 사용 → 34" 형식 반환); 모델명에서 인치 표기 제거 |
| Putter SPECIFICATION에 `-flex`, `degrees` 표시 | flex·degrees 생략 조건에 Putter 미포함 | build_specification()에서 flex 추가 조건 `if club_type != 'Putter'`, degrees 조건 `if club_type not in ('Iron Set', 'Putter')` 추가 |
| 세트구성 내 일본어(ウェッジ) 잔여 | parse_set_contents_gpr()에 세트 아이템 일본어 번역 미적용 | 함수 내 `pset_str.replace('ウェッジ', 'W')` 등 번역 추가 |
| 나카텐(・) 모델명에 잔여 | 전각 중점 문자 미처리 | get_model()에 `model.replace('・', '.')` 추가 |

---

## 반복 업무 수행 절차 (표준 SOP)

### Cowork에서 요청할 때

```
"GolfPartner 즐겨찾기에서 YYYY/MM/DD 날짜 데이터를 수집하고 정제해줘"
```

Claude가 수행할 작업:
1. GolfPartner.jp 즐겨찾기 탭 확인 (로그인 상태)
2. **STEP A** — javascript_tool로 TARGET_DATE 변경 후 URL 목록 수집
3. **STEP B** — javascript_tool로 상세 페이지 5개씩 병렬 수집
4. 브라우저 다운로드 또는 Cowork 업로드로 JSON 전달
5. **STEP C** — Python으로 `GolfPartner_Bookmarks_YYYYMMDD.xlsx` 생성
6. **STEP D** — `gpr_refine.py` 실행 → `GPR_Shopify_Ready_YYYYMMDD.xlsx` 생성

---

## 브라우저→bash 데이터 전달 방식 (shaft_map 추출)

브라우저 다운로드가 bash에서 접근 불가한 경우, 소량 데이터(shaft_map)는 JS 결과값에서 직접 추출한다.

```javascript
// 1단계: shaftMap 추출 (product_code → shaft)
const shaftMap = {};
window._gprDetails.forEach(d => {
  if (d.productCode && d.shaft) shaftMap[d.productCode] = d.shaft;
});
JSON.stringify(shaftMap).slice(0, 2500)  // 앞 절반 출력
```

```javascript
// 2단계: 뒷부분 출력
JSON.stringify(window._gprDetails.reduce((m,d) => {
  if(d.productCode && d.shaft) m[d.productCode]=d.shaft; return m;
}, {})).slice(2500)
```

두 결과를 합쳐 Python dict에 직접 임베드:
```python
shaft_map = {**dict_from_first_half, **dict_from_second_half}
```

---

## 버전 이력

| 버전 | 날짜 | 변경 내용 |
|------|------|-----------|
| v1.0 | 2026-03-22 | 초기 생성 |
| v2.0 | 2026-03-22 | 매핑 규칙 대규모 업그레이드 (Lefty, Women, Putter, Wood/Hybrid 번수) |
| v3.0 | 2026-04-21 | **shaft 중복 매핑 버그 수정** (seen Set), 일본어 TYPE 변환 추가, SRIXON 브랜드 처리, 샤프트명 정제 강화, 세트구성 전각→반각, 미등록 브랜드(Nike/Majesty) 추가 |
| v3.1 | 2026-04-26 | **gpr_mapping.py**: FLEX_SHORT_MAP에 S200/S300/R200/R300/X100/X200 추가, NUMBER_NORMALIZE에 전각 문자(１Ｗ→1W 등) 추가; **gpr_refine.py**: Wood `7W(23.0°)` 형식, Driver 로프트만 표시, Iron Set NAME `6pcs`만, Iron Set SPEC `6pcs(7I,8I...)` 전체 구성 반영, SPEC 순서 수정, Iron Set SPEC degrees 삭제, XXIO 모델명 fallback 수정, Women's right-handed 마지막 고정; 폴더명 경로 일괄 정정(`shopify-mapping` → `04 scrapping_mapping`); `GolfPartner_Bookmarks_20260421.xlsx` → `GPR_Shopify_Ready_20260421_new.xlsx` 정제 완료 (46개 상품) |
| v3.2 | 2026-05-17 | **gpr_mapping.py**: `XXIO_SHAFT_MODEL_MAP`에 `('mp400', 'XXIO 4')` 추가, `get_xxio_model_from_shaft()`에 NFKC 정규화 적용 (전각 샤프트명 처리); **project-workthrough.md**: 브라우저→bash shaft_map 전달 방법, Edit 도구 null byte 위험 경고, `__pycache__` 캐시 우회 방법, XXIO MP400 이슈 해결 문서화; `GolfPartner_Bookmarks_20260517.xlsx` → `GPR_Shopify_Ready_20260517.xlsx` 정제 완료 (85개 상품) |
| v4.0 | 2026-05-17 | **Putter 처리 전면 수정**: ① `gpr_mapping.py`에 `PUTTER_JP_MAP` 추가 (スモールスラント→Small Slant, クランクネック→Crank Neck, スチール→Steel 등 18개 항목); ② `gpr_refine.py`에 `translate_putter_jp()` 함수 추가, `get_model()`에 Putter 전용 일본어 번역 적용, `get_number_field()`에 Putter 길이(shaft_length→34") 추출 로직 추가, `build_product_name()`에서 Putter flex 표시 제거, `build_specification()`에서 Putter flex·degrees 생략; ③ `clean_shaft_name()`에 スチール→Steel 등 소재명 번역, オリジナル→Original 추가; ④ `parse_set_contents_gpr()`에 세트구성 내 ウェッジ→W 번역; ⑤ `get_model()`에 나카텐(・)→점(.) 변환; 일본어 잔여 0건 달성 |

---

## 2026-07-18 규칙 변경 (v5.0 공통화)

- **빈 flex `-flex` 버그 수정**: 미상 flex → NAME `/ ??`, SPEC `??-flex` (`shared/common/flex.py resolve_flex_short`)
- **Wedge flex**: 있으면 반영, 미상 → 미표기 / **Putter**: flex 미표기 + 可変 → `Adjustable`/`Adjustable length` (GDO와 통일)
- **세트구성 표준화**: `8pcs(5I, 6I, ...)` → `8pcs(#5,6,7,8,9,PW,AW,SW)` (`shared/common/set_contents.py`)
- **브랜드**: `shared/common/brand.py`로 단일화 — Wilson 표기변형(ウイルソン)/PXG 등 GDO 슈퍼셋 반영, get_brand 부분매칭 지원
- **모델명 추출 순서 수정**: 레프티/클럽종별 제거 후 끝자리 번수 제거 (`F-HT 7W` 잔존 버그 해결), XXIO 판별불가 시 브랜드 중복 방지
- **출력 검증**: `shared/common/validate.py`가 gpr_refine 말미 자동 실행
- 정제 후 `python tests/run_regression.py` 1회 실행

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

### GPR 적용 지점
- `gpr_mapping.CLUB_TYPE_MAP`: `アイアン` → `Single Iron`, 영문 키 `Iron` 추가
- `gpr_refine.resolve_type_en()`: 유틸리티 아이언 → Single Iron, 웨지 라벨 → Wedge 승격을 한 곳에서 처리 (`build_product_name` / `build_specification` / `process_file` 공용)
- `get_club_number_label()`이 Single Iron일 때 `#7 Single Iron` 반환
- 회귀 케이스: `GPR-SingleIron` (`tests/fixtures/GolfPartner_SingleIron_20261127.xlsx`)
