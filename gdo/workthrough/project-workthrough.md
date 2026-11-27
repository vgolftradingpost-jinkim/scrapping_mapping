# Golf Data GDO — Project Workthrough

> **목적**: GolfDigest Online(GDO) 즐겨찾기 상품 데이터를 수집 → Shopify CSV 형식으로 변환·정제
> **대상 사이트**: https://shop.golfdigest.co.jp/gdogolfshop/favorite/CFaViewFavorite.jsp
> **프로젝트 경로**: `C:\Users\redru\Desktop\01 Work_ai\04 scrapping_mapping\gdo\`
> **시작일**: 2026-03-23
> **최종 업데이트**: 2026-05-17 (v4.2)
> **참고 프로젝트**: golf-data-gpr (매핑 기준 및 Shopify 포맷 동일)

---

## 폴더 구조

```
04 scrapping_mapping/gdo/
├── excel-results/
│   ├── GDO_Raw_YYYYMMDD.xlsx          ← Step 1~2 수집 원본 (17컬럼)
│   └── GDO_Shopify_Ready_YYYYMMDD.xlsx ← Step 3 정제 결과 (5컬럼)
├── input/                             ← 레퍼런스 DB (필요시)
├── scripts/
│   ├── gdo_mapping.py                 ← 매핑 사전 (버전 관리 대상) ⚠️ bash heredoc으로만 수정
│   ├── gdo_refine.py                  ← 데이터 정제 메인 스크립트
│   ├── gdo_save_raw.py                ← 수집 데이터 내장 → 원본 Excel 저장
│   └── run_today.py                   ← uploads JSON → Raw Excel 생성
└── workthrough/
    └── project-workthrough.md        ← 이 문서
```

---

## 전체 작업 흐름

```
[GDO 즐겨찾기 페이지 로그인 상태 + Claude in Chrome 연결]
        ↓  (Step 1) Claude in Chrome — STEP A: 즐겨찾기 목록 1~N페이지 fetch 수집
        ↓  (Step 2) Claude in Chrome — STEP B: 상품 상세 페이지 수집 (5개씩 병렬)
        ↓  (Step 3) Claude in Chrome — 병합 데이터 JSON으로 다운로드
        ↓  (Step 4) JSON 파일을 Cowork에 업로드
        ↓  (Step 5) run_today.py 실행 → GDO_Raw_YYYYMMDD.xlsx
        ↓  (Step 6) gdo_refine.py 실행 → GDO_Shopify_Ready_YYYYMMDD.xlsx
[정제 결과 Excel: GDO_Shopify_Ready_YYYYMMDD.xlsx]
        ↓  (Step 7, 미완) Shopify 업로드
[Shopify 상품 등록 완료]
```

---

## GPR 프로젝트와의 차이점

| 항목 | GolfPartner (GPR) | GolfDigest Online (GDO) |
|------|-------------------|------------------------|
| 인코딩 | Shift-JIS (arrayBuffer 필요) | UTF-8 (일반 fetch 가능) |
| 페이지네이션 파라미터 | `?p={n}&ps=20` | `?SORT=01&p={n}` |
| 상품 URL 패턴 | `/shop/g/g{ID}/` | `CSfGoodsPage_001.jsp?GOODS_NO={ID}` |
| 날짜 필드 | 즐겨찾기 업데이트 날짜 (목록 표시) | 販売開始日 (상세 페이지) |
| 클럽 종류 | 상세 페이지 필드 (`クラブ種別`) | 상품명에 포함 (파싱 필요) |
| 좌우 구분 | 상세 페이지 없음 (상품명으로 추정) | 상세 페이지 `左右` 필드 |
| Product Code | `商品コード` | `商品管理コード` |
| Set Contents | `本商品クラブセット組合せ内容` | `セット内容` |
| 스펙 위치 | 목록 페이지에 없음 (상세 필요) | 목록 페이지에 일부 표시 |

---

## Step 1 — GDO 즐겨찾기 목록 수집 (Claude in Chrome)

### 1-1. 사전 준비
- GDO(`shop.golfdigest.co.jp`)에 **로그인된 상태**의 Chrome 탭
- Cowork에서 **Claude in Chrome** 연결 확인

### 1-2. Claude에게 요청
> "GDO 즐겨찾기 데이터를 수집해줘"

Claude가 아래 STEP A → B → C를 순서대로 자동 실행함.

---

### STEP A — 즐겨찾기 목록 1~N페이지 수집

> ⚠️ **페이지 수는 고정값 아님**: 총 건수 확인 후 `ceil(건수/20)` 으로 동적 계산

총 건수 확인:
```javascript
document.body.innerText.match(/(\d+)\s*件/g)
// 예: 186건 → ceil(186/20) = 10페이지
```

목록 수집 스크립트 (`p <= 계산된 페이지수`로 수정 후 실행):
```javascript
window._gdo_items = null;
window._gdo_done = false;
window._gdo_log = [];

(async () => {
  const BASE = 'https://shop.golfdigest.co.jp/gdogolfshop/favorite/CFaViewFavorite.jsp?SORT=01&p=';
  const allItems = [];

  for (let p = 1; p <= 10; p++) {  // ← 페이지 수 동적 수정
    try {
      const res = await fetch(BASE + p, {credentials: 'include'});
      const html = await res.text();
      const doc = new DOMParser().parseFromString(html, 'text/html');
      const items = doc.querySelectorAll('.favorite-item');
      window._gdo_log.push(`page${p}: ${items.length}개`);
      if (items.length === 0) break;

      items.forEach(item => {
        const link = item.querySelector('a[href*="CSfGoodsPage_001"]');
        const productUrl = link ? link.href : '';
        const goodsNo = productUrl.match(/GOODS_NO=(\d+)/)?.[1] || '';
        const makerItem = item.querySelector('.maker-item');
        const nameText = makerItem ? makerItem.textContent.trim().replace(/\s+/g,' ') : '';
        const brandEl = makerItem ? makerItem.querySelector('strong') : null;
        const brand = brandEl ? brandEl.textContent.trim() : '';
        const specEl = item.querySelector('.spec');
        const specText = specEl ? specEl.textContent.trim().replace(/\s+/g, ' ') : '';

        allItems.push({
          no: allItems.length + 1, goodsNo, productUrl,
          brand_jp: brand, name_jp: nameText,
          shaft:  specText.match(/シャフト[：:](.+?)(?=\s*番手|\s*ロフト|\s*フレックス|\s*長さ|$)/)?.[1]?.trim() || '',
          number: specText.match(/番手[：:](\S+)/)?.[1] || '',
          loft:   specText.match(/ロフト[：:](\S+)/)?.[1] || '',
          flex:   specText.match(/フレックス[：:](\S+)/)?.[1] || '',
          length: specText.match(/長さ[：:](\S+)/)?.[1] || '',
          price_jpy: (item.querySelector('.price')?.textContent.replace(/[^\d]/g,'')) || '',
        });
      });
      await new Promise(r => setTimeout(r, 600));
    } catch(e) {
      window._gdo_log.push(`page${p} ERROR: ${e.message}`);
    }
  }
  window._gdo_items = allItems;
  window._gdo_done = true;
})();
```

완료 확인 (약 5초 후):
```javascript
JSON.stringify({done: window._gdo_done, count: window._gdo_items?.length, log: window._gdo_log})
```

---

### ⚠️ STEP B 수집 후 필수: 교차검증 (2026-06-04 추가)

> **배경**: 2026-06-04 점검에서 0602 산출물의 **절반(35/69)이 즐겨찾기에 실제로 없는 상품의 商品管理コード**로 채워진 사실 발견. 원인은 STEP A에서 GoodsNo가 옆 상품 것과 어긋나게 추출되어, 그 잘못된 GoodsNo로 상세를 조회 → 엉뚱한 상품 코드 수집. GoodsNo는 GDO에서 영구 식별자가 아니며 재할당될 수 있어, 사후 재조회로는 검증 불가. **수집 직후 즉시 교차검증해야 함.**

STEP B 완료 후 아래를 실행해 **목록 상품명 ↔ 상세 페이지 모델 토큰 교집합**을 검사한다. 실패 0건이어야 다음 단계 진행:
```javascript
(async () => {
  const tokenize = s => new Set((s.toUpperCase().match(/[A-Z0-9#]{2,}/g)||[]));
  let pass=0, fail=[];
  const items = window._gdo_items;
  for (let i=0;i<items.length;i+=5){
    const batch=items.slice(i,i+5);
    const res=await Promise.all(batch.map(async it=>{
      const r=await fetch(it.productUrl,{credentials:'include'});
      const dd=new DOMParser().parseFromString(await r.text(),'text/html');
      const detailText=(dd.title||'')+' '+(dd.querySelector('h1,h2')?.textContent||'');
      const lt=tokenize(it.name_jp), dt=tokenize(detailText);
      const common=[...lt].filter(x=>dt.has(x));
      return {ok:common.length>=1, goodsNo:it.goodsNo, list:it.name_jp.slice(0,30)};
    }));
    res.forEach(x=>{ x.ok?pass++:fail.push(x); });
    await new Promise(r=>setTimeout(r,300));
  }
  return JSON.stringify({total:items.length, pass, fail:fail.length, failList:fail.slice(0,10)},null,1);
})();
```
→ `fail > 0`이면 해당 GoodsNo 구간을 STEP A부터 재수집. (정상 시 0604처럼 `pass=69, fail=0`)

---

### STEP B — 상품 상세 페이지 수집 (5개씩 병렬)

```javascript
window._gdo_details = null;
window._gdo_det_done = false;
window._gdo_det_log = [];

(async () => {
  const items = window._gdo_items;
  const details = [];
  const BATCH = 5;

  for (let i = 0; i < items.length; i += BATCH) {
    const batch = items.slice(i, i + BATCH);
    const batchResults = await Promise.all(batch.map(async (item) => {
      try {
        const res = await fetch(item.productUrl, {credentials: 'include'});
        const html = await res.text();
        const doc = new DOMParser().parseFromString(html, 'text/html');
        const kv = {};
        doc.querySelectorAll('th').forEach(th => {
          const td = th.nextElementSibling;
          if (td) kv[th.textContent.trim()] = td.textContent.trim().replace(/\s+/g,' ');
        });
        return {
          goodsNo:      item.goodsNo,
          mgmt_code:    kv['商品管理コード'] || '',
          reg_date:     kv['販売開始日']     || '',
          left_right:   kv['左右']           || '',
          rank:         kv['ランク']          || '',
          set_contents: kv['セット内容']  || kv['付属品'] || '',
          head_cover:   kv['ヘッドカバー']  || '',
          shaftDetail:  kv['シャフト']       || '',
          flexDetail:   kv['フレックス']     || '',
          loftDetail:   kv['ロフト']         || '',
          lengthDetail: kv['長さ']           || '',
          numberDetail: kv['番手']           || '',
        };
      } catch(e) {
        return {goodsNo: item.goodsNo, mgmt_code:'', reg_date:'', left_right:'',
                rank:'', set_contents:'', head_cover:'', shaftDetail:'',
                flexDetail:'', loftDetail:'', lengthDetail:'', numberDetail:''};
      }
    }));
    details.push(...batchResults);
    window._gdo_det_log.push(`${i+BATCH}/${items.length} 완료`);
    await new Promise(r => setTimeout(r, 500));
  }
  window._gdo_details = details;
  window._gdo_det_done = true;
})();
```

완료 확인:
```javascript
JSON.stringify({done: window._gdo_det_done, count: window._gdo_details?.length, last: window._gdo_det_log.slice(-2)})
```

---

### STEP C — 데이터 병합 후 JSON 파일 다운로드

```javascript
const items = window._gdo_items;
const details = window._gdo_details;
const detMap = {};
details.forEach(d => { detMap[d.goodsNo] = d; });

const rawData = items.map(item => {
  const det = detMap[item.goodsNo] || {};
  return [
    item.no, item.goodsNo, item.productUrl,
    item.brand_jp, item.name_jp, item.shaft,
    item.number, item.loft, item.flex, item.length, item.price_jpy,
    det.mgmt_code||'', det.reg_date||'', det.left_right||'',
    det.rank||'', det.set_contents||'', det.head_cover||'',
  ];
});
window._gdo_raw = rawData;

const blob = new Blob([JSON.stringify(rawData)], {type: 'application/json'});
const url = URL.createObjectURL(blob);
const a = document.createElement('a');
a.href = url; a.download = 'gdo_raw_data.json'; a.click();
URL.revokeObjectURL(url);
```

→ `C:\Users\redru\Downloads\gdo_raw_data.json` 에 저장됨

---

### STEP C-alt — 소량(≈20건 이하) 직접 회수 경로 (v4.7, 2026-08-20)

다운로드/채팅 업로드 없이 처리하는 경로. 16건 수집(20260820)에서 검증 완료.

1) 병합 배열만 메모리에 생성 (다운로드 코드 생략)
```javascript
const items=window._gdo_items, details=window._gdo_details;
const detMap={}; details.forEach(d=>{detMap[d.goodsNo]=d;});
window._gdo_raw = items.map(item=>{ const det=detMap[item.goodsNo]||{}; return [item.no,item.goodsNo,'',item.brand_jp,item.name_jp,item.shaft,item.number,item.loft,item.flex,item.length,item.price_jpy,det.mgmt_code||'',det.reg_date||'',det.left_right||'',det.rank||'',det.set_contents||'',det.head_cover||'']; });
window._gdo_raw.length
```
2) `javascript_tool`로 4건씩 회수: `JSON.stringify(window._gdo_raw.slice(0,4))` … `slice(12,16)`
   - **productUrl은 빈 문자열로 두고** 회수 (쿼리스트링 포함 반환값은 `[BLOCKED: Cookie/query string data]` 위험)
   - 파이썬 측에서 `https://shop.golfdigest.co.jp/used/disp/CSfGoodsPage_001.jsp?GOODS_NO={goodsNo}` 로 복원
3) 회수 데이터를 `gdo/excel-results/gdo_raw_data.json`에 저장 (`device_bash` heredoc)
4) 로컬(`device_bash`)에서 그대로 실행 — 결과가 `excel-results/`에 바로 생성됨
```bash
cd gdo/scripts && GDO_DATE=20260820 python3 run_today.py
python3 gdo_refine.py "../excel-results/GDO_Raw_20260820.xlsx" "../excel-results/GDO_Shopify_Ready_20260820.xlsx"
cd ../.. && python3 tests/run_regression.py
```

> ⚠️ **페이지네이션 중복**: 마지막 페이지 이후의 `?p=N+1` 요청이 **같은 목록을 재반환**함 (16건 사이트에서 p=2가 동일 16건 반환). STEP A 후 `goodsNo` 기준 중복 제거 필수.

---

## Step 2 — JSON 업로드 → Raw Excel 생성

**`gdo_raw_data.json`을 Cowork 채팅창에 드래그앤드롭 업로드** (필수)
→ Downloads 폴더는 bash에서 접근 불가. 반드시 채팅창에 직접 업로드할 것.

```bash
cd gdo/scripts && python3 run_today.py
# → excel-results/GDO_Raw_YYYYMMDD.xlsx 생성
```

---

## Step 3 — 데이터 정제

```bash
cd gdo/scripts
python3 gdo_refine.py "../excel-results/GDO_Raw_YYYYMMDD.xlsx" "../excel-results/GDO_Shopify_Ready_YYYYMMDD.xlsx"
```

> ⚠️ bash Python 불안정 시 → Agent 서브태스크로 별도 환경에서 실행

---

## 출력 형식 (Shopify 5컬럼)

| 컬럼 | 내용 | 예시 |
|------|------|------|
| PRODUCT CODE | 商品管理コード | 2010704535973 |
| TYPE | 클럽 종류 | Putter / Driver / Wood / Hybrid / Iron Set / Iron / Wedge / Shaft |
| PRODUCT NAME | 표준화 상품명 | PING Wood / G430 MAX / 3W(15.0°) / R(S) |
| SPECIFICATION | 상세 스펙 | ALTA J CB BLACK shaft, Regular-flex, 3 wood, 15.0 degrees, Men's right-handed |
| PRICE | JPY 가격 | 32980 |

---

## PRODUCT NAME 생성 규칙

```
{Brand} {Type} / {Model} / {Number(loft)} / [Lefty /] {Flex} [/ Women]
```

**모델명 추출 규칙:**
- 브랜드명 제거: 단일 단어(`TaylorMade`) 및 다단어(`Scotty Cameron`) 모두 제거
- 연도 표기: **2020년 이상**만 포함, 이하 삭제
- 일본어 잔여문자: `translate_jp_words()` → 영어 번역 후 제거
- 영문 중복 토큰 제거: `deduplicate_model()` → 연속/비연속 중복 모두 제거

**클럽별 Number/Loft 표현 (항상 소숫점 1자리):**
- Driver: `10.0°`
- Wood: `3W(15.0°)`
- Hybrid: `7H(31.0°)` (U7→7H 자동 변환)
- Wedge: `SW(58.0°)`
- Iron Set: `5pcs`
- Single Iron (단품): `#6 Iron` — 로프트 미표기 (2026-11-27 변경, 이전: `#6(26.5°)`)
- Putter: `34"` (길이)

**Flex 표기:**
- Women + L flex → Flex 생략, `/ Women`만 표기
- SR → R(S), S200/S300/S400 → S, X100/X200 → X
- 判別不能 → `??`

**Lefty:** `左用` / `レフティ` 감지 → `/ Lefty`를 Flex 앞에 삽입

---

## SPECIFICATION 생성 규칙

```
[{Model,}] {Shaft} shaft, {flex-full}, [{length}",] [{N wood/hybrid,}] [{degrees} degrees,] [{set-contents,}] {gender}'s {hand}-handed
```

| 항목 | 규칙 |
|------|------|
| Putter 모델명 | SPECIFICATION **첫 번째**에 삽입 |
| Shaft/Flex | nan/None 값이면 항목 자체 생략 |
| Length | **Putter 타입만** 표시 |
| Set Contents | `6pcs(#5,6,7,8,9,PW)` 형식 (괄호+쉼표) |
| Degrees | 항상 소숫점 1자리, nan이면 생략 |
| 성별 기본값 | `Men's` / 손잡이 기본값 `right-handed` |

**출력 예시:**
```
Iron Set: Dynamic Gold 95 shaft, Stiff-flex, 6pcs(#5,6,7,8,9,PW), Men's right-handed
Putter:   FUTURA X7 DUAL BALANCE, 34.0", Men's right-handed
Driver:   Air Speeder shaft, Stiff-flex, 10.0 degrees, Men's right-handed
Wood:     ALTA J CB shaft, Regular-flex, 3 wood, 15.0 degrees, Men's right-handed
```

---

## 스크립트 수정 규칙 ⚠️ (v4.6 — 2026-07-12 추가)

> **🚨 v4.6 (2026-07-12): Cowork `Edit`/`Write` 도구로 마운트 내 .py 수정 금지.**
> 2026-07-12 GDO 작업에서 `Edit` 도구로 `gdo_refine.py`/`gdo_mapping.py`를 수정하자 **파일 끝(tail)이 잘려**(각각 `__main__`/`print` 문 중간에서 truncate) SyntaxError 발생. `__pycache__`의 stale `.pyc`도 read-only라 삭제 불가.
> → 마운트 스크립트는 **오직 bash로만 수정**한다(아래 절차). bash 쓰기(`cp`, heredoc)와 `run_today.py`의 xlsx 저장은 정상 동작하므로 truncation은 `Edit`/`Write` 도구 경로 한정.
> **복구법**: 이 폴더는 git 저장소 → `git show HEAD:gdo/scripts/파일.py > 대상`으로 pristine 복구 후, `git diff HEAD`로 의도한 변경만 있는지 확인.

> **v4.5 (2026-06-04) 정정**: 기존 "null 바이트 제거(`replace(b'\x00',b'')`) 필수" 규칙은 **삭제**.
> 2026-06-04 작업에서 이 명령이 정상 UTF-8 파일을 **0바이트로 손상**시킨 사고 발생.
> 정상 파일에는 null 바이트 제거를 절대 적용하지 말 것. 대신 **수정 후 import 검증**으로 무결성을 확인한다.

### 공통 수정 절차 (gdo_mapping.py / gdo_refine.py / run_today.py 모두)
**python3 문자열 치환 + 임시파일 검증 + 원자적 교체** 방식을 표준으로 사용:
```bash
# 1) 백업
cp 대상.py 대상.py.bak_$(date +%Y%m%d)
# 2) python3로 블록 치환 (heredoc 사용, 정확한 old 블록 assert)
python3 << 'PYEOF'
p='대상.py'
d=open(p,encoding='utf-8').read()
old="""(수정 전 정확한 블록)"""
new="""(수정 후 블록)"""
assert old in d, "block not found"        # 블록 누락 시 즉시 실패 → 손상 방지
d=d.replace(old,new)
assert '\x00' not in d                     # null 바이트 유입 차단
open(p+'.tmp','w',encoding='utf-8').write(d)
PYEOF
# 3) 임시파일을 별도 모듈명으로 import 검증 후 교체
cp 대상.py.tmp _verify.py && python3 -c "import _verify; print('OK')" && mv 대상.py.tmp 대상.py && rm -f _verify.py
```

**금지 사항:**
- ❌ **Cowork `Edit`/`Write` 도구로 마운트 내 .py 수정** — 파일 끝 truncate 사고 (v4.6). bash 전용.
- ❌ `python3 -c "open(p,'wb').write(open(p,'rb').read().replace(b'\x00',b''))"` — 정상 파일 손상 위험
- ❌ 검증 없는 직접 덮어쓰기 — 블록 오타 시 데이터 유실
- ✅ 수정 후 반드시 `import` 또는 `python3 -m py_compile`로 구문 검증

---

## 매핑 사전 주요 항목 (gdo_mapping.py)

### JP_WORD_MAP — 일본어 → 영어 번역
반각가타카나는 NFKC 정규화 후 전각으로 통일된 뒤 아래 사전으로 치환:

| 일본어 | 영어 |
|--------|------|
| ブラック / ﾌﾞﾗｯｸ | Black |
| ホワイト | White |
| カッパー / ｶｯﾊﾟｰ | Copper |
| BKカッパー / BKｶｯﾊﾟｰ | (제거 — 뒤에 BLACKCOPPER 영문 병기 있음) |
| ハイドロブラスト / ﾊｲﾄﾞﾛﾌﾞﾗｽﾄ | Hydro Blast |
| ｲ (단독) | (제거) |

### EN_NORMALIZE — 붙여쓰기 영문 정규화 (gdo_refine.py 내)
| 원본 | 변환 |
|------|------|
| BLACKCOPPER | Black Copper |
| WHITECOPPER | White Copper |

### deduplicate_model() — 중복 토큰 제거
1. **연속 서브시퀀스**: `FUTURA X7 DUAL BALANCE X7 DUAL BALANCE` → `FUTURA X7 DUAL BALANCE`
2. **비연속 단일 토큰** (3자 이상): `SPIDER GT Black TM1 Black` → `SPIDER GT Black TM1`
   - `MULLEN2 Black Copper MULLEN2` → `MULLEN2 Black Copper`
   - 2자 이하 토큰(`X`, `GT`)은 보호 대상 (제거 안 함)

---

## 알려진 이슈 및 해결책

| 이슈 | 원인 | 해결책 |
|------|------|--------|
| **商品管理コード 누락** | STEP B에서 `querySelectorAll('table tr')` 순회 후 인덱스로 th/td 매핑 시 한 행에 th/td 쌍이 여러 개인 경우 첫 번째만 수집됨 | 반드시 `th.nextElementSibling`으로 직접 td 취득 (워크스루 STEP B 스크립트 그대로 사용) |
| **Excel 저장 실패 (파일 잠금)** | 사용자가 해당 Excel 파일을 열어둔 상태에서 openpyxl 저장 시도 → `~$파일명.xlsx` 잠금 파일 생성, 저장 불가 | Excel에서 파일을 닫은 후 재실행 |
| **브라우저 다운로드 차단** | Claude in Chrome MCP 환경에서 `Blob` 다운로드가 보안 정책으로 차단됨 | 다운로드 재시도 금지. 브라우저 메모리 데이터를 청크(10건씩)로 읽어 Python 스크립트에 직접 임베드 후 Excel 생성 |
| Chrome 콘솔 붙여넣기 차단 | 보안 정책 | Claude in Chrome MCP (javascript_tool) 사용 |
| Python requests → Access Denied | Akamai CDN 봇 차단 | Claude in Chrome fetch 사용 |
| 즐겨찾기 건수 160건 초과 시 누락 | STEP A `p<=8` 하드코딩 | 총 건수 확인 후 페이지 수 동적 계산 |
| Downloads JSON bash에서 접근 불가 | bash 마운트에 Downloads 없음 | Cowork 채팅창에 드래그앤드롭 업로드 |
| bash Python 실행 불안정 (exit 143) | 샌드박스 환경 일시 불안정 | Agent 서브태스크로 별도 환경 실행 |
| **gdo_mapping.py 파일 초기화** | Edit/Write 도구 사용 시 null 바이트 → 파일 0바이트화 | **bash heredoc으로만 수정** |
| **Putter SPEC에 nan shaft, nan-flex** | GDO Putter는 Shaft 컬럼이 nan → 필터링 미흡 | `shaft_clean.lower() not in ('nan','none','-','')` 조건 추가 |
| **Putter PRODUCT NAME에 shaft 포함** | GDO 상품명 끝에 `Steel shaft`가 포함되고 Shaft 컬럼은 nan → `get_model()`이 shaft 단어까지 모델명 추출 | `get_model()`에서 Putter일 때 `Steel/Carbon shaft` 키워드 직전까지만 모델명 추출 |
| **Putter SPEC에 shaft 재질 누락** | Shaft 컬럼 nan → SPEC에 shaft 항목 자체 없음 | `build_specification()`에서 Putter는 상품명에서 Steel/Carbon 추출해 삽입. 재질 불명(`Shaft` 단독)이면 shaft 항목 표시 안 함 |
| **Putter SPEC에 nan shaft, nan-flex** | flex_raw가 nan일 때 `FLEX_SHORT_MAP` 미등록 → `nan-flex` 생성 | flex_short가 nan/none이면 빈 문자열로 처리 |
| **Iron Set SPEC set_contents 형식** | `6pcs, #5 #6 #7 #8 #9 PW` (쉼표+공백) | `parse_set_contents()` → `6pcs(#5,6,7,8,9,PW)` 괄호+쉼표 형식으로 변경 |
| **PRODUCT NAME 브랜드 중복** | 상품명에 영문 브랜드명 포함 → `get_model()`이 그대로 추출 | `skip_brands_en`으로 단어 단위 제거 + 다단어 브랜드(`Scotty Cameron`) 통째로 제거 |
| **PRODUCT NAME 모델명 중복** | GDO가 영문+발음표기 병기 (`STEALTH 2 Stealth2`) | `deduplicate_model()` 연속 중복 제거 |
| **PRODUCT NAME 모델명 비연속 중복** | `SPIDER GT Black TM1 Black`, `MULLEN2 Black Copper MULLEN2` | `deduplicate_model()` 비연속 단일 토큰 중복 제거 (3자 이상) |
| **PRODUCT NAME 일본어 잔재** | 반각가타카나(`ﾌﾞﾗｯｸ`, `ｶｯﾊﾟｰ` 등)가 필터 통과 | `translate_jp_words()`: NFKC 정규화 → JP_WORD_MAP 번역 → 잔여 일본어 제거 |
| **BLACKCOPPER 붙여쓰기** | `BKｶｯﾊﾟｰ` 제거 후 `BLACKCOPPER` 잔류 | EN_NORMALIZE로 `BLACKCOPPER` → `Black Copper` 변환 후 `deduplicate_model()` 처리 |
| **PRODUCT NAME 연도 포함** | `get_model()`이 연도를 모델명에 포함 | `build_product_name()` 반환 직전 연도 제거 (SPEC 연도는 유지) |
| **Iron Set nan degrees** | loft nan 체크 미흡 | `math.isnan()` 명시적 체크 추가 |
| SPEC Flex 위치 오류 | shaft→length→degrees→flex 순서 | flex를 shaft 바로 다음으로 이동 |
| SPEC `No`/`Yes` 그대로 출력 | `run_today.py`가 `無→No` 번역 → `parse_set_contents` 미필터 | `'No','Yes'` 필터 추가 |
| 判別不能 Flex | FLEX_SHORT_MAP 미등록 | `'判別不能': '??'` 추가 |
| **(2026-06-04) GDO 즐겨찾기 URL 변경** | `www.golfdigest.co.jp/shop/...` 및 `shop.golfdigest.co.jp/gdogolfshop/favorite/CFaViewFavorite.jsp?SORT=01` 직접 접근 시 "페이지 없음"으로 리다이렉트 | 진입 URL은 `shop.golfdigest.co.jp/gdogolfshop/favorite/CFaViewFavorite.jsp?car=gr-header-favorite-noinfo` 사용. 단 STEP A fetch의 페이지네이션 BASE(`...?SORT=01&p=`)는 정상 동작 |
| **(2026-06-04) 총 건수 정규식 오탐** | `/全(\d+)件/`가 안 잡힘 (페이지에 `全件` 표기 없음). `/(\d+)\s*件/g`는 `20件`,`200件` 등 노이즈 다수 매칭 | `bodyText.match(/(\d+)\s*件/g)` 결과 배열에서 실제 즐겨찾기 총수(예: `69件`) 식별. 페이지당 20개 기준 `ceil(총수/20)` |
| **(2026-06-04) base64 인코딩 데이터 차단** | STEP C에서 `btoa()` 결과를 읽으면 `[BLOCKED: Base64 encoded data]`로 차단됨 | base64 사용 금지. 메모리 배열을 **5건씩 슬라이스**(`slice(i,i+5)`)해 JSON 문자열로 직접 읽기. 긴 상품명 포함 구간은 3건씩으로 더 잘게 |
| **(2026-06-04) javascript_tool 출력 잘림(TRUNCATED)** | URL 포함 17컬럼을 10건 이상 한 번에 읽으면 출력이 잘림 | URL(C열) 제거한 16컬럼으로 슬라이스해 읽고, bash에서 `goodsNo`로 URL 복원. 슬라이스 크기 ≤5건 |
| **(2026-06-04) uploads 폴더 읽기 전용** | bash에서 `/sessions/*/mnt/uploads/`에 쓰기 시 `Read-only file system` | JSON은 `outputs/`에 저장하고 run_today.py의 `candidates` 경로를 `outputs/gdo_raw_data.json`으로 지정 |
| **(2026-06-04) run_today.py 세션경로 하드코딩** | `candidates=['/sessions/<이전세션명>/mnt/uploads/...']` 고정 → 세션 바뀌면 깨짐 | 세션 경로·날짜 자동 탐지로 변경 (v4.5 run_today.py 참조). glob으로 outputs/uploads의 `gdo_raw_data*.json` 자동 검색 |
| **(2026-06-04) 좌용(Lefty) 미반영** | Raw Excel의 Hand 컬럼은 이미 `Left-handed`(영어 변환)인데 `LEFT_RIGHT_MAP`에 영어 키 없음 + 상품명도 `Lefty`로 번역돼 `レフティ` 검사 실패 | `LEFT_RIGHT_MAP`에 `'Left-handed':'left'`,`'Lefty':'left'` 등 영어 키 추가 |
| **(2026-06-04) WEDGE/ULTRA-flex 오출력** | flex 칸에 플렉스가 아닌 값(`WEDGE`,`ULTRA`)이 들어와 그대로 `WEDGE-flex` 생성 | `FLEX_SHORT_MAP`에 `'WEDGE':'??','ULTRA':'??'` 추가. Wedge 타입은 `??`→`S` 기본값 처리 |
| **(2026-06-04) 코드 컬럼 혼동** | GOODS_NO(URL 식별자, 10자리)·商品管理コード(13자리)·グループコード 3종이 섞여 PRODUCT CODE 오해 | PRODUCT CODE는 항상 **商品管理コード(13자리)**. Raw B열도 商品管理コード로 통일(v4.5), GOODS_NO는 URL·L열에 보존 |
| **🔴(2026-06-04) 0602 산출물 절반이 잘못된 商品管理コード** | STEP A에서 GoodsNo가 옆 상품과 어긋나게 추출됨 → 잘못된 GoodsNo로 상세 조회 → 즐겨찾기에 없는 엉뚱한 상품의 코드 수집. GoodsNo는 GDO에서 재할당되는 비영구 식별자라 사후 재조회로도 검증 불가 | **STEP B 후 교차검증 필수**(목록 상품명↔상세 모델토큰 교집합 ≥1). 실패 시 STEP A 재수집. 0604는 69/69 통과 확인 |
| **(2026-06-21) SPEC에 `有` 잔재** | `parse_set_contents` 필터 목록에 `無/No/Yes`만 있고 `有`(Yes 일본어) 누락 → 付属品 등에서 수집된 `有`가 SPEC에 그대로 출력 | `gdo_mapping.py` `parse_set_contents`의 제외 튜플에 `'有'` 추가 |
| **(2026-06-21) PXG 브랜드 일본어 미번역** | `JP_BRAND_MAP`에 `ピーエックスジー` 누락 → PRODUCT NAME에 일본어 잔류 | `JP_BRAND_MAP`에 `'ピーエックスジー': 'PXG'` 추가 |

---

## 매핑 규칙 버전 이력

- **v1.0** (2026-03-23): GDO 프로젝트 최초 생성
- **v2.0** (2026-03-22): GPR과 동일 기준 통일 (Length Putter 전용, Degrees 소숫점 1자리, Lefty/Women 감지 등)
- **v3.0** (2026-04-19): 수집 방법 변경 (Chrome 콘솔 → Claude in Chrome MCP), STEP C JSON 다운로드 추가
- **v4.0** (2026-05-09): 186건 수집 SOP 개정, run_today.py 신규, Agent 서브태스크 방식 확정
- **v4.1** (2026-05-09): 데이터 품질 버그 수정 (parse_set_contents No/Yes 필터, flex 위치, 브랜드 중복, nan degrees, 연도 제거, 判別不能 등)
- **v4.2** (2026-05-17): 일본어 정제 및 모델명 중복 제거 강화
- **v4.4** (2026-06-02): 반복 실수 방지 규칙 추가
  - STEP B 파싱: `th.nextElementSibling` 방식 필수 (인덱스 매핑 방식 사용 시 `商品管理コード` 누락)
  - Excel 저장 실패 시: 파일 잠금(`~$` 임시파일) 확인 → Excel 닫고 재실행
  - 브라우저 다운로드 불가 시: 재시도 금지 → 청크 읽기 + Python 임베드 방식으로 전환
- **v4.3** (2026-05-17): Putter shaft 처리 개선
  - `get_model()`: Putter 상품명에서 `Steel/Carbon shaft` 키워드 직전까지만 모델명 추출 (shaft 단어 모델명 포함 버그 수정)
  - `build_specification()`: Putter Shaft 컬럼 nan 시 상품명에서 Steel/Carbon 재질 추출해 SPEC 삽입
  - 재질 불명(`Shaft` 단독 표기)이면 shaft 항목 표시 안 함
  - `gdo_mapping.py`: `translate_jp_words()` 추가 (반각가타카나 → NFKC → JP_WORD_MAP 번역 → 잔여 일본어 제거)
  - `gdo_mapping.py`: `deduplicate_model()` 강화 (연속 서브시퀀스 + 비연속 단일 토큰 3자 이상 중복 제거)
  - `gdo_refine.py`: EN_NORMALIZE 추가 (`BLACKCOPPER` → `Black Copper`)
  - `gdo_refine.py`: Putter `nan shaft` / `nan-flex` 필터 추가
  - `gdo_refine.py`: Iron Set SPEC `parse_set_contents()` 형식 변경 → `6pcs(#5,6,7,8,9,PW)`
  - `gdo_refine.py`: 다단어 브랜드(`Scotty Cameron` 등) 모델명에서 통째로 제거
  - **스크립트 수정 규칙 확정**: `gdo_mapping.py`는 bash heredoc 전용, `gdo_refine.py`는 python3 -c 문자열 치환

---

## 다음 단계 (TODO)

- [ ] Shopify MCP 커넥터 연결 → 업로드 자동화
- [ ] 수집 날짜 기반 필터링 (販売開始日 기준)
- [ ] 상품 이미지 URL 추출 추가
- [ ] 매핑 규칙 확장 (추가 브랜드 대응)

---

## 2026-07-18 규칙 변경 (v5.0 공통화)

- **미상 flex → `??`**: 빈값/判別不能 → NAME `/ ??`, SPEC `??-flex` (`shared/common/flex.py resolve_flex_short`)
- **Wedge flex**: 있으면 그대로 반영(S/R 등). 원본 `WEDGE` → NAME 생략, SPEC `Wedge-flex`만. 미상 → 미표기 (기존 S 강제 폐지)
- **Putter**: flex·degrees 미표기 (기존 규칙 명시화)
- **degrees**: Iron Set/Putter 제외 (GPR과 통일)
- **브랜드**: `shared/common/brand.py`로 단일화 (get_brand: startswith 우선 + 부분매칭, ピンク 오탐 방어)
- **엑셀 스타일**: 3사 통일 (Arial, 헤더 1F4E79, thin 테두리, 데이터 셀 무배경)
- **출력 검증**: `shared/common/validate.py`가 gdo_refine 말미 자동 실행
- 정제 후 `python tests/run_regression.py` 1회 실행 (규칙 변경 시 diff 검토 → `--update-golden`)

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

### GDO 적용 지점
- `gdo_mapping.get_club_type()`: `is_utility_iron()`을 `ユーティリティ` 매칭보다 **먼저** 호출 (순서 바꾸면 유틸리티 아이언이 Hybrid로 돌아감)
- `gdo_refine.resolve_club_type()`: 단품 아이언의 番手가 웨지 라벨이면 TYPE을 `Wedge`로 승격
- `get_club_number_label()`이 Single Iron일 때 `#7 Single Iron` 반환 (Wood/Hybrid 라벨과 같은 자리)
- `SKIP_WORDS`에 `Driving` 추가 (모델명에서 `Driving Iron`의 `Driving` 제거)
- ⚠️ `run_today.py`의 `CLUB_TYPE_TRANS`는 **변경하지 않음** — TYPE이 아니라 상품명 텍스트 번역용이라 `Single Iron`으로 바꾸면 `Single`이 모델명에 섞여 들어감
- 회귀 케이스: `GDO-SingleIron` (`tests/fixtures/GDO_SingleIron_20261127.xlsx`)
