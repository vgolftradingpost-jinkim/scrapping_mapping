# GDO 즐겨찾기 전체 삭제 SOP

## 트리거
"GDO 즐겨찾기 모두 제거해줘" / "GDO 즐겨찾기 삭제해줘"

---

## 핵심 발견 (2026-05-12 확정)

- GDO 즐겨찾기 페이지에는 **`trash(stkno, stkseq)`** 라는 JS 함수가 인라인 스크립트로 존재함
- 이 함수를 **직접 호출**하면 form POST가 실행되어 세션 쿠키 포함 → 삭제 성공
- 마우스 클릭, 팝업 확인(はい), CSRF 우회 등 **불필요** — JS 한 줄로 해결
- qtip 팝업은 마우스 실제 클릭 없이는 열리지 않으므로 팝업 방식은 사용 불가

---

## 실행 환경

- **Claude in Chrome MCP** 필수 (`javascript_tool` 사용)
- 로그인된 GDO 계정 필요 (vgolftradingpost@gmail.com)
- Python requests 불가 (Akamai CDN 차단)

---

## 삭제 URL

```
https://shop.golfdigest.co.jp/gdogolfshop/favorite/CFaViewFavorite.jsp?SORT=01&p=1
```

---

## 전체 삭제 프로세스

### STEP 1: 탭 확인 및 페이지 열기

```python
# Claude in Chrome MCP로 탭 확인
tabs_context_mcp(createIfEmpty=True)
```

페이지가 열려 있지 않으면 navigate:
```
https://shop.golfdigest.co.jp/gdogolfshop/favorite/CFaViewFavorite.jsp?SORT=01&p=1
```

---

### STEP 2: 현재 건수 확인

```javascript
const m = document.body.innerText.match(/全(\d+)件/);
JSON.stringify({remaining: m ? m[1] : '0'});
```

- `全0件` 또는 "お気に入りが登録されておりません" → 이미 비어있음, 종료
- 건수가 있으면 STEP 3으로

---

### STEP 3: 삭제 실행 — 방법 A 우선, 실패 시 방법 B

> **⚠️ 다음 작업 시 반드시 방법 A(fetch 일괄)를 먼저 시도할 것.**
> 과거 일괄 시도가 안 됐던 적이 있으나, 2026-06-21 작업에서 **fetch POST 방식으로 한 호출당 20건 일괄 삭제 성공**을 확인함. 1건씩 처리는 너무 느리므로 방법 A를 기본으로 한다.

---

#### 방법 A (권장 — fetch POST 일괄 삭제) ⭐

`trash()`는 결국 `#favoritePageStatus` 폼을 `CFaUpdateFavorite.jsp`로 POST하는 함수다.
이 POST를 **fetch로 직접** 보내면 페이지 reload 없이 한 호출에서 현재 페이지 20건을 연속 삭제할 수 있다.

**핵심 포인트**:
- 폼 action: `https://shop.golfdigest.co.jp/gdogolfshop/favorite/CFaUpdateFavorite.jsp`
- 필요 필드: `PAGE`, `SORT`, `delFlag=1`, `sku`(=stkno), `seq`(=stkseq)
- `credentials:'include'` 필수 (세션 쿠키)
- 20건 POST 후 → **페이지 navigate(새로고침)** → 다음 20건 → 건수 0까지 반복

```javascript
// 현재 페이지의 모든 항목을 fetch로 일괄 삭제
const action = 'https://shop.golfdigest.co.jp/gdogolfshop/favorite/CFaUpdateFavorite.jsp';
const m = document.body.innerText.match(/全(\d+)件/);
const btns = [...document.querySelectorAll('p.tooltip-t > a[id]')].map(a => a.id);
let ok = 0;
for (const id of btns) {
  const [sku, seq] = id.split('_');
  const body = new URLSearchParams({PAGE:'1', SORT:'02', delFlag:'1', sku, seq});
  const r = await fetch(action, {method:'POST', headers:{'Content-Type':'application/x-www-form-urlencoded'}, body: body.toString(), credentials:'include'});
  if (r.status === 200) ok++;
}
JSON.stringify({beforeCount: m?m[1]:null, deletedNow: ok, of: btns.length});
```

→ 이후 **navigate로 즐겨찾기 페이지 새로고침** → 위 스크립트 반복 → 건수 0 / `empty:true`면 종료.

> 2026-06-21 실측: 69건 → (20+20+20+3) 4회 호출로 전량 삭제 완료.

만약 `deletedNow`가 0이거나 새로고침 후 건수가 줄지 않으면 → 방법 B로 전환.

---

#### 방법 B (fallback — 1건씩 trash() 호출)

방법 A가 작동하지 않을 때만 사용. 아래 2개 스크립트를 **교대로** 실행 (사이에 3초 대기):

##### [삭제 스크립트]
```javascript
const btn = document.querySelector('p.tooltip-t > a[id]');
const m = document.body.innerText.match(/全(\d+)件/);
const parts = btn.id.split('_');
trash(parts[0], parts[1]);
JSON.stringify({deleted: btn.id, remaining_before: m ? m[1] : '?'});
```

##### [3초 대기]
```python
wait(duration=3)
```

- `trash()` 호출 후 페이지가 자동으로 reload됨 (form submit → redirect)
- reload 완료 전에 다음 명령 실행하면 에러 발생 → **반드시 3초 대기**
- `btn`이 null이면 → 마지막 항목 삭제 직후 reload 중 → 4초 추가 대기 후 건수 확인

---

### STEP 4: 완료 확인

```javascript
const m = document.body.innerText.match(/全(\d+)件/);
const btn = document.querySelector('p.tooltip-t > a[id]');
JSON.stringify({remaining: m ? m[1] : '0', btn: btn ? btn.id : 'none'});
```

- `remaining: "0"` + `btn: "none"` → 전체 삭제 완료
- "お気に入りが登録されておりません。" 텍스트 확인

---

## 핵심 기술 정보

| 항목 | 내용 |
|------|------|
| 삭제 함수 | `trash(stkno, stkseq)` — 페이지 인라인 JS |
| 버튼 구조 | `<a id="{stkno}_{stkseq}">` inside `p.tooltip-t` |
| form | `#favoritePageStatus` → POST to `CFaUpdateFavorite.jsp` |
| form 기본 필드 | `PAGE=1`, `SORT=01`, `delFlag=1` |
| trash() 동작 | sku/seq input 추가 후 form.submit() |
| 페이지당 표시 | 20개 |
| 대기 시간 | 삭제 후 3초 (페이지 reload 대기) |

---

## 주의사항

- **로그인 상태** 필수 — 세션이 만료되면 로그인 페이지로 redirect됨
- 삭제는 **등록일순(SORT=01)** 기준 첫 번째 항목부터 순차 제거
- 중간에 연결 끊김 발생 시: 페이지 건수 재확인 후 루프 재개
- `btn`이 null인데 건수가 남아있으면: 페이지 새로고침 후 재시도

---

## 실행 이력

| 날짜 | 시작 건수 | 완료 건수 | 비고 |
|------|-----------|-----------|------|
| 2026-05-12 | 186개 | 0개 | trash() 1건씩 직접 호출 방식 확정 |
| 2026-06-21 | 69개 | 0개 | **fetch POST 일괄 삭제(방법 A) 성공** — 4회 호출(20+20+20+3)로 완료 |
