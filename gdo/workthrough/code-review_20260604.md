# GDO 추출 프로젝트 코드리뷰 (2026-06-04)

> 대상: `gdo/scripts/` (gdo_mapping.py, gdo_refine.py, run_today.py, gdo_save_raw.py) + workthrough 문서
> 중점 영역: **중복·레거시 정리**, **오류 재발 방지**
> 결과: 리포트 + 안전 항목 자동수정 적용 완료

---

## 1. 요약

| 구분 | 발견 | 조치 |
|------|------|------|
| 레거시·중복 파일 | 4건 | 2건 자동 삭제, 2건(백업·레거시) 보류 권고 |
| 코드 중복 (번역 테이블) | 3중 중복 | 리포트 권고 (리팩터링은 회귀위험으로 별도 진행) |
| 하드코딩 비효율 | 2건 | **자동수정 완료** (세션경로·날짜 자동 탐지) |
| 오류 재발 방지 | 잘못된 규칙 1건 + 신규 실패사례 9건 | workthrough **정정·보강 완료** |

자동수정 후 **회귀 검증 통과**: 69건 / PRODUCT CODE 전부 13자리 商品管理コード / Lefty 5건 / ?? 1건 / flex 오류 0건.

---

## 2. 중복·레거시 정리

### 2-1. 자동 삭제 완료 ✅
| 파일 | 사유 |
|------|------|
| `gdo_mapping_test.py` | `gdo_mapping.py`와 **바이트 단위 완전 동일** 복제본. 지난 검증 과정의 잔재 |
| `__pycache__/` | 빌드 캐시 |

### 2-2. 보류 — 사용자 판단 필요 ⏸
| 파일 | 분석 | 권고 |
|------|------|------|
| `gdo_save_raw.py` (62KB) | run_today.py가 기능을 대체. 어디서도 `import`되지 않음. 단 과거 데이터가 코드에 내장돼 있어 이력 참조 가치 가능성 | `_archive/` 폴더로 이동 보관 권장. 삭제 시 복원 불가 |
| `*.bak_20260604` (2개) | 오늘 수정분의 백업. 안정화 확인 전까지 안전망 | 다음 정상 작업 1회 완료 후 삭제 |

### 2-3. 코드 중복 — 번역 테이블 3중 복제 ⚠️
`MONTH_MAP`, `CLUB_TYPE_TRANS`, `KEYWORD_TRANS`, `translate_name()` 등이
**gdo_save_raw.py · run_today.py · gdo_mapping.py 세 곳에 각각 복붙**되어 있음.

- **위험**: 한 곳만 고치면 나머지가 어긋나 데이터 불일치 발생 (실제로 flex/좌용 버그의 간접 원인)
- **권고**: 번역 테이블·함수를 `gdo_mapping.py` 단일 출처로 통합하고, run_today.py는 `from gdo_mapping import ...`로 참조
- **주의**: 이 리팩터링은 출력에 영향을 주므로 **전·후 결과 diff 검증 필수** → 회귀위험 때문에 이번엔 미적용, 별도 작업 권장

---

## 3. 하드코딩 비효율 — 자동수정 완료 ✅

### 3-1. run_today.py 세션경로 하드코딩
**Before**: `candidates = ['/sessions/<이전세션명>/mnt/uploads/gdo_raw_data.json']`
→ 세션이 바뀔 때마다 경로가 깨져 매번 수동 수정 필요했음 (이번에도 발생)

**After**: 세션 무관 자동 탐지
```python
search_globs = [env GDO_JSON, '/sessions/*/mnt/outputs/...', '/sessions/*/mnt/uploads/...', '../excel-results/...']
json_path = max(glob 결과, key=mtime)   # 가장 최근 파일 자동 선택
```

### 3-2. 날짜 하드코딩
**Before**: `DATE_STR = '20260604'` (매 작업 수동 변경)
**After**: `DATE_STR = os.environ.get('GDO_DATE') or date.today().strftime('%Y%m%d')`
→ 평소엔 오늘 날짜 자동, 필요 시 `GDO_DATE` 환경변수로 지정 가능

> **효과**: 신규 폴더 작업 시 run_today.py를 **손대지 않아도** 됨. CLAUDE.md의 "경로만 수정" 단계 제거 가능.

---

## 4. 오류 재발 방지 — workthrough 정정·보강 완료 ✅

### 4-1. 잘못된 규칙 정정 (가장 중요)
기존 규칙 **"Write 도구 수정 후 null 바이트 제거 필수"** 는 위험한 안티패턴.
- 2026-06-04 작업에서 `replace(b'\x00',b'')` 명령이 **정상 UTF-8 파일을 0바이트로 손상** (gdo_mapping.py 초기화 사고)
- **정정**: null 바이트 제거 금지. 표준 절차를 **python3 치환 + 임시파일 import 검증 + 원자적 교체**로 변경 (workthrough §스크립트 수정 규칙 v4.5)

### 4-2. 신규 실패사례 9건 추가 (workthrough §알려진 이슈)
이번 69건 작업에서 실제 겪은 시행착오를 표로 기록:

1. GDO 즐겨찾기 **URL 변경** → 올바른 진입 URL 명시
2. 총 건수 정규식 오탐 → `件` 배열에서 실제 총수 식별
3. **base64 차단** → 5건 슬라이스 직접 읽기
4. javascript_tool **출력 잘림** → URL 제거 16컬럼 + ≤5건 슬라이스
5. uploads **읽기 전용** → outputs에 저장
6. run_today.py **세션경로 하드코딩** → 자동 탐지 (해결됨)
7. **좌용 미반영** → LEFT_RIGHT_MAP 영어 키 추가
8. **WEDGE/ULTRA-flex** → FLEX_SHORT_MAP `??` 매핑
9. **코드 컬럼 혼동** (GOODS_NO vs 商品管理コード vs グループコード) → PRODUCT CODE는 항상 13자리 商品管理コード

---

## 5. 코드 품질 관찰 (선택 개선)

| 항목 | 위치 | 의견 |
|------|------|------|
| `get_model()` 비대화 | gdo_refine.py 32~206 (175줄) | 모델명 추출·중복제거 로직이 한 함수에 집중. 단위 테스트 가능하도록 `extract_segments`/`dedup` 분리 시 유지보수↑ |
| 중복 dedup 로직 | gdo_refine.py 138~204 + gdo_mapping.py `deduplicate_model()` | 인접/비연속 중복 제거가 refine과 mapping 양쪽에 존재. 하나로 통합 가능 |
| 광범위 `except:` | gdo_refine.py 다수 (예: 227, 240) | bare except는 예상외 오류를 숨김. `except (ValueError, TypeError)`로 좁히면 디버깅 용이 |
| `re.sub(r''+_k+r'', ...)` | gdo_refine.py 175 | 불필요한 빈 문자열 연결. `re.sub(_k, ...)`로 단순화 가능 |
| 매직 문자열 `'計測項目外'` | refine 전반 반복 | 상수화(`MEASURE_NA = '計測項目外'`)하면 오타·누락 방지 |

> 위 항목들은 **현재 동작에 문제 없음**. 안정성 우선이라면 보류, 장기 유지보수 관점에선 점진 개선 권장.

---

## 6. 적용 요약

**자동 적용됨:**
- `gdo_mapping_test.py`, `__pycache__/` 삭제
- run_today.py 세션경로·날짜 자동 탐지화
- workthrough: null바이트 규칙 정정(v4.5), 신규 실패사례 9건 추가

**사용자 판단 대기:**
- `gdo_save_raw.py` 아카이브 이동 여부
- `*.bak_20260604` 삭제 시점
- 번역 테이블 3중 중복 통합 리팩터링 (회귀검증 동반 별도 작업)
