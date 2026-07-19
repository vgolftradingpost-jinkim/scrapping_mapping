# scrapping_mapping 프로젝트 상세 리뷰 (2026-07-18)

리뷰 범위: gdo / gpr / kor 정제 파이프라인 전체 (스크립트 2,390줄 + shared/common + tests + 최근 결과 엑셀 실측 검증)

## 요약

| 항목 | 상태 |
|------|------|
| 회귀 테스트 (tests/run_regression.py) | ❌ **3케이스 중 2케이스 실패** (GDO 골든 미갱신, KOR 입력 파일 부재) |
| GPR 최근 결과 (20260622) | ⚠️ `-flex` 결함 2건 실측 확인 (r47, r52) |
| GDO 최근 결과 (20260712) | ✅ 자동 점검 통과 |
| KOR 최근 결과 (20260625) | ✅ 자동 점검 통과 (단, 표기 불일치 존재 — 아래 4·5번) |
| 규칙 일관성 | ⚠️ 3개 파이프라인 간 드리프트 다수 (브랜드 매핑, 세트구성 표기, Putter 규칙 등) |

---

## 개선사항 (중요도 순)

### 🔴 1. 회귀 테스트 안전망 붕괴 — 최우선 복구 필요

현재 상태 (직접 실행 결과):

- **GDO 실패**: 2026-06-21 `parse_set_contents`에 `'有'` 필터를 추가(의도된 개선)했으나 골든 파일을 재생성하지 않음. 골든에는 개선 전 결과(`..., 有, Men's right-handed`)가 남아 있어 영구 실패 상태.
- **KOR 실패**: 테스트가 참조하는 입력 `kor/input/260322 KOR_51.xlsx`가 **존재하지 않음** (현재 input에는 `20260625_Golfzary.xls`만 있음).
- **구조적 문제**: GDO/GPR 테스트 입력이 `excel-results/` 안에 있는데 이 폴더는 `.gitignore` 대상 → 새 clone 환경에서는 테스트 자체가 실행 불가.

테스트가 항상 빨간불이면 "규칙 변경으로 인한 진짜 회귀"를 잡을 수 없어, 이 프로젝트의 핵심 목표(일관된 Shopify 출력 보장)의 안전망이 사라진 상태입니다.

**개선안**
1. 테스트 입력 3종을 `tests/fixtures/`로 복사해 git 추적 대상으로 이동 (골든과 같은 원칙).
2. 골든 재생성 스크립트 추가: `python tests/run_regression.py --update-golden` 옵션. 규칙을 의도적으로 변경할 때는 ①테스트 실행(실패 확인) → ②diff 검토 → ③골든 갱신을 표준 절차로 CLAUDE.md에 명시.
3. 정제 작업 완료 시마다 회귀 테스트 1회 실행을 SOP에 포함.

### 🔴 2. GPR 빈 Flex 처리 버그 — 실데이터 결함 발생 중

`GPR_Shopify_Ready_20260622.xlsx` 실측:

```
r47: XXIO Wood / ... | Custom shaft, -flex, 7 wood, ...      ← "-flex"
r52: Bridgestone Wood / ... | Custom shaft, -flex, 7 wood, ... ← "-flex"
```

원인: `gpr_refine.py` L272 `flex_f = FLEX_FULL_MAP.get(flex, flex + '-flex')` — flex가 빈 문자열이면 `'-flex'`, `'nan'`이면 `'nan-flex'`가 됨. GDO는 동일 지점에서 `nan/none/'' → flex 비움` 방어 코드가 있으나 GPR에는 없음.

**개선안**: GDO와 동일하게 `if flex.lower() in ('nan','none',''): flex=''` 방어 후 flex_full이 빈 값이면 SPEC에서 생략. 판별 불능 시 GDO처럼 `??` 표기로 통일할지도 결정 필요 (현재 `??` 규칙은 GDO에만 존재).

### 🔴 3. 브랜드 매핑 이원화 및 드리프트 — 이미 실제 불일치 발생

`JP_BRAND_MAP`이 gdo_mapping.py와 gpr_mapping.py에 **중복 정의**되어 있고 이미 어긋남:

| 항목 | GDO | GPR | KOR |
|------|-----|-----|-----|
| `ウイルソン`(큰 イ) → Wilson (2026-07-12 추가) | ✅ | ❌ 미반영 | — |
| `ゼクシオ`, `ボーケイ`→Titleist, `アクシスワン`, `三菱ケミカル`, `ピーエックスジー`(PXG) | ✅ | ❌ 없음 | — |
| 브랜드 매칭 방식 | 부분 문자열 | **startswith만** (상품명 중간의 브랜드 못 잡음) | 원본 그대로 |
| PING 표기 | `PING` | `PING` | **`Ping`** (BRAND_FIX_MAP에 PING 미등록, 실측 확인) |

같은 브랜드 상품이 수집 채널에 따라 다른 브랜드명/표기로 Shopify에 올라가는 구조입니다.

**개선안**: `shared/common/brand.py`로 JP_BRAND_MAP + 영문 표기 정규화(BRAND_FIX_MAP 통합)를 단일화하고, flex/xxio/color와 동일한 "base + 사이트별 override" 방식 적용. KOR에는 영문 브랜드 casing 정규화 테이블(PING, TaylorMade, Bridgestone 등) 연결.

### 🟠 4. SPEC 세트구성 표기가 3사 3형식 — 출력 일관성 목표에 정면 위배

동일한 Iron Set 구성이 파이프라인마다 다르게 출력됨 (실측):

| 파이프라인 | 실제 출력 예 |
|-----------|-------------|
| GDO | `6pcs(#5,6,7,8,9,PW)` — `#` 1회, 공백 없음, PW/AW/SW |
| GPR | `8pcs(5I, 6I, 7I, 8I, 9I, PW, AW, SW)` — `#` 없음, I 접미사, 공백 |
| KOR | `6pcs (#7,8,9,P,A,S)` — pcs 뒤 공백, P/A/S 단문자 |

**개선안**: 표준 형식 1개를 정의(권장: GDO식 `Npcs(#5,6,7,8,9,PW)`)하고 `shared/common/set_contents.py`로 포매터를 단일화. 클럽 명칭도 PW/AW/SW로 통일(KOR의 P/A/S → PW/AW/SW 변환 테이블 추가).

### 🟠 5. Putter 규칙 3사 불일치

- **flex**: GPR은 Putter에서 flex를 NAME·SPEC 모두 제외(명시적 규칙). GDO는 제외 로직이 없어 flex 값이 있으면 그대로 출력됨(현재 데이터는 대부분 공란이라 우연히 무사).
- **可変(조절식)**: GDO는 `Adjustable` / `Adjustable length` 처리 완비. GPR은 미구현 — 可変 퍼터 수집 시 그대로 깨짐.
- **degrees**: GPR만 Putter 로프트 제외를 명시. GDO는 로프트가 채워진 퍼터가 오면 `3.5 degrees`가 붙게 됨.

**개선안**: "Putter는 flex·degrees 제외, 可変→Adjustable" 3원칙을 공통 규칙으로 확정하고 양쪽 스크립트에 동일 적용.

### 🟠 6. GPR 모델명 추출 순서 버그

실측 r52: `TOURSTAGE F-HT 7W / 7W(20.5°)` — 번수 `7W`가 모델명에 잔존한 채 번수 필드와 중복.

원인: `get_model()`에서 끝자리 번수 제거(L115)가 `レフティ` 제거(L120)보다 **먼저** 실행 → 원본이 `...7W レフティ`인 경우 번수가 끝자리가 아니어서 제거 실패.

추가로 XXIO fallback이 모델명으로 `XXIO`를 반환해 `XXIO Iron Set / XXIO / 8pcs`처럼 브랜드 중복 출력 발생(실측 다수). GDO의 "브랜드 중복 방지" 규칙과 충돌.

**개선안**: 제거 순서를 (레프티/레디스/클럽종별 제거 → 번수 제거)로 재배열. XXIO 모델 판별 실패 시 `XXIO` 대신 빈 모델(또는 세대 추정 불가 표시)로 처리해 브랜드 중복 제거.

### 🟡 7. 공통 로직 중복 — 드리프트의 근본 원인

shared/common 통합(flex/xxio/color)은 좋은 방향이나 적용 범위가 좁음. 현재 refine 3종에 사실상 동일한 함수가 복제되어 있음: `get_gender`, `get_lefty`, `get_club_number_label`, `translate_colors`, `save_shopify_excel`, `NUMBER_NORMALIZE`(이미 GDO/GPR 키셋 다름), flex 방어 로직 등. 위 2·3·5번 문제 전부가 이 복제 구조에서 발생.

**개선안**: `shared/common/`에 gender/lefty/number_label/spec_builder/excel_writer를 순차 이관. 이관 시마다 회귀 테스트(1번 복구 선행)로 출력 불변 확인 — 기존 "방식 B" 패턴 그대로 확장하면 됨.

### 🟡 8. 산출물 엑셀 스타일 불일치

| | GDO | GPR/KOR |
|---|-----|---------|
| 헤더색 | `1A3A5C` | `1F4E79` |
| 폰트 | 기본 | Arial 10/11 |
| 테두리 | 없음 | thin CCCCCC |
| 행 높이 | 기본 | 30 |

데이터 셀 무배경 규칙은 3사 모두 준수 중이나, 최종 납품물 외형이 채널별로 다름. → `save_shopify_excel`을 shared로 단일화(7번과 동시 해결).

### 🟡 9. 검증(교차검증) 단계의 스크립트화

CLAUDE.md에 "교차검증 pass=104/fail=0" 기록이 있으나 검증 로직이 저장소에 없어 재현 불가. 매 작업마다 수동/즉석 검증에 의존.

**개선안**: `tests/validate_output.py` 추가 — 출력 파일을 받아 ①일본어/반각가타카나 잔존 ②`nan`·`None`·`-flex`·`??` ③SPEC 어순(shaft→flex→…→handed) ④TYPE 허용값 ⑤가격 숫자 여부를 자동 점검. 정제 스크립트 말미에서 자동 호출하면 2번 같은 결함이 납품 전에 걸러짐.

### 🟢 10. 기타 (낮음)

- **의존성 명세 부재**: `requirements.txt` 없음 (pandas, openpyxl, xlrd). 환경 재구축 시 시행착오 유발.
- **run_today.py 경로 하드코딩**: `/sessions/*/mnt/...` glob는 Cowork 세션 구조 변경에 취약. 인자/환경변수 우선 방식은 이미 있으므로 문서에 `GDO_JSON` 사용을 기본으로 명시 권장.
- **사장 코드**: `gdo_save_raw.py`는 run_today.py로 대체되었고 번역 테이블이 중복. 정리 또는 "레거시" 표기.
- **백업 파일**: `*.bak_*` 2종이 폴더에 잔존 (git 추적 제외 상태이므로 삭제 무방 — git 이력으로 복구 가능).
- **bare except 남용**: float 변환 등에서 `except:`가 광범위 — 최소 `except (TypeError, ValueError)`로 좁혀 숨은 오류 노출.
- **KOR 데이터 신뢰성**: 실측에서 `TaylorMade Iron Set / MP-4` (MP-4는 Mizuno 모델) 같은 원본 오류가 그대로 통과. `shared/input/Trade_DB`를 활용한 브랜드-모델 교차 경고를 9번 검증기에 포함하면 잡을 수 있음.
- **GPR 미사용 import**: `TYPE_NORMALIZE` 임포트 후 미사용.

---

## 권장 실행 순서

1. **회귀 테스트 복구** (1번): fixtures 이동 + KOR 입력 확보 + 골든 재생성 → 이후 모든 변경의 전제조건
2. **GPR `-flex` 버그 수정** (2번): 실데이터 결함, 수정 후 20260622 재정제 권장
3. **브랜드 매핑 shared 통합** (3번) + **세트구성 포매터 통일** (4번)
4. **Putter 규칙 통일** (5번) + **GPR 모델 추출 순서 수정** (6번)
5. **출력 검증기 추가** (9번) → 이후 매 작업 자동 실행
6. 여유 시: 공통 로직 이관(7·8번), 기타 정리(10번)

각 단계는 회귀 테스트 green 확인 후 다음 단계로 진행하는 것을 권장합니다.
