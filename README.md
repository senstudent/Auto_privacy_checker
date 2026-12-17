# privacy-checker

엑셀 속 개인정보(주민등록번호·전화번호·이메일·카드번호·이름·주소)를 탐지하고 마스킹하는 파이썬 도구입니다.
개인정보 안전성 확보조치와 가명처리 실무를 연습하기 위해 만들었습니다.

## 폴더 구조와 역할

현재 프로젝트는 실행 코드, 규칙 설정, 입력 자료, 결과 자료를 폴더별로 나눠 관리합니다.

```text
Auto_privacy_checker/
├─ fake_directory/          가짜 입력 자료 생성 코드
├─ scanning/                폴더에서 파일 경로를 찾는 코드
├─ masking/                 개인정보 탐지·마스킹 엔진과 실행 코드
├─ date/                    공통 날짜 엔진과 보유기간 검토 실행 코드
├─ connect/                 날짜 판정과 대상 기록 마스킹을 연결하는 코드
├─ json/                    검사 규칙 설정 파일
├─ test_data/               마스킹 전 가짜 원본 엑셀
├─ masked_data/             전체 입력 파일의 마스킹 사본과 탐지 보고서
├─ review_data/             날짜 점검 및 검토 후보 보고서
├─ retention_masked_data/   보유기간 조건에 해당하는 기록의 마스킹 결과
├─ outputs/                 보조 산출물 보관 공간
└─ __pycache__/             Python이 자동 생성하는 실행 캐시
```

### 코드 폴더

- **`fake_directory/`**: `make_fake_db.py`가 회원·주문·불만분쟁·광고 테스트 자료를
  생성합니다. 실제 개인정보 대신 가짜 데이터를 사용하며, 날짜 경계 사례도 포함합니다.
- **`scanning/`**: `folder_scanner.py`가 지정한 폴더와 하위 폴더에서 지원 확장자의
  경로를 찾습니다. 현재는 경로 탐색 단계이며, 찾은 파일의 날짜 검사나 마스킹을
  자동으로 실행하는 통합 모듈은 아닙니다.
- **`masking/`**: `pii_engine.py`는 표의 개인정보를 탐지·마스킹하는 공통 기능을
  제공합니다. `detect_mask.py`는 엑셀을 읽고 이 엔진을 호출해 마스킹 사본과
  탐지 보고서를 저장합니다.
- **`date/`**: `date_engine.py`는 규칙 읽기, 날짜 계산 및 비교를 담당합니다.
  `date_check.py`는 보유기간 업무에 필요한 규칙을 선택하고, 마스킹된 자료를
  검사하여 검토 후보·확인 필요 기록·전체 결과·규칙 적용 현황을 저장합니다.
- **`connect/`**: `mask_retention_targets.py`가 날짜 엔진과 마스킹 엔진을 연결합니다.
  마스킹 전 원본을 다시 검사해 조건에 해당하는 기록을 선택하고 별도 마스킹 결과와
  판정 보고서를 저장합니다. 기존 날짜 보고서를 입력으로 읽는 방식은 아닙니다.

### 설정·데이터 폴더

- **`json/`**: `rules.json`, `rules_application.json`을 보관합니다. 규칙별 대상,
  기준 날짜 열, 기간과 조치 등 검사 설정을 관리합니다. 사용할 파일은 실행 옵션
  `--rules`로 명시할 수 있습니다.
- **`test_data/`**: `fake_members.xlsx`, `fake_orders.xlsx`, `fake_disputes.xlsx`,
  `fake_ads.xlsx` 등 가짜 원본 자료를 보관합니다. 원본을 사용하는 연결 모듈의 입력입니다.
- **`masked_data/`**: `masked_members.xlsx`, `masked_orders.xlsx`,
  `masked_disputes.xlsx`, `masked_ads.xlsx`와 `detect_report.xlsx`를 보관합니다.
  날짜 검토 실행 파일은 기본적으로 이 마스킹 사본들을 읽습니다.
- **`review_data/`**: `date_report.xlsx`를 보관합니다. 검토 대상, 확인 필요,
  전체 점검 결과, 규칙 적용 현황을 확인하는 보고서 폴더입니다.
- **`retention_masked_data/`**: `retention_masked_*.xlsx`와
  `target_masking_report.xlsx`를 보관합니다. 전체 자료를 마스킹하는 `masked_data/`와
  달리, 보유기간 조건에 따라 선택한 기록의 처리 결과를 확인하는 공간입니다.
- **`outputs/`**: 문서 검토 자료 등 보조 산출물을 보관하는 공간입니다.
  현재 확인한 실행 코드의 기본 데이터 입출력 경로는 아닙니다.
- **`__pycache__/`**: Python이 자동 생성하는 `.pyc` 캐시입니다. 직접 작성하거나
  검사 입력 자료를 넣는 폴더가 아닙니다. 하위 코드 폴더에도 생성될 수 있습니다.

### 폴더 간 처리 흐름

```text
fake_directory/ → test_data/ → masking/ → masked_data/ → date/ → review_data/
                      └────→ connect/ → retention_masked_data/
json/ ─────────────────────→ 날짜 판정에 사용할 규칙 제공
```

화살표는 각 실행 파일을 순서대로 호출했을 때의 흐름입니다. 파일을 폴더에 넣기만
하면 자동 실행되는 구조는 아니며, 생성기 출력 경로는 실행 옵션으로 지정합니다.
프로젝트 루트에서 `python -m 폴더명.모듈명`으로 실행합니다.

```powershell
python -m fake_directory.make_fake_db --rules json/rules_application.json --output test_data/fake_members.xlsx
python -m masking.detect_mask --input test_data/fake_members.xlsx test_data/fake_orders.xlsx test_data/fake_disputes.xlsx test_data/fake_ads.xlsx
python -m date.date_check --rules json/rules_application.json
python -m connect.mask_retention_targets --rules json/rules_application.json
```

이 명령들은 결과 파일을 생성하거나 기존 결과를 덮어쓸 수 있습니다.
`--rules`는 폴더 이동 후에도 규칙 위치를 명확히 지정하기 위한 옵션입니다.

## 실행 방법
pip install pandas faker openpyxl
python make_fake_db.py   # 가짜 회원 DB 생성
python detect_mask.py    # 탐지·마스킹 + 리포트 생성

## 특징
- 정해진 개인정보 컬럼뿐 아니라 자유 입력(메모) 칸에 섞인 개인정보도 탐지
- 모든 데이터는 Faker로 만든 가짜 데이터입니다

## 회원·주문·분쟁·광고 파일 마스킹

`pii_engine.py`는 표를 받아 탐지·마스킹한 결과를 반환하고, `detect_mask.py`는
엑셀 읽기·저장과 실행 옵션을 담당합니다. 두 파일 모두 import만 하면 실행되지 않습니다.

```powershell
python detect_mask.py
python detect_mask.py --input test_data/fake_members.xlsx test_data/fake_orders.xlsx test_data/fake_disputes.xlsx test_data/fake_ads.xlsx --output masked_data
python detect_mask.py --input test_data/fake_members.xlsx --output masked_data
```

옵션 없이 실행하면 현재 폴더의 `fake_members.xlsx`, `fake_orders.xlsx`,
`fake_disputes.xlsx`, `fake_ads.xlsx`를 함께 처리합니다.
`--input`에 검사할 파일을 하나 이상 지정할 수 있고 `--output`은 결과 폴더입니다.
각 엑셀의 첫 번째 시트만 읽으며, 기본 출력 폴더는 `masked_data`입니다.

| 항목 | 처리 방식 | 예시 |
| --- | --- | --- |
| 주민등록번호 | 앞 6자리와 뒤 첫 자리 유지 | `900101-1******` |
| 전화번호 | 지역·통신망 번호 유지 | `010-****-****` |
| 이메일 | 계정 앞 최대 두 글자와 도메인 유지 | `hong@example.com` → `ho**@example.com` |
| 카드번호 | 앞뒤 네 자리 유지 | `1234-****-****-3456` |
| 이름 | 지정 열에서 첫·끝 글자 유지 | `홍길동` → `홍*동`, `김철` → `김*` |
| 주소 | 지정 열에서 전체 값 마스킹 | `서울 테스트로 123` → 별표로 치환 |

주민등록번호·전화번호·이메일·카드번호는 메모를 포함한 모든 열에서 형식을 찾아
처리합니다. 번호는 하이픈이 있는 형식과 숫자만 있는 형식을 지원합니다.
이름은 `이름`, `주문자명`, `수령인`, `수령인명` 열에서, 주소는 `주소`, `배송주소`,
`배송지주소`, `상세주소` 열에서 처리합니다. 자유 문장 안의 이름·주소는 추출하지 않습니다.
짧은 이름·이메일도 일부 또는 전체를 가리며 빈칸은 빈칸으로 유지합니다.

회원ID·주문ID·기록ID는 연결 키와 기록 식별자로 보존합니다. 날짜·동의 상태·금액 등은 개인정보 패턴이
없으면 그대로 유지합니다. 주문 파일에 개인정보가 없어도 정상 처리하며,
추후 수령인·배송주소·배송메모가 추가되면 같은 엔진으로 처리할 수 있습니다.
이 처리는 표시용 마스킹이며, 연결 가능한 회원ID가 남아 있으므로 익명화는 아닙니다.

결과 파일은 `masked_members.xlsx`, `masked_orders.xlsx`, `masked_disputes.xlsx`,
`masked_ads.xlsx`, `detect_report.xlsx`입니다.
분쟁내용·처리결과·광고내용도 다른 텍스트 열과 같이 검사합니다.
일반 파일명은 `masked_원본이름.xlsx`로 저장하며, 보고서에는 `파일별 요약`과
`열별 탐지 결과` 시트를 제공합니다. 탐지 건수는 개인정보 종류별로 발견된 셀 수입니다.
한 셀에 전화번호가 두 개 있어도 전화번호 한 건으로 집계하고, 서로 다른 종류가
함께 있으면 종류별로 각각 집계합니다. 탐지가 없는 주문 파일도 파일별 요약에 표시합니다.
보고서와 콘솔에는 원본 개인정보 값을 기록하지 않습니다.

원본 파일은 보존하며 재실행 시 결과 파일은 덮어씁니다. 결과와 원본 경로가 겹치거나
여러 입력의 결과 파일명이 겹치면 저장 전에 오류로 알립니다.
검증 명령: `python -m unittest test_pii_engine -v`

## 날짜 점검과 보유기간 검토 목록

`date_engine.py`는 규칙 검증·달력 날짜 계산·날짜 조건 점검을 맡고,
`date_check.py`는 R01~R05 선택·마스킹 파일 읽기·검토 후보 추출·엑셀 저장을 맡습니다.
기본 규칙 파일은 `rules_application.json`입니다. `rules.json`과 기존 after_days 형식도
지원하지만, 해당 파일에 없는 운영 설정은 추가로 추측하지 않습니다.

```powershell
python date_check.py --date 2026-12-16
python date_check.py --input masked_data/masked_members.xlsx masked_data/masked_orders.xlsx masked_data/masked_disputes.xlsx masked_data/masked_ads.xlsx --rules rules_application.json --date 2026-12-16 --output review_data/date_report.xlsx
```

옵션 없이 실행하면 `masked_data`의 회원·주문·분쟁·광고 네 파일을 읽어
`review_data/date_report.xlsx`를 만듭니다. `--input`에는 파일을 하나 이상 지정할 수 있고,
각 엑셀의 첫 번째 시트만 읽습니다. 검사 기준일을 생략하면 오늘 날짜를 사용합니다.
원본 파일과 규칙 파일은 변경하지 않으며 같은 결과 경로로 재실행하면 결과를 덮어씁니다.

분쟁 파일의 `처리일`은 R04, 광고 파일의 `광고일`은 R05에 적용합니다.
분쟁의 `처리완료`는 고객센터 업무 완료 상태이므로 개인정보 검토 완료로 간주해 제외하지 않습니다.
처리일이 없는 처리중 분쟁과 광고일이 없는 게시중 광고는 해당 날짜 검토에서 건너뛰고,
`규칙 적용 현황`에 빈 날짜 수를 표시합니다.
검토 결과에는 원본 행 위치를 기준으로 분쟁 유형·내용·처리결과·처리상태와 광고명·유형·내용·
게시기간을 함께 기록합니다. 회원ID·주문ID·기록ID는 입력 값을 그대로 유지합니다.

| 계산 항목 | 설정 적용 방식 |
| --- | --- |
| 일반 날짜 계산 (`calendar`) | 기준 날짜에 달력 기간을 더하고 offset 적용 |
| 보존기간 계산 (`civil_period`) | 초일 산입 정책에 따른 기산일부터 기간 만료일 계산 |
| R02~R05 검토 시작일 | period의 기간 만료일 + offset_days |
| R02~R05 처리 기준일 | deadline_period의 기간 만료일 (그 날 종료 시 만료) |
| R02~R05 기간 충족일 | 기간 만료일의 다음 날 |
| 반복 주기 | 최초 기준 날짜를 유지해 기간 × 주기로 계산 |

일반 날짜 덧셈과 기간의 만료일 계산은 별도 함수로 구분합니다.
R02~R05는 `date_calculation.method=civil_period`, `include_start_day=false`로
설정해 기준 날짜의 다음 날부터 기간을 셉니다. 해당 기산일에 월·년을 더한 날의
전날을 만료일로 삼고, 해당일이 없으면 그 달 말일로 맞춥니다.
만료일 당일에는 `기간 충족 여부=N`, 다음 날부터 `Y`로 표시합니다.

예를 들어 2023-02-28부터 6개월을 초일 불산입으로 계산하면 기산일은 3월 1일,
만료일은 8월 31일, 기간 충족일은 9월 1일입니다. 일반 날짜 덧셈은 8월 28일이므로
서로 바꿔 사용할 수 없습니다. C01의 기념일 계산은 기존 `calendar` 방식을 유지합니다.
오전 0시부터 시작하는 기간 등 초일 산입 사유가 확인되면 규칙의
`include_start_day`를 true로 지정해야 하며, 엔진은 이를 자동 추정하지 않습니다.

이 구현은 [민법 제157·159·160조](https://www.law.go.kr/lsLinkProc.do?chrClsCd=010202&datClsCd=010102&gubun=admRul&joNo=015700000%5E015900000%5E016000000&lsId=44508&lsNm=%EB%AF%BC%EB%B2%95&mode=10)의
초일·기간 말일·역법 계산 부분을 대상으로 합니다. 제161조의 토요일·공휴일 연장은
현재 지원하지 않으므로 `holiday_adjustment=none`을 명시하고 보고서에도
`휴일 연장 미적용`이라고 표시합니다. 이를 모든 법정 기한의 확정 계산으로 사용하면 안 됩니다.
개별 규정과 실제 기산점, 휴일 연장 적용 여부는 검토 과정에서 별도로 확인해야 합니다.

검사 기준일이 검토 시작일 이상이면 날짜 조건상 검토 대상입니다.
R01은 탈퇴일부터 검토하며 5일을 기다리지 않습니다. R02~R04는 기간 만료일 30일 전,
R05는 7일 전부터 사전 검토에 포함합니다. 만료일 당일에는 `보존기간 만료일 (종료 전)`으로,
다음 날부터 `보존기간 충족`으로 표시합니다. R01의 처리기한과 R02~R05의 보존기간은 구분합니다.

결과 파일에는 다음 네 시트를 저장합니다.

- `검토 대상`: 사전 검토를 포함한 R01~R05 날짜 조건상 후보
- `확인 필요`: 미래 날짜, 날짜 형식 오류, 날짜 계산 오류
- `전체 점검 결과`: 검토 대상과 기간 미도래·날짜 확인 필요 결과
- `규칙 적용 현황`: 파일·규칙별 필요 날짜 열 유무, 빈 날짜 수, 점검·후보·확인 필요 건수

결과에는 원본 파일, 회원ID·주문ID·기록ID·이벤트ID(입력에 있을 때), 행 위치와 엑셀 행,
기간 계산 기준·기산일·기간 만료일·기간 충족일·기간 충족 여부,
검토 시작일·처리 기준일·재점검일, 남은 일수, 상태와 검토 단계, 조치·근거·비고를 기록합니다.
한 주문이 R02와 R03에 모두 해당하면 두 건으로 표시합니다. 후보 수는 사람 수가 아닌
기록·규칙 조합 수입니다. 원본의 다른 개인정보 열은 보고서에 복사하지 않습니다.

빈 날짜는 해당 규칙에서 건너뛰며 빈 날짜 수를 적용 현황에 남깁니다.
날짜 열이 없는 R04·R05는 `날짜 열 없음`으로 표시하며 검토 대상이 없다고 단정하지 않습니다.
향후 별도 분쟁·광고 기록 파일을 `--input`에 추가하면 해당 날짜 열로 검사할 수 있습니다.

현재 수집 원본에는 완료 이력이 없습니다. 따라서 날짜 조건상 후보만 만들고,
완료 여부·별도 보관 사유·실제 파기 여부는 검토자가 별도로 확인해야 합니다.
보고서를 다시 읽어 완료 이력으로 취급하거나 자동 파기하지 않습니다.
`schedule` 설정은 운영 설명이며 이 프로그램을 매일 예약 실행하는 기능은 아닙니다.
설정에 적힌 근거는 보고서에 전달하며 엔진이 법적 타당성을 판단하지는 않습니다.

공통 엔진 함수:

- `load_rules(path)`: 규칙을 검증하고 운영·기존 형식을 공통 구조로 변환
- `add_period(start, period, multiplier=1)`: 기념일 등 일반 날짜 덧셈
- `calculate_period_end(base, period, *, include_start_day=False, multiplier=1)`: 휴일 연장을 제외한 기간의 마지막 날 계산
- `calculate_rule_dates(base, rule, cycle=1)`: 검증된 규칙의 지정 주기 날짜 계산
- `check_dates(df, rules, reference_date=None, *, cycle=None)`: 날짜 조건 점검 표 반환

엔진에는 R/C 업무 ID별 분기나 동의 상태·완료 이력 판단을 넣지 않았습니다.
반복 규칙을 `check_dates`에 전달할 때는 cycle을 명시해야 합니다.
C01/C02의 실행 파일은 아직 만들지 않았습니다. 향후 실행 모듈이 현재 동의 여부와
주기별·이벤트별 완료 이력을 확인하고 검사할 주기를 선택해야 합니다.
엔진의 `재점검 대상`은 날짜 조건만 뜻하며 실제 미완료·실패 여부를 뜻하지 않습니다.

검증: `python -m unittest test_date_engine test_date_check -v`

## 폴더 스캐너

`folder_scanner.py`는 개인정보 엔진과 날짜 엔진을 import하여 폴더 내 `.xlsx`
파일의 첫 번째 시트를 각각 검사합니다. 기존 개별 실행 명령도 사용할 수 있습니다.

```powershell
python folder_scanner.py
python folder_scanner.py --input "검사할폴더" --output "검사결과" --date 2026-12-02
python folder_scanner.py --input "검사할폴더" --output "검사결과" --recursive
```

기본 입력은 현재 폴더, 출력은 `scan_results`입니다. 하위 폴더는
`--recursive`를 지정했을 때만 검사합니다. 가짜 데이터 생성은 수행하지 않습니다.

결과는 `결과폴더/원본파일명/` 아래에 저장됩니다. 하위 폴더 구조도 유지합니다.

- `masked_members.xlsx`: 개인정보 마스킹 결과
- `detect_report.xlsx`: 개인정보 종류별 탐지 건수
- `date_report.xlsx`: 해당 날짜 열이 있는 규칙의 점검 결과
- 결과 폴더 최상위 `scan_summary.xlsx`: 파일별 완료·실패·건너뜀 내역

원본은 수정하지 않습니다. 날짜 열이 없으면 해당 규칙만 제외하고 개인정보 검사는
계속합니다. 읽을 수 없는 파일은 요약에 기록하고 다음 파일을 처리합니다.
결과 폴더, 엑셀 임시 파일(`~$`), 위 결과 파일 이름은 검사에서 제외합니다.
같은 결과 폴더로 재실행하면 해당 결과 파일을 덮어씁니다. 이전 실행 결과는
자동으로 삭제하지 않으므로 실행별 보관이 필요하면 다른 결과 폴더를 지정하세요.

## 검토 목록용 테스트 데이터

`make_fake_db.py`는 사이트에서 수집할 회원·주문·불만분쟁·광고 기록을 모사합니다.
실제 사이트에 접속하지 않으며 모든 개인정보는 Faker로 만듭니다.
기본 회원 수는 100명이고, 회원과 주문은 `회원ID`로 연결되는 1:N 관계입니다.

| 파일 | 한 행의 의미 | 주요 항목 |
| --- | --- | --- |
| `fake_members.xlsx` | 회원 1명 | 개인정보, 가입일, 탈퇴일, 광고수신동의, 최초 수신동의일 |
| `fake_orders.xlsx` | 주문 1건 | 주문ID, 회원ID, 주문일, 결제일, 공급완료일, 주문상태, 주문금액 |
| `fake_disputes.xlsx` | 불만·분쟁 처리 기록 1건 | 기록ID, 회원ID, 주문ID, 접수일, 불만분쟁유형, 불만분쟁내용, 처리결과, 처리상태, 처리일 |
| `fake_ads.xlsx` | 표시·광고 기록 1건 | 기록ID, 광고명, 광고유형, 게시시작일, 게시종료일, 광고일, 광고내용 |

기본으로 회원 100명, 분쟁 60건, 광고 30건을 만듭니다. 주문 수는 회원별 무작위 생성입니다.
분쟁은 결제된 주문에서 주문ID와 회원ID를 함께 가져와 같은 회원의 주문으로 연결합니다.
한 주문에 여러 분쟁이 있을 수 있고, `주문일 ≤ 결제일 ≤ 접수일 ≤ 처리일` 순서를 지킵니다.
처리중 분쟁의 처리일·처리결과는 빈칸입니다. 고객문의 원문은 생성하지 않으며,
분쟁내용과 처리결과는 정리된 문장으로 만듭니다. 처리결과 일부에는 해당 회원의 가짜
연락처·이메일을 넣어 마스킹을 확인할 수 있습니다.

광고는 회원·주문과 독립된 기록입니다. 이번 테스트에서는 `광고일=게시종료일`로
정의하며, 게시 중인 광고는 게시종료일과 광고일을 비워 둡니다.
이는 테스트 데이터의 기준이며 실제 수집 자료의 보존기간 기산점을 확정한 것은 아닙니다.

회원 파일에 주문 날짜를 넣거나, 주문 파일에 회원 개인정보를 중복 복사하지 않습니다.
검토완료일·안내주기·안내상태·안내완료일·통지 이력은 수집 원본 항목이 아니므로
생성하지 않습니다. 필요해지면 별도 운영 이력으로 관리합니다.
수신동의일은 최초 동의일이며, 현재 수신 상태가 N인 회원에게도 과거 동의일이
남아 있을 수 있습니다. 실제 사이트에서 이 날짜를 제공하는지는 별도 확인이 필요합니다.

```powershell
python make_fake_db.py --date 2026-12-16 --seed 42 --output test_data/fake_members.xlsx
python detect_mask.py --input test_data/fake_members.xlsx test_data/fake_orders.xlsx --output masked_data
python date_check.py --date 2026-12-16 --output review_data/date_report.xlsx
```

`--output`은 회원 파일 경로입니다. 나머지 세 파일은 기본으로 같은 폴더에 생성하며,
`--orders-output`, `--disputes-output`, `--ads-output`으로 따로 지정할 수 있습니다.
재실행하면 해당 파일을 덮어씁니다. `--disputes-count`, `--ads-count`로 건수를 지정할 수
있으며 경계와 진행중 사례를 포함하기 위해 각각 최소 7건이어야 합니다.
`--count`는 회원 수이며 경계 사례를 위해 최소 12명이어야 합니다.
주문 수는 회원별 무작위 주문 수와 고정 경계 사례에 따라 달라집니다.
기준일·시드·규칙 파일이 같으면 동일한 데이터가 만들어집니다.

- M0001~M0006: R01 검토 시작 및 처리 기준 경계. M0001의 미래 탈퇴일은 오류 탐지용입니다.
- M0007~M0012: C01 최초 2년 주기 경계. 날짜만 제공하며 실제 안내 여부는 판단하지 않습니다.
- O000001~O000006: R02 주문일 경계, O000007~O000012: R03 결제일 경계. 모두 M0007의 서로 다른 주문입니다.
- 주문 없는 회원, 여러 주문이 있는 회원, 미결제 주문을 포함합니다.
- D000001~D000006: R04 처리일 경계. D000007은 처리중으로 처리일이 없습니다.
- A000001~A000006: R05 광고일 경계. A000007은 게시 중으로 광고일이 없습니다.

각 경계 묶음은 검토 시작 전날·당일·다음날, 처리 기준 전날·당일·다음날 순서입니다.
월말 역산이 불가능하면 인접 날짜를 사용합니다. 오래된 주문 경계도 검사할 수 있도록
가입일은 기준일의 10~12년 전으로 생성합니다. 일반 주문은 가입 이후부터 탈퇴일 또는
검사 기준일까지 생성하며 주문일 ≤ 결제일 ≤ 공급완료일 순서를 지킵니다.
현재는 주문 한 건에 결제 하나를 가정하며 분할 결제는 표현하지 않습니다.

R04·R05의 기준 열인 처리일·광고일은 새 파일에 포함됩니다. C02의 의사표시 이벤트는
생성하지 않습니다. `rules_application.json`의 규칙 자체는 유지합니다.
`공급완료일`은 결제일과 별개이며, 현재 R03 설정의 기산점은 여전히 결제일입니다.

날짜 점검은 위의 마스킹된 파일 입력 예시를 사용하세요. 데이터 생성기는 검토 실행이나 법적 판단을 수행하지 않습니다.

`build_fake_db()`는 회원·주문·분쟁·광고 DataFrame 네 개를 순서대로 반환합니다.
검증: `python -m unittest test_fake_records -v`

## 보유기간 대상 선택 후 마스킹 (2번 → 1번)

`mask_retention_targets.py`는 원본 파일에서 날짜 조건에 맞는 행을 고른 뒤
`pii_engine.mask_personal_data()`로 마스킹하여 별도의 결과 파일을 만듭니다.
규칙 선택은 `date_check.py`의 함수를, 날짜 계산은 `date_engine.py`를 사용합니다.
`date_report.xlsx`를 다시 읽거나 덮어쓰지 않으며 기존 검토 보고서 생성과 독립적으로 실행합니다.

```powershell
python mask_retention_targets.py --date 2026-12-16
python mask_retention_targets.py --input test_data/fake_members.xlsx test_data/fake_orders.xlsx test_data/fake_disputes.xlsx test_data/fake_ads.xlsx --rules rules_application.json --date 2026-12-16 --output retention_masked_data
```

기본 입력은 `test_data`의 마스킹 전 네 파일입니다. 출력은 `retention_masked_data`이며,
날짜와 규칙 파일을 동일하게 지정하면 기존 검토 결과와 비교할 수 있습니다.
이 단계는 폴더 전체를 마스킹하는 `detect_mask.py`와 용도가 다릅니다.

- R01: 유효한 탈퇴일에 도달한 회원 정보 선택
- R02~R05: 기간 충족 여부가 Y인 기록 선택. 사전 검토 기간과 만료일 당일은 제외
- 한 행에 R02·R03 등 여러 규칙이 적용되면 모두 충족해야 행 전체를 선택
- 일부 규칙만 충족하거나 다른 규칙의 날짜가 빠지면 보류. 결제일이 없는 미결제 기록도 임의로 판단하지 않음
- 입력에 보관예외사유 또는 진행 중인 분쟁이 표시되면 보류
- 탈퇴일 없는 회원, 처리 중인 분쟁, 게시종료일·광고일 없는 광고는 대상 아님으로 구분
- 잘못된 날짜·미래 날짜·날짜 계산 오류는 보류

회원ID만으로 다른 주문까지 선택하지 않습니다. 각 입력 파일을 읽은 시점의 행 위치로
대상을 정확히 선택하며, 한 행이 여러 규칙에 해당해도 결과에는 한 번만 저장합니다.
회원ID·주문ID·기록ID와 날짜 등은 보존하고 원본 행에 있는 개인정보를 마스킹합니다.
결과 파일에는 선택한 행만 저장하며, 대상이 없어도 열 제목을 유지합니다.

결과 파일:

- `retention_masked_members.xlsx`: 선택된 회원 정보
- `retention_masked_orders.xlsx`: 선택된 주문 기록
- `retention_masked_disputes.xlsx`: 선택된 분쟁 기록
- `retention_masked_ads.xlsx`: 선택된 광고 기록
- `target_masking_report.xlsx`: 실행 요약, 대상 판정, 개인정보 탐지 시트

대상 판정 시트에는 원본 파일·원본 엑셀 행·각 ID·충족 규칙·선택 또는 보류 사유·결과 엑셀 행을
기록합니다. 원본 개인정보 값은 판정·탐지 보고서와 콘솔에 복사하지 않습니다.
광고처럼 가릴 개인정보가 없으면 `탐지된 개인정보 없음`으로 표시합니다.
중간에 마스킹 전 대상 엑셀을 저장하지 않고 프로그램 안에서 선택과 마스킹을 수행합니다.

이 결과는 실제 파기를 수행하지 않는 프로젝트 시연용입니다. 예외 표시가 없는 기록도
보관 예외를 모두 확인한 것으로 간주하지 않으며 `별도 확인 필요 (프로젝트 시연)`으로 남깁니다.
완료 이력 확인과 실제 파기 여부 판단은 별도입니다. R02~R05는 기간 충족일을 계산하는
civil_period 설정이 필요하며, 기념일 계산만 있는 구형 설정으로는 실행하지 않습니다.

검증: `python -m unittest test_mask_retention_targets -v`
