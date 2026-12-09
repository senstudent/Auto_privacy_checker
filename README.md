# privacy-checker

엑셀 속 개인정보(주민등록번호·전화번호·이메일·카드번호·이름)를 탐지하고 마스킹하는 파이썬 도구입니다.
개인정보 안전성 확보조치와 가명처리 실무를 연습하기 위해 만들었습니다.

## 실행 방법
pip install pandas faker openpyxl
python make_fake_db.py   # 가짜 회원 DB 생성
python detect_mask.py    # 탐지·마스킹 + 리포트 생성

## 특징
- 정해진 개인정보 컬럼뿐 아니라 자유 입력(메모) 칸에 섞인 개인정보도 탐지
- 모든 데이터는 Faker로 만든 가짜 데이터입니다

## 날짜 점검

`date_engine.py`는 규칙 읽기·날짜 변환·기간 계산 및 비교를 제공하는 공통 엔진입니다.
실행 파일은 `date_check.py`이며 기본으로 `rules.json`을 사용합니다.
엔진은 ID에 따른 포함·제외 없이 전달받은 규칙을 계산합니다.
`date_check.py`에서 보유기간 규칙 R01~R05를 선택하고 만료 대상을 추출·저장합니다.
ID 없는 기존 형식의 보유기간 규칙도 지원합니다. 보유기간 규칙을 추가하면 실행 모듈의
`RETENTION_RULE_IDS`를 갱신합니다. JSON 속성과 기본 경로는 그대로 유지합니다.
수신동의 재확인 대상 추출은 다음 주차에 별도 실행 파일로 작성해 공통 날짜 계산을
재사용할 예정입니다. C01/C02를 엔진에 전달하면 기본 기간 계산만 수행하며,
반복 주기·사전 안내·통지 이력 판단은 제공하지 않습니다.
`id`, `target`, `base_column`, `period`(`value`, `unit`), `action` 형식을 사용합니다.
`period.unit`은 `days`, `months`, `years`를 지원합니다. 월·년은 달력 기준이며,
해당 날짜가 없으면 월말로 맞춥니다(예: 2024-02-29 + 1년 = 2025-02-28).
만료일 당일부터 검토 대상으로 표시합니다. `law`, `note`는 보고서에 그대로 옮기는
설명이며 엔진이 법적 타당성이나 보관 예외를 판단하지는 않습니다.
기존 `name`, `date_column`, `after_days`, `action` 형식의 규칙도 지원합니다.
원본 데이터는 변경하지 않으며 삭제도 수행하지 않습니다.

```sh
python date_check.py
python date_check.py --date 2026-11-25 --output date_report.xlsx
```

기존 형식 규칙의 `name`은 규칙 이름, `date_column`은 점검할 열,
`after_days`는 기준 날짜부터 경과해야 하는 일수(해당 일수 포함),
`action`은 검토 대상에 표시할 조치입니다. `rules` 배열에 규칙을 추가할 수 있습니다.
날짜 문자열은 `YYYY-MM-DD` 형식을 사용합니다.
검사 기준일을 생략하면 실행 환경의 오늘 날짜를 사용합니다.

함수 입출력:

- `date_check.select_retention_rules(rules)`: 전체 규칙 → 보유기간 규칙
- `date_check.extract_expired_targets(report)`: 전체 결과 → 보유기간 만료 검토 대상 표
- `load_rules(path)`: JSON 파일 경로 → 검증된 규칙 목록
- `check_dates(df, rules, reference_date=None)`: 원본 DataFrame, 규칙 목록,
  검사 기준일 → 점검 결과 DataFrame

보고서에는 행 위치(0부터 시작), 규칙, 날짜 컬럼, 기준 날짜, 검사 기준일,
경과 일수, 상태, 조치와 규칙 ID, 만료일, 근거, 비고가 담깁니다.
빈 날짜는 건너뛰며 날짜 형식 오류와 미래 날짜는 별도로 표시합니다.
규칙에 지정한 열이 없으면 경고 후 해당 규칙만 건너뜁니다.

`date_report.xlsx`에 두 시트를 저장합니다.

- `전체 점검 결과`: 검토 대상, 기간 미도래, 미래 날짜, 날짜 형식 오류
- `보유기간 만료 대상`: 전체 결과 중 상태가 `검토 대상`인 보유기간 결과

두 시트 모두 행 위치와 회원ID(입력에 있을 때)를 제공하며 빈 결과도 열 제목을 유지합니다.
현재 계산 정책은 만료일 당일부터 검토 대상으로 분류합니다. 실제 파기는 수행하지 않습니다.
`date_engine.py`를 직접 실행하는 대신 `python date_check.py`를 사용하세요.
검증 명령은 `python -m unittest test_date_engine -v`입니다.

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
