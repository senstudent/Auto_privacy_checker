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