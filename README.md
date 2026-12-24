# 끼리끼리FC 회비 화면

구글시트에 연결된 회비 웹앱의 화면입니다. 회비 자료는 이 저장소에 없고, 구글 Apps Script를 통해 시트에서 불러옵니다.

- `config.js`: Apps Script 웹 앱 주소
- `pay.js`: 입금이 어느 달 회비인지 계산하는 규칙
- `index.html`: 화면
- `apps-script/Code.gs`: 구글시트의 Apps Script에 붙여 넣는 코드

배포: Settings > Pages > Deploy from a branch > `main` / `(root)`

회원 이름이나 금액이 담긴 파일, 총무 비밀번호는 올리지 마세요.
