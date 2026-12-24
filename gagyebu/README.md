# 실시간 가계부 (앱 화면)

휴대폰에 앱으로 설치해 쓰는 **실시간 가계부**의 화면이에요.

- 여기에는 화면 코드와 아이콘, 종목 이름 목록(`names.json`: 공개된 종목 이름·코드)만 있어요. 가계부 기록, 주소, 보기키는 들어 있지 않아요.
- 기록은 각자 자기 구글 시트에 있고, 앱을 처음 열 때 넣은 **내 대시보드 주소**로 내 구글 Apps Script 에만 이어져요.
- 연결하기 전에는 지어낸 예시 데이터로 둘러볼 수 있어요.
- `ocr/` 는 캡처 속 글자를 **기기 안에서** 읽는 공개 부품(ONNX Runtime Web · PaddleOCR 계열 모델)이에요. 만든 곳과 허가는 `ocr/NOTICE.txt` 에 적어 두었어요.
- `fonts/` 는 글꼴 [Pretendard](https://github.com/orioncactus/pretendard) 1.3.9(SIL Open Font License 1.1, 허가 글은 `fonts/LICENSE.txt`)예요.

이 폴더의 파일은 빌드가 만든 것이라 직접 고치지 않아요.
