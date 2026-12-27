# 샘플 파일 출처

- `textbox-nested.hwp`, `textbox-nested.hwpx`, `licbyl-18010101.hwpx`:
  [kordoc](https://github.com/chrisryugj/kordoc) 저장소의 `tests/fixtures/` 파일입니다. MIT License, Copyright 2026 chrisryugj.
- `sample.docx`: 이 프로젝트에서 시험용으로 만든 파일입니다.
- `images.docx`: 이 프로젝트에서 Word로 만든 시험용 파일입니다(글 사이·가운데·자른 그림·떠 있는 그림·표 안 그림. 그림도 직접 만든 것입니다).
- `notes.hwpx`, `notes.docx`: 이 프로젝트에서 한글과 Word로 각각 만든 시험용 파일입니다(머리말, 쪽 번호가 든 꼬리말, 각주, 미주).
- `tables.docx`: 이 프로젝트에서 Word로 만든 시험용 파일입니다(표 스타일, 칸 음영, 여러 테두리, 합친 칸, 테두리 없는 표).
- `boxes.docx`: 이 프로젝트에서 Word로 만든 시험용 파일입니다(문단 테두리와 배경, 떠 있는 글상자, 줄 안 글상자).
- `objects.hwpx`: 이 프로젝트에서 `numbering.hwpx`를 고쳐 만든 시험용 파일입니다(묶은 글상자, 떠 있는 도형, 위·아래 첨자, 표 설명글, 겹친 글자, 빈 누름틀).
- `sections.hwpx`: 이 프로젝트에서 `notes.hwpx`를 고쳐 한글로 다시 저장한 시험용 파일입니다. 한글이 찍는 머리말과 쪽 번호는 1쪽 없음, 2쪽 "앞부분 머리말"만, 3쪽 "앞부분 머리말"과 iii, 4~7쪽 "본문 머리말"과 1~4이고 6쪽은 가로 방향입니다.
- `tabs.hwpx`: 이 프로젝트에서 `notes.hwpx`를 고쳐 한글로 다시 저장한 시험용 파일입니다(점선 차례, 글 폭을 넘는 탭, 내어쓰기, 가운데 탭, 기본 간격, 오른쪽 끝 자동 탭).
- `tabs.docx`: 이 프로젝트에서 `docx` 라이브러리로 만든 시험용 파일입니다(차례 스타일의 탭과 지운 탭, 머리말의 가운데·오른쪽 탭, 내어쓰기, 소수점 탭, 채움 모양).
- `numbering.hwpx`: 이 프로젝트에서 한글로 만든 시험용 파일입니다(개요 번호, 문단 번호, 글머리표).

이 파일들은 빌드할 때 `dist/samples/`로 복사되어 화면의 "샘플로 시험하기" 메뉴와 `npm test`에서 쓰입니다.
