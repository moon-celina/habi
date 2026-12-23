---
name: hanabiz-markitdown
description: "[공용 도구] 엑셀·워드·PPT·PDF·HWP 파일을 글(마크다운)로 바꿔 읽는다. 일정표 파일을 읽어야 할 때, '이 파일 읽어 줘', '글로 뽑아 줘', '마크다운으로 바꿔 줘'라고 하면 사용."
---

# 파일을 글로 바꾸기

이 스킬 폴더: `C:\HABI\.claude\skills\hanabiz-markitdown`

- 공용 도구 스킬이다(여러 기능이 같이 씀). 공통 규칙: `C:\HABI\.claude\agents\hanabiz-helper.md`, `→ 규칙 Rnn`은 그 번호.

## 명령
- HWP(`.hwp`): `python -X utf8 "C:\HABI\.claude\skills\hanabiz-markitdown\scripts\hwp2txt.py" "<원본>" "<결과.md>"`
- 그 밖의 파일(XLSX·XLS·DOCX·PPTX·PDF·CSV·HTML): `python -m markitdown "<원본>" -o "<결과.md>"`
- `.hwpx`·`.doc`(옛 워드)는 못 읽을 수 있다. 실패하면 "한글이나 워드에서 PDF로 저장해서 다시 넣어 주세요"라고 안내한다. [R81]
- `python`이 없다고 나오면: "설치하기.bat을 한 번 더 실행해 주세요"라고 안내한다.

## 결과 파일 위치
- 원본이 있는 폴더에는 만들지 않는다(→ 규칙 R07).
- 안내문 작업 중이면 그 행사 폴더의 `수정본\`(`C:\HABI\projects\<YYMM 행사명 지역>\수정본\`)에 `<원본 이름>.md`로 둔다. [R80]
- 그 밖에는 `C:\HABI\글로바꾼파일\`에 둔다. 같은 이름이 있으면 `_v2`, `_v3`을 붙인다.

## 끝나면
- 결과 파일 앞부분을 열어 글자가 깨지지 않았는지, 내용이 비지 않았는지 본다.
- 엑셀은 시트마다 표로 나온다. 합쳐진 칸은 빈칸으로 나올 수 있으니 날짜·일차가 비면 위 칸 값을 이어서 읽는다.

<!-- 원본: 팀 내부 markitdown 스킬. 하나비즈 배포판에서 경로를 사용자 폴더 기준으로 바꿈. hwp2txt.py는 같은 판 -->
