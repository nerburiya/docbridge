# CLAUDE.md

이 파일은 Claude Code가 이 저장소에서 작업할 때 읽는 안내입니다.

## 프로젝트 목표

설치 없이 웹에서 돌아가는 한글(HWP/HWPX) ↔ MS Office(DOCX) 호환 도구입니다. "이음오피스"와 비슷한 방향이지만 웹 전용입니다.

- **최우선 과제는 DOCX ↔ HWP/HWPX 호환**입니다. PDF, XLSX, PPTX는 그다음입니다.
- 서버를 두지 않습니다. 모든 처리는 브라우저(Web Worker) 안에서 하고, 결과물은 GitHub Pages에 올립니다.
- 문서 하나를 여러 형식으로 바꿔 **탭**으로 보여 주고, 두 탭을 **나란히 비교**하고, 각 탭을 **내려받기**할 수 있어야 합니다.
- 사용자 화면의 문구는 한국어로 씁니다.

## 명령

```sh
npm install
npm run dev     # esbuild watch + http://127.0.0.1:8000
npm run build   # dist/
npm test        # 빌드 후 실행. 헤드리스 Chrome으로 샘플마다 모든 탭, 비교, 내려받기를 시험하고,
                # 내려받은 HWPX는 kordoc validateHwpx로, DOCX/HWPX는 다시 파싱해서 확인한다
SHOTS=1 npm test  # test-output/ 에 화면 캡처 저장
```

코드를 고친 뒤에는 `npm run build && npm test`가 통과해야 합니다. 화면을 바꿨다면 `SHOTS=1`로 캡처를 보고 확인합니다.

## 구조

- `src/app.js`: 화면. 파일 열기, 드래그 앤 드롭, 샘플 메뉴, 탭, 나란히 비교(동기 스크롤, 다음 차이), 내려받기.
- `src/worker.js`: 모든 문서 처리. 메시지는 `{id, cmd:"open", name, bytes}`, `{id, cmd:"diff", a, b}`.
  - `open`: 원본을 `parse()`하고, 형식별로 변환한 뒤, **만든 파일을 다시 `parse()`해서** 그 블록으로 탭을 만든다. 미리보기가 실제 내보낼 파일 내용과 같도록 하려는 것이다. 이 원칙은 지킨다. 탭의 블록은 `layoutTables: "keep"`으로 읽는다. 기본값은 HWP/HWPX의 테두리 없는 틀 표만 문단으로 풀면서 같은 행의 칸들을 한 줄로 합쳐, DOCX와 비교할 때 가짜 차이가 생긴다. Markdown과 제목 찾기는 기본값으로 읽은 결과(`src`)를 쓴다.
  - `diff`: `lines()`로 양쪽 블록을 글 줄 목록으로 펼친 뒤(표는 칸마다, 목록 부호는 떼고, 각 줄은 자기 최상위 블록 번호를 기억) kordoc `diffBlocks`로 비교하고, 줄 쌍을 블록 위치(index) 쌍으로 돌려준다. 목록과 중첩 표를 읽는 모양이 형식마다 달라서, 블록 단위로 비교하면 같은 내용도 어긋난다. 각주는 kordoc이 HWPX에서만 본문에 "1)"을 넣으므로 부호를 떼고 각주 글을 한 줄로 비교한다. 그래서 비교는 글 내용 기준이고 서식 차이는 세지 않는다.
- `src/pages-worker.js`: "쪽 모양" 보기. rhwp(`@rhwp/core` 0.9.3, 버전 고정)로 HWP/HWPX 쪽을 SVG로 그린다. `worker.js`와 따로 두고, 사용자가 단추를 처음 누를 때만 시작한다(WASM이 gzip 약 12MB). 메시지는 `{id, cmd:"open", bytes}` → 쪽 크기 목록, `{id, cmd:"page", i}` → SVG. 화면(`showPages()`)은 보이는 쪽과 그다음 쪽만 그리고, 문서 속 코드가 실행되지 않게 SVG를 `<img>`로만 넣는다. 오류가 나면 작업 스레드를 버리고 다음에 새로 시작한다.
- `src/convert/hwpx-to-docx.js`: HWP/HWPX → DOCX 서식 보존 변환. HWPX의 header.xml과 section*.xml을 직접 읽는다(HWP는 kordoc `convertToHwpx`로 먼저 HWPX로 바꾼다). 범위는 "알려진 한계" 3.
- `src/convert/docx-shape.js`: 글상자·도형·묶음을 DrawingML(`wps`, `wpg`)로 쓴다. `docx` 라이브러리는 단순한 사각형만 쓸 수 있어 XML을 직접 만들고, 그림 등록과 문단만 라이브러리에 맡긴다.
- `src/convert/docx-writer.js`: kordoc IRBlock[] → DOCX. 서식 보존 변환이 실패하거나 HWP 3.x처럼 서식 있는 HWPX를 얻지 못할 때 쓰는 예비 경로다. 제목, 문단 서식(굵게·기울임·밑줄·취소선), 목록, 병합 셀과 셀 안의 표, 그림을 옮긴다. 쪽 설정은 한글 기본값에 가까운 A4다.
- `src/convert/docx-to-hwpx.js`: DOCX → HWPX 서식 보존 변환. DOCX XML을 직접 읽고(작은 XML 읽기 함수 포함, 작업 스레드에는 DOMParser가 없다) HWPX 본문과 글자·문단 모양을 쓴다. 범위는 "알려진 한계" 2.
- `src/render/blocks-html.js`: IRBlock[] → 미리보기 HTML. 최상위 블록마다 `.blk[data-i]`로 감싸 비교 표시에 쓴다.
- `build.mjs`: 앱(`app.js`)과 작업 스레드(`worker.js`)를 따로 번들링한다. Node 모듈 대체는 작업 스레드에만 적용한다.

## kordoc을 브라우저에서 돌리는 방법

kordoc(4.25.97, 버전 고정)은 Node 전용으로 배포된다. `build.mjs`가 Node 내장 모듈을 다음처럼 바꾼다.

- `zlib` → `shims/zlib.js`: fflate로 동기 압축·해제. kordoc이 HWP 스트림 끝 손상을 검사할 때 쓰는 `inflateRawSync(data, { info: true })`는 소비한 입력 바이트 수(`engine.bytesWritten`)가 필요해서 이 경우만 pako로 처리한다. 이걸 빼면 HWP 5 DocInfo를 못 읽는다.
- `module` → `shims/module.js`: kordoc이 `createRequire(import.meta.url)("cfb")`를 쓰므로 cfb를 돌려주는 가짜 require.
- `buffer`, `path`, `util`, `events`, `stream`, `process` → npm 브라우저 대체 패키지.
- 그 밖의 Node 전용 모듈(`fs`, `child_process`, `net` 등) → `shims/stub.cjs`: 불러오기는 되지만 호출하면 오류. esbuild가 이름 있는 import를 연결할 수 있게 `ownKeys`로 이름 목록을 노출한다.
- 무거운 선택 의존성(`@rhwp/core`, puppeteer-core, onnxruntime, MCP SDK, commander 등)은 번들에서 뺀다.

**kordoc을 올릴 때 확인할 것**: 새 버전이 다른 CommonJS 패키지를 `createRequire`로 부르는지(`grep -n "createRequire(" node_modules/kordoc/dist/*.js`), 새 zlib 함수를 쓰는지 본 뒤 `npm test`로 확인한다.

브라우저에서 확인된 kordoc 기능: `parse`(HWP 5, HWPX, DOCX), `convertToHwpx`, `markdownToHwpx`, `diffBlocks`/`compare`, `renderHtml`.
브라우저에서 안 되는 것: `validateHwpx`(jszip nodestream 사용. 시험 스크립트에서 Node로만 쓴다), `hwpxToHwp`(rhwp WASM 필요), PDF·OCR·개인정보 마스킹(pdfium, ONNX 필요).

## 알려진 한계

1. **DOCX 부분 서식**: kordoc DOCX 읽기는 문단 안에 굵은 글자가 하나라도 있으면 문단 전체에 `style.bold`를 붙인다(`collectInline`). 작업 스레드가 DOCX를 읽을 때마다(원본과 다시 읽은 DOCX 탭) `applyDocxRuns()`로 런 서식을 다시 붙인다. 서식이 문단 전체에 같으면 `style`, 섞여 있으면 `spans`에 넣어 kordoc HWPX 읽기와 모양을 맞춘다(그래야 비교가 맞는다). 블록은 글자로 짝지으므로 kordoc 글과 런 글이 정확히 같을 때만 바꾼다. 표 칸 안의 글은 아직 손대지 않는다.
2. **DOCX → HWPX 서식 보존의 범위**: `src/convert/docx-to-hwpx.js`가 DOCX XML(document, styles, numbering, theme)을 직접 읽어 HWPX 본문을 쓴다. 런 서식(굵게·기울임·밑줄·취소선·위아래 첨자·크기·글꼴·색), 문단 정렬·들여쓰기·간격·줄 간격, 쪽 나눔, 제목 수준, 표 열 너비·행 높이·병합·세로 정렬·중첩 표·음영·테두리·표 정렬, 쪽 크기·방향·여백, 그림, 머리말·꼬리말(양쪽/홀수/짝수, 쪽 번호), 각주·미주, 문단 테두리·배경, 글상자, 탭 위치와 채움 모양을 옮긴다. 차트와 글 없는 도형은 아직 옮기지 않고 경고만 띄운다. 목록 번호는 "1. ", "• " 같은 글자로 들어간다. Word 줄 간격 1배는 글꼴마다 높이가 달라(맑은 고딕 1.725배, 바탕·굴림·돋움 1.3배) Word에서 잰 표(`LINE`)로 환산한다. 패키지 뼈대(header.xml 기본 글꼴·테두리, secPr)는 `markdownToHwpx`로 만든 것을 쓰고, 실패하면 작업 스레드가 Markdown 경유로 대신 만든다. 알아 둘 점(한글에서 연 결과로 확인):
   - 그림은 `w:drawing`과 옛 `w:pict`/`w:object`(VML)를 읽어 BinData와 `hp:pic`으로 쓴다. 글 사이 그림, 자르기(`imgClip`), 떠 있는 그림(배치·기준·정렬)을 옮긴다. 회전은 빼고 경고한다. 묶은 그림은 크기만 맞춰 나란히 놓는다. 묶음·VML·회전·글 앞/뒤 배치는 샘플이 없어 시험하지 않았다.
   - 한글은 떠 있는 그림의 세로 위치를 그림이 달린 줄부터, Word는 문단 맨 위부터 잰다. 그래서 문단 기준 그림은 문단 맨 앞 런으로 옮긴다.
   - 한글 본문은 위 여백 + 머리말 여백에서 시작한다. HWPX `top`은 Word `header`, HWPX `header`는 Word `top - header`다(아래쪽도 같다).
   - 표 행 높이가 안에 든 그림보다 작게 적혀 있으면 한글이 표를 다음 쪽으로 넘긴다. 그래서 그림 높이를 행 높이에 넣는다.
   - 그림이 든 한 줄짜리 표는 글자처럼 취급(`treatAsChar="1"`)으로 쓴다(`isFigure()`). 떠 있는 표로 두면 쪽에 안 들어갈 때 표만 다음 쪽으로 가고 뒤의 글이 앞서 나온다.
   - 표 음영·테두리: 표 스타일(`w:tblStylePr`의 머리행·줄무늬·첫 열 등, `w:tblLook`으로 켜고 끔) < 표에 직접 준 테두리 < 칸에 직접 준 값 순으로 정한다. 스타일의 글자 서식(머리행 흰 글자 등)도 칸 안 글에 적용한다. 맞닿은 두 칸의 선이 다르면 `settleBorders()`가 하나를 골라 양쪽에 똑같이 쓴다. 두께는 한글이 허용하는 단계 중 가장 가까운 값이다.
   - 표 행 높이: 한글은 칸 마지막 줄 아래의 줄 간격과 문단 뒤 간격을 뺀다. Word와 높이를 맞추려고 그만큼을 칸 여백(`hp:cellMargin`)에 더한다. Word 칸 여백(`w:tblCellMar`, `w:tcMar`)도 여기에 들어간다.
   - 글상자: `wps:wsp`와 옛 VML(`v:textbox`)을 `hp:rect`+`hp:drawText`로 쓴다. 색은 테마 색(`a:schemeClr`)과 도형 스타일까지 푼다. 모서리 둥근 사각형 말고 다른 모양은 사각형이 된다. 묶은 글상자는 배치 없이 나란히 놓인다.
   - 문단 테두리: 한글은 문단 앞뒤 간격까지 테두리 안에 넣는다. 그래서 간격을 테두리 없는 이웃 문단에 준다. 서로 다른 테두리 문단이 맞닿으면 간격 높이의 빈 문단을 넣는다. 같은 테두리가 이어질 때만 `connect="1"`로 쓴다(다른 것과 이어지면 선이 사라진다).
   - 문단 간격: Word는 앞 문단의 뒤 간격과 다음 문단의 앞 간격 중 큰 값만 쓰고 한글은 더한다. `readBody()`가 미리 뺀다(`w:contextualSpacing`도 처리). 한글은 떠 있는 표 바로 뒤 문단의 앞 간격을 무시하므로 표의 `hp:outMargin`으로 옮긴다.
   - 측정하지 않은 글꼴은 한글 1.5, 그 밖은 1.2로 본다. `w:docGrid type="lines"`는 무시한다.
   - 머리말·꼬리말: 구역마다 다르면 마지막 구역 것만, 첫 쪽 전용은 한글에 없어 빼고 각각 경고한다. 첫 쪽만 비운 것은 `hideFirstHeader`/`hideFirstFooter`로 옮긴다. `PAGE`·`NUMPAGES` 필드는 `hp:autoNum`이 된다. 위치 탭(`w:ptab`)은 보통 탭으로 옮기므로 그것으로 좌우를 나눈 머리말은 어긋날 수 있다.
   - 탭: 스타일·목록·문단의 `w:tabs`를 위치별로 합친다(`mergeP()`. `clear`는 지움). 탭 글자가 있는 문단에만 쓴다. Word는 내어쓰기 위치에 자동 탭이 있어 그것도 넣는다. 기본 간격은 `w:defaultTabStop`이다.
   - 한글에서 제목(개요 문단)이 약 8pt 오른쪽에서 시작한다. 원인은 아직 보지 않았다.
   - kordoc DOCX 읽기는 표 안 그림을 문서 끝에 둔다. 그래서 `images.docx` 비교에 왼쪽만 1, 오른쪽만 1이 나온다(파일에는 칸 안에 제대로 들어 있다).
3. **HWP/HWPX → DOCX 서식 보존의 범위**: 런 서식(굵게·기울임·밑줄·취소선·위아래 첨자·크기·글꼴·색·장평·자간), 문단 정렬·들여쓰기·간격·줄 간격, 탭 위치와 채움 모양, 쪽 나눔, 표(열 너비·행 높이·병합·세로 정렬·테두리·음영·칸 여백·중첩 표·표 정렬), 글상자·도형(사각형, 타원, 다각형, 선)·묶음, 표·그림 설명글, 칸 배경 그림, 그림, 머리말·꼬리말(양쪽/홀수/짝수, 첫 쪽 숨김), 쪽 번호 매기기(숨김, 새 번호로 시작), 각주·미주, 구역별 쪽 크기·방향·여백·머리말을 옮긴다. 한글 자동 번호·개요 번호·글머리표는 kordoc HWPX 읽기와 같은 방식으로 세어 글 앞에 "1. ", "가) ", "● " 같은 글자로 넣는다(Word 목록이 아니다. Wingdings 사용자 영역 글머리 부호는 비슷한 유니코드 부호로 바꾼다). 수식, 다단은 아직이다. 각주 부호는 Word가 붙여서 "1)"이 아니라 "1"로, 미주는 "i"로 보인다. 제목 수준은 kordoc이 원본에서 찾은 제목을 글로 짝지어 맞춘다(HWPX에는 개요 문단만 표시된다). 알아 둘 점:
   - 구역: Word는 쪽 번호 숨김·새 번호·머리말 바꾸기를 구역 시작에서만 할 수 있다. 그래서 `readPages()`가 쪽 나눔과 저장된 줄 위치(`vertpos`가 되돌아가는 곳)로 한글의 쪽을 찾고, `toSections()`가 그런 쪽마다 Word 구역을 시작한다. 숨김은 구역의 "첫 쪽 다르게"(`titlePg`)로 쓴다. 한글에서는 쪽 중간에 있는 `newNum`·머리말·`pageHiding`도 그 쪽 전체에 적용되고, 숨긴 쪽도 쪽수에 들어가며, 머리말과 쪽 번호 설정은 다음 구역으로 이어진다(모두 한글 PDF로 확인). 같은 쪽에 같은 종류의 머리말이 둘이면 뒤의 것이 이긴다.
   - 문단 중간에서 시작하는 쪽에는 구역을 만들 수 없어 다음 쪽부터 적용하고(새 번호는 그만큼 더한다) 경고한다. 줄 배치가 없는 문서는 쪽 나눔만 보므로 구역 자리가 어긋날 수 있다. 구역을 홀수·짝수 쪽에서 시작하는 설정(`pageStartsOn`)은 옮기지 않는다.
   - 뒤 구역의 머리말이 비면 빈 머리말을 쓴다. 빼면 Word가 앞 구역 것을 이어 쓴다. `docx` 라이브러리는 가로 방향이면 너비와 높이를 스스로 바꾸므로 세로 기준 값을 넘긴다.
   - 나란한 그림: 한 문단의 "글자처럼 취급" 그림은 줄을 따라 이어지고, 떠 있는 그림은 가로로 겹치지 않고 세로로 겹치면 나란한 것이다(`beside()`). 이런 그림은 문단 하나(`pics`)에 넣는다. 따로 두면 세로로 쌓여 표 행이 몇 배로 커진다. 떠 있는 그림 사이는 탭으로, 글자처럼 취급한 그림 앞의 빈칸은 그대로 옮긴다. 가로로도 겹치는 그림은 쌓아 둔다.
   - 글 사이 그림: 글이 있는 문단의 "글자처럼 취급" 그림은 런(`r.pic`)으로 글 안에 둔다(설명글이 달린 것은 따로). 줄 간격은 "최소"로 쓴다. 고정이면 그림이 잘린다. 한글은 그림 높이의 15%쯤을 글자 밑선 아래로 내리고 Word는 밑선 위에 놓아 그만큼 높아 보인다.
   - 탭(한글 PDF로 잰 값): 위치는 Word처럼 문단 여백이 아니라 글 영역 왼쪽 끝부터 잰다. 오른쪽·가운데·소수점 탭이 글 폭을 넘으면 한글이 오른쪽 끝(오른쪽 여백 안쪽)으로 당기므로 그 값으로 쓴다. 기본 간격은 `secPr`의 `tabStopVal`이다. 채움 이름은 그리는 모양과 다르다. `DASH`·`CIRCLE`이 점선, `DOT`이 짧은 줄이다. Word의 가운뎃점 채움은 HY 글꼴에서 전각이라 듬성해져 `dot`을 쓴다.
   - Word는 내어쓰기 위치에 자동 탭을 두지만 한글은 `autoTabLeft`일 때만 둔다. 호환 옵션(`noTabHangInd`)은 최신 모드에서 듣지 않아, 탭이 있는 한 줄 문단은 내어쓰기를 뺀다. 여러 줄이면 첫 탭이 어긋날 수 있다.
   - HWPX `hp:switch`의 `hp:case`(2016 HwpUnitChar)가 실제 HWPUNIT이고 `hp:default`는 두 배 값이다. 문단 여백·줄 간격은 case를 읽는다.
   - 줄 간격은 한글이 저장한 줄 배치(`hp:lineseg`의 vertsize+spacing)로 고정 간격을 쓴다. 한글은 칸의 마지막 줄 뒤 간격을 빼므로, 칸 끝의 한 줄 문단은 줄 높이만 쓴다. 행의 모든 칸이 한 줄 문단으로만 되어 있고 칸 너비에 여유가 있으면(`oneLine`) 행 높이를 고정(exact)으로 쓴다. 줄 배치가 저장되지 않은 문서(일부 HWP), 여러 줄·표·그림이 든 행은 "최소" 높이다. 고정 높이는 넘친 글을 잘라 내므로 조건을 느슨하게 하지 말 것.
   - Word는 적힌 행 높이에 칸 여백을 더한다(고정이면 위 여백만, 최소면 위아래 여백과 테두리. Word에서 잰 값). 한글 높이에는 여백이 들어 있어 그만큼 뺀다. 내용이 행을 거의 채우는 "최소" 행은 높이를 적지 않는다(`full`). 적으면 Word가 행을 나누지 않고 통째로 다음 쪽으로 넘긴다.
   - 표 열 너비는 칸 너비로 열 경계의 위치를 풀어 구한다. 칸마다 너비가 어긋나면 가장 많은 값을 먼저 쓴다.
   - 표 앞뒤 간격(바깥 여백, 줄 간격, 세로 위치)은 1pt 문단의 뒤 간격으로 넣는다. Word는 쪽 끝에서 이 간격을 버려서 한글과 같아진다. 표로 시작하는 문단의 쪽 나눔도 이 문단이 맡고, 그때는 앞 표의 뒤 간격을 넣지 않는다(쪽을 꽉 채운 표가 넘친다).
   - `breakNonLatinWord`는 이름과 반대다. 저장된 줄 배치로 확인한 결과 `KEEP_WORD`가 글자 단위 줄 나눔, `BREAK_WORD`가 어절 단위다. Word 기본값인 외톨이 줄 방지와 한글·영문·숫자 사이 자동 간격은 끈다.
   - 취소선 모양 `3D`는 선 없음이다. 칸 배경의 그러데이션은 Word 칸에 없어 중간색으로 바꾼다.
   - 줄에 매인 떠 있는 개체는 세로 위치가 500 HWPUNIT 이상이면 그 문단의 글 뒤에, 아니면 앞에 놓는다(`isBelow()`).
   - `hp:curSz`의 0은 "크기를 바꾸지 않음"이다. `hp:sz`, `hp:orgSz` 순으로 읽는다.
   - 묶음 안 개체의 자리는 `hp:renderingInfo`의 행렬을 적힌 순서대로 곱한 것(이동, 묶음 배율·회전, 자기 배율·회전)을 `orgSz` 상자에 적용해 구한다(`placed()`). 회전한 도형은 샘플이 없어 시험하지 않았다.
   - Word는 글상자 안에 도형과 각주를 둘 수 없다. 그런 것이 있거나 곡선·호이면 안의 글을 본문에 풀고 경고한다. 도형의 그림 채우기와 그림자는 옮기지 않는다.
   - Word는 글상자 여백에 걸친 줄을 잘라 내고 한글은 그대로 보인다. 그래서 글 위치에 영향이 없는 쪽 여백을 없앤다.
   - `hp:lineseg`의 줄 높이에는 같은 문단의 표·그림 높이가 들어 있다. 표·그림을 따로 떼어 낸 문단에는 이 값을 쓰지 않고, 글이 없으면 1pt 문단(`thin`)으로 둔다.
   - 한글 글꼴에만 있는 글자는 `plainGlyphs()`가 바꾼다. 네모 숫자(U+F02B1~)는 "[1]", 두 조각으로 된 원 숫자(U+F0289~)는 "⑩". 비교(`lines()`)도 같은 함수를 거친다.
   - 빈 누름틀의 안내문은 한글이 인쇄하지 않으므로 DOCX에 넣지 않는다. kordoc은 HWPX에서 이 글을 읽어서 비교에 왼쪽만으로 나온다.
   - 한글 전용 글꼴(한양견고딕 등)은 Office에 있는 HY 글꼴 이름으로 바꾼다.
   - licbyl 샘플은 한글과 Word 모두 6쪽이다. 확인은 Word COM으로 PDF를 만들어 PyMuPDF로 줄 위치를 비교했다.
   - kordoc DOCX 읽기는 셀 안의 표를 읽지 못해 DOCX 탭 미리보기에서는 중첩 표가 바깥 칸의 글로 보인다(파일에는 표로 들어 있다). 작업 스레드가 경고를 붙인다.
4. **글자 크기 단위**: kordoc은 HWP 5의 `fontSize`를 0.1pt 단위(10pt → 100)로, HWPX와 DOCX는 pt로 준다. `blocksToDocx(blocks, { sourceType })`가 맞춰 준다.
5. **미리보기는 구조 기준**이다. 쪽 배치, 글꼴, 줄 간격은 HWP/HWPX 탭의 "쪽 모양"에서만 보인다. 비교는 구조 보기만 쓴다. 알아 둘 점:
   - rhwp 쪽 수는 줄 배치가 저장된 문서 14개에서 한글과 모두 같았다. 우리가 만든 HWPX에는 줄 배치가 없어 한글보다 0~3쪽 많다(문서 6개). 문서 글꼴이 PC에 없으면 다른 글꼴로 보인다. 빈 누름틀의 안내문을 빨갛게 그린다(한글은 인쇄하지 않는다).
   - DOCX는 쪽 모양이 없다. docx-preview(0.4.1)는 스스로 쪽을 나누지 않고(13쪽 문서가 1쪽) 글상자를 본문에 겹쳐 그려서 쓰지 않기로 했다(2026-12-27).
   - 라이선스 고지는 빌드가 `dist/licenses/rhwp/`에 복사한다. 빼지 말 것.
6. **번들 크기**: `dist/worker.js`가 약 6.8MB(gzip 약 2MB)다. 대부분 kordoc 본체다.
7. `detectFormat()`은 DOCX를 `hwpx`로 표시한다. 형식은 `parse()` 결과의 `fileType`을 쓴다.

## 다음 단계 (우선순위 순)

1. **HWP/HWPX → DOCX 남은 것**: 글과 같은 줄에 있는 표(지금은 문단을 따로 만든다), 다단, 수식.
2. **DOCX → HWPX 남은 서식**: 여러 구역, 묶은 도형의 배치, 차트. 한계 2 참고.
3. **DOCX → HWPX 쪽 늘어남**: 업무계획(plan)을 DOCX로 바꾼 파일은 Word에서 22쪽인데, 다시 HWPX로 바꾸면 한글에서 32쪽이다. 원인은 아직 보지 않았다.
4. **HWP 바이너리 저장**: rhwp가 이미 들어 있다(`src/pages-worker.js`). `exportHwp()`나 kordoc `hwpxToHwp`를 시험해 붙인다.
5. **비교 강화**: `BlockDiff.cellDiffs`로 표 안의 바뀐 칸을 표시하고, "쪽 모양"의 쪽 이미지를 겹쳐 차이를 보여 준다.
6. **PDF 내보내기**.
7. **번들 줄이기**: kordoc에서 쓰는 모듈만 불러오거나, 기능별로 작업 스레드를 나눈다.

## 다음 작업 메모 (2026-12-27 기준)

**지금 상태**: DOCX ↔ HWPX 서식 보존 변환이 양방향으로 동작한다. 마지막 작업은 HWP/HWPX 탭의 "쪽 모양" 보기(rhwp)다. 이어서 할 일은 다음 단계 1이다.

1. **HWP/HWPX → DOCX 쪽 수**(2026-12-24, 공공 문서 10개와 licbyl). 한글 → Word: 보도자료 12 → 13, 업무계획 21 → 22, 전기안전 규제분석 18 → 19, 권고(recommend) 22 → 22, 규제분석(reg) 17 → 17, 화학제품 표시기준 103 → 103(가운데 부분의 쪽 번호는 한글보다 1 작은 곳이 있다), 위임규칙 103 → 106, 시행령 규제분석 74 → 76, licbyl 6 → 6. 자산관리규정(rules) 60 → 60, 정책연구(policy) 1 → 1.
   - 남은 차이: Word에서 둥근 따옴표가 전각으로 그려지고, 빈칸이 좁아 목록 시작 위치가 조금 다르다. 쪽 첫 줄이 한글보다 약 9pt 위에 온다. 업무계획은 한 쪽이 한 줄 넘쳐 1쪽이 늘었다.
2. **표의 행 높이를 고치면** `clip.py`로 잘린 글이 없는지 반드시 확인한다.
3. **실제 문서 샘플 추가**: 가로 방향, 여러 구역, 묶은 그림이 있는 공개 문서를 `samples/`에 넣고 `samples/NOTICE.md`에 출처를 적는다.

**측정 도구** (`scripts/measure/`, 배포에는 들어가지 않는다)
- `get-docs.sh <폴더>`: 공공 문서 10개를 저장소 밖 폴더에 받는다. 이용 조건이 분명하지 않으니 커밋하지 않는다.
- `node scripts/measure/convert.mjs <저장소> <입력> <출력> 파일…`: 변환하고 다시 읽어 글을 비교한다. 지금 기준값(왼쪽만/오른쪽만): press 10/10, plan 36/19, chem 188/5, decree 4/4, recommend 1/1, rules 달라짐 1·왼쪽만 1(같은 쪽의 빈 꼬리말에 밀려 한글도 인쇄하지 않는 꼬리말), 나머지 0. chem은 그림 자리 표시가 대부분이다. 이보다 늘면 글이 빠진 것이다.
- `pages.ps1`: 쪽 수와 PDF. 긴 문서(deleg, chem, decree)는 몇 분 걸리니 폴더를 나눠 배경에서 함께 돌린다.
- `clip.py`: 고정 행 높이로 잘린 글을 찾는다. 지금은 모든 문서가 0이다.

**한글·Word 결과로 확인하는 방법** (Windows, 이 PC에는 한글과 Word가 모두 있다)
- Word: PowerShell `New-Object -ComObject Word.Application` → `Documents.Open` → `ComputeStatistics(2)`(쪽 수) → `SaveAs(경로, 17)`(PDF).
- 한글: `New-Object -ComObject HWPFrame.HwpObject` → `Open(경로, "HWPX", "forceopen:true")` → `PageCount` → `SaveAs(경로, "PDF", "")`. 처음 열 때 보안 확인 창이 뜰 수 있어 사용자가 "허용"을 눌러야 한다.
- 두 PDF는 PyMuPDF(anaconda에 있음)로 줄 위치를 뽑아 비교한다(`page.get_text("dict")`의 line bbox).
- 시험용 HWPX 만들기: 같은 한글 COM 개체로 `HAction.Execute("InsertText", …)`, `Run("BreakPara")`, `Run("PutOutlineNumber"|"PutParaNumber"|"PutBullet")`(켜고 끄기) 뒤 `SaveAs(경로, "HWPX", "")`. 새 문서만 다루면 보안 확인 창이 뜨지 않는다. `samples/numbering.hwpx`를 이렇게 만들었다. 머리말/꼬리말은 `HHeaderFooter.HSet`의 `HeaderFooterCtrlType`(0/1), 각주는 `Run("InsertFootnote")`다. 한글은 content.hpf의 creator·lastsaveby에 Windows 사용자 이름을 넣으니 샘플로 올리기 전에 지운다.
- 브라우저 없이 빠르게 보기: kordoc과 `src/convert/*.js`는 Node에서 바로 불러진다(`convert.mjs` 참고).

## 작업 규칙

- 처리 로직은 작업 스레드에 둔다. 화면 스레드에서 kordoc을 직접 부르지 않는다.
- 새 변환을 추가하면 "만든 파일을 다시 읽어 탭을 만든다"는 원칙을 지키고, `scripts/e2e.mjs`에 검사를 추가한다.
- 사용자 파일을 외부로 보내는 코드(분석, 업로드 등)를 넣지 않는다. 화면에도 "서버로 보내지 않는다"고 적혀 있다.
- 샘플을 추가하면 `samples/NOTICE.md`에 출처를 적고, `src/index.html`의 샘플 메뉴에 넣는다(시험은 메뉴의 샘플을 모두 돈다).
