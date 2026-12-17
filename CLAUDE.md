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
  - `open`: 원본을 `parse()`하고, 형식별로 변환한 뒤, **만든 파일을 다시 `parse()`해서** 그 블록으로 탭을 만든다. 미리보기가 실제 내보낼 파일 내용과 같도록 하려는 것이다. 이 원칙은 지킨다.
  - `diff`: `forDiff()`로 목록 표현 차이(목록 항목 ↔ "- " 문단)를 정규화한 뒤 kordoc `diffBlocks`로 비교하고, 블록 위치(index) 쌍을 돌려준다.
- `src/convert/docx-writer.js`: kordoc IRBlock[] → DOCX. kordoc에는 DOCX 쓰기 기능이 없어서 직접 만들었다. 제목, 문단 서식(굵게·기울임·밑줄·취소선), 목록, 병합 셀과 셀 안의 표, 그림을 옮긴다. 쪽 설정은 한글 기본값에 가까운 A4다.
- `src/convert/docx-to-hwpx.js`: DOCX → HWPX 서식 보존 변환. DOCX XML을 직접 읽고(작은 XML 읽기 함수 포함, 작업 스레드에는 DOMParser가 없다) HWPX 본문과 글자·문단 모양을 쓴다. 범위는 "알려진 한계" 2.
- `src/render/blocks-html.js`: IRBlock[] → 미리보기 HTML. 최상위 블록마다 `.blk[data-i]`로 감싸 비교 표시에 쓴다.
- `build.mjs`: 앱(`app.js`)과 작업 스레드(`worker.js`)를 따로 번들링한다. Node 모듈 대체는 작업 스레드에만 적용한다.

## kordoc을 브라우저에서 돌리는 방법

kordoc(4.25.97, 버전 고정)은 Node 전용으로 배포된다. `build.mjs`가 Node 내장 모듈을 다음처럼 바꾼다.

- `zlib` → `shims/zlib.js`: fflate로 동기 압축·해제. kordoc이 HWP 스트림 끝 손상을 검사할 때 쓰는 `inflateRawSync(data, { info: true })`는 소비한 입력 바이트 수(`engine.bytesWritten`)가 필요해서 이 경우만 pako로 처리한다. 이걸 빼면 HWP 5 DocInfo를 못 읽는다.
- `module` → `shims/module.js`: kordoc이 `createRequire(import.meta.url)("cfb")`를 쓰므로 cfb를 돌려주는 가짜 require.
- `buffer`, `path`, `util`, `events`, `stream`, `process` → npm 브라우저 대체 패키지.
- 그 밖의 Node 전용 모듈(`fs`, `child_process`, `net` 등) → `shims/stub.cjs`: 불러오기는 되지만 호출하면 오류. esbuild가 이름 있는 import를 연결할 수 있게 `ownKeys`로 이름 목록을 노출한다.
- 무거운 선택 의존성(puppeteer-core, onnxruntime, MCP SDK, commander 등)은 번들에서 뺀다.

**kordoc을 올릴 때 확인할 것**: 새 버전이 다른 CommonJS 패키지를 `createRequire`로 부르는지(`grep -n "createRequire(" node_modules/kordoc/dist/*.js`), 새 zlib 함수를 쓰는지 본 뒤 `npm test`로 확인한다.

브라우저에서 확인된 kordoc 기능: `parse`(HWP 5, HWPX, DOCX), `convertToHwpx`, `markdownToHwpx`, `diffBlocks`/`compare`, `renderHtml`.
브라우저에서 안 되는 것: `validateHwpx`(jszip nodestream 사용. 시험 스크립트에서 Node로만 쓴다), `hwpxToHwp`(rhwp WASM 필요), PDF·OCR·개인정보 마스킹(pdfium, ONNX 필요).

## 알려진 한계

1. **DOCX 부분 서식**: kordoc DOCX 읽기는 문단 안에 굵은 글자가 하나라도 있으면 문단 전체에 `style.bold`를 붙인다(`collectInline`). 그래서 DOCX 원본 미리보기에서 문단 전체가 굵게 보이고, 원본 ↔ HWPX 비교에서 그 문단이 "달라짐"으로 나온다(HWPX 쪽이 맞다). `docx-to-hwpx.js`의 `readDocx()`가 이미 런 단위로 읽으므로 이것으로 spans를 만들면 된다.
2. **DOCX → HWPX 서식 보존의 범위**: `src/convert/docx-to-hwpx.js`가 DOCX XML(document, styles, numbering, theme)을 직접 읽어 HWPX 본문을 쓴다. 런 서식(굵게·기울임·밑줄·취소선·크기·글꼴·색), 문단 정렬·들여쓰기·간격·줄 간격, 쪽 나눔, 제목 수준, 표 열 너비·행 높이·병합·세로 정렬·중첩 표, 쪽 크기·방향·여백을 옮긴다. 그림·글상자는 아직 옮기지 않고 경고만 띄운다. 셀 음영, 실선 외 테두리, 머리말·꼬리말, 각주도 아직이다. 목록 번호는 "1. ", "• " 같은 글자로 들어간다. Word 줄 간격 1배(240)는 한글 160%로 비례 환산한다(실측 보정 필요). 패키지 뼈대(header.xml 기본 글꼴·테두리, secPr)는 `markdownToHwpx`로 만든 것을 쓰고, 실패하면 작업 스레드가 Markdown 경유로 대신 만든다.
3. **kordoc DOCX 읽기는 셀 안의 표를 읽지 못하고, 빈 열을 없앤다**: HWP → DOCX 파일에는 중첩 표가 들어 있지만(LibreOffice로 확인함) DOCX 탭 미리보기에서는 빠져 보인다. 작업 스레드가 이 경우 경고를 붙인다.
4. **글자 크기 단위**: kordoc은 HWP 5의 `fontSize`를 0.1pt 단위(10pt → 100)로, HWPX와 DOCX는 pt로 준다. `blocksToDocx(blocks, { sourceType })`가 맞춰 준다.
5. **미리보기는 구조 기준**이다. 쪽 배치, 글꼴, 줄 간격은 보여 주지 않는다.
6. **번들 크기**: `dist/worker.js`가 약 6.8MB(gzip 약 2MB)다. 대부분 kordoc 본체다.
7. `detectFormat()`은 DOCX를 `hwpx`로 표시한다. 형식은 `parse()` 결과의 `fileType`을 쓴다.

## 다음 단계 (우선순위 순)

1. **DOCX → HWPX 남은 서식**: 그림(BinData + `hp:pic`), 셀 음영·테두리, 머리말·꼬리말. 한계 2 참고.
2. **DOCX 런 단위 서식 읽기**: 한계 1을 해결한다. DOCX의 `word/document.xml`에서 `w:r`/`w:rPr`를 직접 읽어 spans를 만든다.
3. **정밀 미리보기 탭**: HWP/HWPX는 rhwp(`@rhwp/core`, Rust+WASM, Canvas/SVG 렌더), DOCX는 docx-preview로 실제 쪽 모양을 그린다. 무거우니 탭을 열 때 불러온다(lazy load).
4. **HWP 바이너리 저장**: kordoc `hwpxToHwp`는 rhwp WASM(풀면 약 32MB)이 필요하다. lazy load로 붙인다.
5. **비교 강화**: `BlockDiff.cellDiffs`로 표 안의 바뀐 칸을 표시하고, 정밀 미리보기가 생기면 쪽 이미지를 겹쳐 차이를 보여 준다.
6. **PDF 내보내기**.
7. **번들 줄이기**: kordoc에서 쓰는 모듈만 불러오거나, 기능별로 작업 스레드를 나눈다.

## 작업 규칙

- 처리 로직은 작업 스레드에 둔다. 화면 스레드에서 kordoc을 직접 부르지 않는다.
- 새 변환을 추가하면 "만든 파일을 다시 읽어 탭을 만든다"는 원칙을 지키고, `scripts/e2e.mjs`에 검사를 추가한다.
- 사용자 파일을 외부로 보내는 코드(분석, 업로드 등)를 넣지 않는다. 화면에도 "서버로 보내지 않는다"고 적혀 있다.
- 샘플을 추가하면 `samples/NOTICE.md`에 출처를 적고, `src/index.html`의 샘플 메뉴에 넣는다(시험은 메뉴의 샘플을 모두 돈다).
