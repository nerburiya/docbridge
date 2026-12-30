# 문서 브릿지 (docbridge)

설치 없이 브라우저에서 **HWP · HWPX · DOCX** 문서를 열고, 다른 형식으로 바꾸고, 원본과 나란히 비교하는 도구입니다.
서버가 없습니다. 파일은 사용자의 브라우저 안에서만 처리되므로 GitHub Pages 같은 정적 호스팅에 그대로 올릴 수 있습니다.

## 할 수 있는 것

| 열 수 있는 형식 | 만들어지는 탭 |
| --- | --- |
| HWP | 원본 · HWPX(서식 보존 변환) · DOCX(서식 보존 변환) |
| HWPX | 원본 · DOCX(서식 보존 변환) · HWP |
| DOCX | 원본 · HWPX(서식 보존 변환) · HWP |

- **탭 보기**: 문서 하나를 여러 형식으로 바꾼 결과를 탭으로 오가며 봅니다.
- **다시 읽은 결과**: 변환 탭의 미리보기는 실제로 만든 파일을 다시 읽어서 그립니다. 내보낸 파일에서 빠진 내용이 있으면 화면에도 드러납니다.
- **다른 파일과 비교**: 비교 화면에서 파일을 하나 더 열어 수정 전과 수정 후 문서를 비교합니다. HWP와 DOCX처럼 형식이 달라도 됩니다.
- **겹쳐 보기**: 비교 화면에서 두 문서에서 글이 비슷한 쪽끼리 겹쳐, 표 크기나 간격처럼 모양이 달라진 곳을 색으로 보여 줍니다. "다음 차이"는 모양이 다른 다음 쪽으로 갑니다.
- **나란히 비교**: 두 탭을 좌우로 띄우고, 글 내용을 줄 단위로 맞대어 같음 · 달라짐 · 한쪽에만 있음을 색으로 표시합니다. 표에서는 바뀐 칸만 칠합니다(서식 차이는 세지 않습니다). 스크롤이 함께 움직이고 "다음 차이"로 건너뛸 수 있습니다.
- **내려받기**: 탭마다 그 형식의 파일로 저장합니다.

- **HWP로 저장**: HWP 탭에서 "HWP 파일 만들기"를 누르면 HWPX와 같은 내용의 HWP 파일을 만듭니다. "쪽 모양 보기"와 같은 12MB를 씁니다.
- **쪽 모양 보기**: HWP · HWPX · DOCX 탭은 쪽 배치와 글꼴까지 그린 "쪽 모양"으로 열립니다. "구조"를 누르면 글 · 표 · 그림의 구조만 봅니다. DOCX는 HWPX로 바꾼 모양입니다. 처음 한 번 약 12MB를 내려받습니다.
- **고치기**: "쪽 모양"에서 글이나 표의 빈칸을 눌러 오타를 고치고 내용을 채웁니다. 찾아 바꾸기와 되돌리기도 됩니다. 원본은 그대로 두고 "수정본"을 새로 만듭니다. DOCX는 HWPX로 바꿔서 고칩니다.
- **PDF로 저장 · 인쇄**: 어느 탭에서나 쪽 모양 그대로 인쇄합니다. 인쇄 창에서 대상을 "PDF로 저장"으로 고르면 글자를 검색할 수 있는 PDF가 됩니다. DOCX는 HWPX로 바꾼 모양으로 나옵니다.

"구조" 보기와 비교는 문서 구조(글 · 표 · 목록 · 그림) 기준입니다. DOCX의 정확한 쪽 배치는 Word에서 확인하세요.

## 로컬에서 실행

Node.js 20 이상이 필요합니다.

```sh
npm install
npm run dev      # http://127.0.0.1:8000 , 파일을 고치면 다시 빌드
npm run build    # dist/ 에 배포용 파일 생성
npm test         # 헤드리스 Chrome으로 전체 흐름 시험 (빌드 후 실행)
```

`npm test`가 Chrome을 못 찾으면 `CHROME_PATH=/Chrome/실행파일/경로 npm test`로 지정하세요.
`SHOTS=1 npm test`로 실행하면 화면 캡처가 `test-output/`에 저장됩니다.

## GitHub Pages에 올리기

1. 이 폴더를 GitHub 저장소로 올립니다 (기본 브랜치 `main`).
2. 저장소의 **Settings → Pages → Build and deployment → Source**를 **GitHub Actions**로 바꿉니다.
3. `main`에 푸시하면 `.github/workflows/pages.yml`이 빌드해서 배포합니다. 주소는 `https://<계정>.github.io/<저장소>/`입니다.

배포 결과물은 약 42MB입니다(rhwp WASM 30MB, 오픈소스 고지 5MB, kordoc 7MB). 처음 열 때 받는 양은 압축해서 약 2MB이고, rhwp(약 12MB)는 파일을 처음 열 때 받습니다. GitHub Pages 한도(사이트 1GB, 월 대역폭 100GB 소프트 한도) 안에 넉넉히 들어갑니다.
GitHub Pages는 상업용 서비스 운영에는 쓸 수 없으니, 유료화할 계획이면 다른 정적 호스팅으로 옮기세요.

## 폴더 구조

```
src/
  index.html, style.css, app.js   화면 (탭, 비교, 내려받기)
  worker.js                       문서 처리 (Web Worker 안에서 kordoc 실행)
  pages-worker.js                 쪽 모양 그리기 (rhwp WASM)
  convert/docx-writer.js          kordoc 구조 → DOCX (docx 라이브러리)
  render/blocks-html.js           kordoc 구조 → 미리보기 HTML
shims/                            kordoc을 브라우저에서 돌리기 위한 Node 모듈 대체품
samples/                          시험용 문서
scripts/e2e.mjs                   브라우저 자동 시험
build.mjs                         esbuild 빌드 설정
CLAUDE.md                         Claude Code용 프로젝트 안내
```

## 사용한 오픈소스

- [kordoc](https://github.com/chrisryugj/kordoc) (MIT) — HWP · HWPX · DOCX 읽기, HWPX 쓰기, 문서 비교
- [rhwp](https://github.com/edwardkim/rhwp) (MIT) — HWP · HWPX 쪽 모양 그리기, HWP 쓰기. 안에 든 오픈소스 고지는 배포 결과물의 `licenses/rhwp/`에 있습니다
- [docx](https://github.com/dolanmiu/docx) (MIT) — DOCX 쓰기
- [fflate](https://github.com/101arrowz/fflate), [pako](https://github.com/nodeca/pako) — 브라우저용 압축 해제

라이선스는 아직 정하지 않았습니다. 공개 저장소로 올릴 거라면 `LICENSE` 파일을 추가하세요.
