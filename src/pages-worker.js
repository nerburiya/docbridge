// Draws HWP/HWPX pages and writes HWP files with rhwp (Rust + WASM). Started only when
// the user asks for one of the two, because the WASM is about 12 MB to download.
//   {id, cmd:"open", bytes} -> [{width, height}, …] in px, one per page
//   {id, cmd:"page", i}     -> SVG text of page i of the open document
//   {id, cmd:"hwp", bytes}  -> {bytes, warnings}: the HWPX file as HWP 5; the open document stays
import init, { HwpDocument } from "@rhwp/core";

// rhwp asks for text widths while it lays out lines
const ctx = new OffscreenCanvas(1, 1).getContext("2d");
let font = "";
globalThis.measureTextWidth = (f, text) => {
  if (f !== font) { ctx.font = f; font = f; }
  return ctx.measureText(text).width;
};

const ready = init({ module_or_path: new URL("./rhwp_bg.wasm", import.meta.url) });
ready.catch(() => {}); // reported by the open that waits for it
let doc = null;

const LOSS = { binaryContentEmptied: "첨부 내용이 비었습니다", controlOmitted: "개체가 빠졌습니다", metadataReduced: "속성이 줄었습니다" };

const commands = {
  async open({ bytes }) {
    await ready;
    doc?.free();
    doc = null;
    doc = new HwpDocument(new Uint8Array(bytes));
    return Array.from({ length: doc.pageCount() }, (_, i) => {
      const { width, height } = JSON.parse(doc.getPageInfo(i));
      return { width, height };
    });
  },
  // Korean text whose font is missing: Word and Hangul take Batang, rhwp Malgun Gothic.
  // rhwp places every letter by itself; 6️⃣ needs its digit and frame in one text
  page: ({ i }) => doc.renderPageSvg(i)
    .replace(/(font-family="&apos;(?![^&]*(?:Gothic|Dotum|Gulim|HCR|Haansoft|Sans KR|Pretendard))[ -%'-~]+&apos;,)(?=&apos;Malgun Gothic&apos;)/gi, "$1&apos;Batang&apos;,&apos;바탕&apos;,")
    .replace(/(<text[^>]*?)(?: textLength="[^"]*" lengthAdjust="\w+")?>([0-9#*])<\/text>\s*<text[^>]*>\u20e3<\/text>/g, "$1>$2\u20e3</text>"),
  async hwp({ bytes }) {
    await ready;
    const d = new HwpDocument(new Uint8Array(bytes));
    try {
      const out = d.exportHwpWithReport();
      const losses = JSON.parse(out.contentLoss()).losses ?? [];
      const warnings = [...new Set(losses.map((l) => `HWP로 저장하면서 ${LOSS[l.code] ?? l.code}${l.subject ? ` (${l.subject})` : ""}`))];
      return { bytes: out.takeBytes(), warnings };
    } finally { d.free(); }
  },
};

self.onmessage = async ({ data }) => {
  try {
    self.postMessage({ id: data.id, ok: true, result: await commands[data.cmd](data) });
  } catch (e) {
    self.postMessage({ id: data.id, ok: false, error: e?.message || String(e) });
  }
};
