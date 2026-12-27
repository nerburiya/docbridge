// Draws HWP/HWPX pages with rhwp (Rust + WASM). Started only when the user asks
// for the page view, because the WASM is about 12 MB to download.
//   {id, cmd:"open", bytes} -> [{width, height}, …] in px, one per page
//   {id, cmd:"page", i}     -> SVG text of page i of the open document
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
  page: ({ i }) => doc.renderPageSvg(i),
};

self.onmessage = async ({ data }) => {
  try {
    self.postMessage({ id: data.id, ok: true, result: await commands[data.cmd](data) });
  } catch (e) {
    self.postMessage({ id: data.id, ok: false, error: e?.message || String(e) });
  }
};
