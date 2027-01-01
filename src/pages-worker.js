// Draws HWP/HWPX pages and writes HWP files with rhwp (Rust + WASM). Started only when
// the user asks for one of the two, because the WASM is about 12 MB to download.
//   {id, cmd:"open", bytes} -> [{width, height}, …] in px, one per page
//   {id, cmd:"page", i}     -> SVG text of page i of the open document
//   Both take right: true for a second document beside it, which is only looked at; opening the first closes it
//   {id, cmd:"pair"}        -> [[page, page beside it], …], null where there is none
//   {id, cmd:"layout", right} -> [{runs, images}, …]: where the text and pictures of each page are (see locate.js)
//   {id, cmd:"hwp", bytes}  -> {bytes, warnings}: the HWPX file as HWP 5; the open document stays
// Changing the open document (its bytes in the page stay as they were):
//   {id, cmd:"hit", i, x, y}        -> {at, text} of the paragraph there, or null for headers, footers and notes
//   {id, cmd:"edit", at, text}      -> sizes of the pages as for "open"
//   {id, cmd:"replace", find, text} -> {count, pages}
//   {id, cmd:"undo"}                -> {left, edits, pages}: steps that can still be undone, changes that remain
//   {id, cmd:"save", ext}           -> {bytes, warnings}
import init, { HwpDocument } from "@rhwp/core";
import { pairPages } from "./pair-pages.js";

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
let beside = null;
let undo = []; // snapshots, the latest last
let edits = 0; // changes in the document; more than there are snapshots after a long session

const LOSS = { binaryContentEmptied: "첨부 내용이 비었습니다", controlOmitted: "개체가 빠졌습니다", metadataReduced: "속성이 줄었습니다" };

const sizes = (d = doc) => Array.from({ length: d.pageCount() }, (_, i) => {
  const { width, height } = JSON.parse(d.getPageInfo(i));
  return { width, height };
});
const texts = (d) => Array.from({ length: d.pageCount() }, (_, i) => JSON.parse(d.getPageTextLayout(i)).runs.map((r) => r.text).join(""));
// Every picture drawn on a page, also those in groups and behind table cells, with the number of its file
function picturesOn(d, i) {
  const out = [];
  if (!JSON.parse(d.getPageSourceImageKeys(i)).keys.length) return out;
  const walk = (o) => {
    if (o.type === "image") {
      const file = Number(/^bin:\d+:(\d+):/.exec(o.sourceImageKey)?.[1]), { x, y, width: w, height: h } = o.bbox;
      if (file) out.push({ file, x, y, w, h });
    }
    for (const v of Object.values(o)) if (v && typeof v === "object") walk(v);
  };
  walk(JSON.parse(d.getPageLayerTreeWithProfile(i, "screen", true, true)));
  return out;
}
const written = (out) => {
  const losses = JSON.parse(out.contentLoss()).losses ?? [];
  const warnings = [...new Set(losses.map((l) => `저장하면서 ${LOSS[l.code] ?? l.code}${l.subject ? ` (${l.subject})` : ""}`))];
  return { bytes: out.takeBytes(), warnings };
};

// A paragraph: { s: section, p: paragraph, path } where path leads into table cells and text boxes
const textAt = ({ s, p, path }) => (path
  ? doc.getTextInCellByPath(s, p, path, 0, doc.getCellParagraphLengthByPath(s, p, path))
  : doc.getTextRange(s, p, 0, doc.getParagraphLength(s, p)));

// All of a change or nothing of it
function change(fn) {
  const id = doc.saveSnapshot();
  try {
    const r = fn();
    undo.push(id);
    edits++;
    if (undo.length > 20) doc.discardSnapshot(undo.shift()); // each is a copy of the document
    return r;
  } catch (e) {
    doc.restoreSnapshot(id);
    doc.discardSnapshot(id);
    throw e;
  }
}

const commands = {
  async open({ bytes, right }) {
    await ready;
    beside?.free();
    beside = null;
    if (right) return sizes(beside = new HwpDocument(new Uint8Array(bytes)));
    doc?.free();
    doc = null;
    undo = [];
    edits = 0;
    doc = new HwpDocument(new Uint8Array(bytes));
    return sizes();
  },
  layout: ({ right }) => {
    const d = right ? beside : doc;
    return Array.from({ length: d.pageCount() }, (_, i) => ({
      runs: JSON.parse(d.getPageTextLayout(i)).runs.map(({ text, x, y, w, h, secIdx, paraIdx, parentParaIdx, charStart, cellPath }) => ({ text, x, y, w, h, secIdx, paraIdx, parentParaIdx, charStart, cellPath })),
      images: picturesOn(d, i),
    }));
  },
  pair: () => pairPages(texts(doc), texts(beside)),
  hit({ i, x, y }) {
    if (JSON.parse(doc.hitTestHeaderFooter(i, x, y)).hit || JSON.parse(doc.hitTestFootnote(i, x, y)).hit) return null;
    const h = JSON.parse(doc.hitTest(i, x, y));
    const at = h.cellPath ? { s: h.sectionIndex, p: h.parentParaIndex, path: JSON.stringify(h.cellPath) } : { s: h.sectionIndex, p: h.paragraphIndex };
    return { at, text: textAt(at) };
  },
  // Only what differs is replaced, so the rest keeps its formatting, and the new letters take that of the old
  edit({ at, text }) {
    const { s, p, path } = at, a = [...textAt(at)], b = [...text]; // rhwp counts code points
    let from = 0, end = 0;
    while (from < a.length && from < b.length && a[from] === b[from]) from++;
    while (end < a.length - from && end < b.length - from && a.at(-1 - end) === b.at(-1 - end)) end++;
    const gone = a.length - from - end, add = b.slice(from, b.length - end).join("");
    if (gone || add) change(() => {
      if (gone) path ? doc.deleteTextInCellByPath(s, p, path, from, gone) : doc.deleteText(s, p, from, gone);
      if (add) path ? doc.insertTextInCellByPath(s, p, path, from, add) : doc.insertText(s, p, from, add);
      if (textAt(at) !== text) throw new Error("고친 글이 문서에 그대로 들어가지 않았습니다");
    });
    return sizes();
  },
  replace({ find, text }) {
    const count = change(() => JSON.parse(doc.replaceAll(find, text, true)).count + JSON.parse(doc.replaceAllInNotesHeaders(find, text, true)).count);
    if (!count) { doc.discardSnapshot(undo.pop()); edits--; }
    return { count, pages: sizes() };
  },
  undo() {
    const id = undo.pop();
    if (id !== undefined) { doc.restoreSnapshot(id); doc.discardSnapshot(id); edits--; }
    return { left: undo.length, edits, pages: sizes() };
  },
  save: ({ ext }) => written(ext === "hwp" ? doc.exportHwpWithReport() : doc.exportHwpxWithReport()),
  // Korean text whose font is missing: Word and Hangul take Batang, rhwp Malgun Gothic.
  // rhwp places every letter by itself; 6️⃣ needs its digit and frame in one text
  page: ({ i, right }) => (right ? beside : doc).renderPageSvg(i)
    .replace(/(font-family="&apos;(?![^&]*(?:Gothic|Dotum|Gulim|HCR|Haansoft|Sans KR|Pretendard))[ -%'-~]+&apos;,)(?=&apos;Malgun Gothic&apos;)/gi, "$1&apos;Batang&apos;,&apos;바탕&apos;,")
    .replace(/(<text[^>]*?)(?: textLength="[^"]*" lengthAdjust="\w+")?>([0-9#*])<\/text>\s*<text[^>]*>\u20e3<\/text>/g, "$1>$2\u20e3</text>"),
  async hwp({ bytes }) {
    await ready;
    const d = new HwpDocument(new Uint8Array(bytes));
    try {
      const { bytes: made, warnings } = written(d.exportHwpWithReport());
      return { bytes: made, warnings: warnings.map((w) => `HWP로 ${w}`) };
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
