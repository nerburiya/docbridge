// All document work runs here, off the UI thread.
// Messages in:  { id, cmd: "open", name, bytes } | { id, cmd: "diff", a, b }
//             | { id, cmd: "other", doc, name, bytes }: a second file to compare with
//             | { id, cmd: "pages", key }: a DOCX tab as HWPX, whose pages can be drawn
//             | { id, cmd: "hwp", doc, bytes, warnings }: finish the HWP tab with the file pages-worker.js made
// Messages out: { id, ok: true, result } | { id, ok: false, error }

import "../shims/jszip.js";
import { parse, convertToHwpx, markdownToHwpx, VERSION } from "kordoc";
import { blocksToDocx } from "./convert/docx-writer.js";
import { docxToHwpx, applyDocxRuns } from "./convert/docx-to-hwpx.js";
import { hwpxToDocx, withoutPrompts } from "./convert/hwpx-to-docx.js";
import { compareBlocks } from "./compare.js";
import { locate } from "./locate.js";

const MIME = {
  hwp: "application/x-hwp",
  hwpx: "application/hwp+zip",
  docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
};

let current = null; // { id, tabs: Map<key, tab> }

const ab = (u8) => u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength);
const now = () => performance.now();

// Every tab is built from the bytes of a real output file, parsed again,
// so what the viewer shows is what the exported file actually contains.
// Borderless layout tables stay tables, as they are in the file: by default kordoc
// turns them into paragraphs for HWP/HWPX only, joining the cells of a row into one line.
async function reread(bytes) {
  const r = await parse(ab(withoutPrompts(bytes)), { layoutTables: "keep", keepTrailingEmptyCols: true });
  if (!r.success) throw new Error(r.error || "다시 읽기 실패");
  // GIF and the like stay as they are, which every format here can hold; kordoc would rather make them PNG with sharp
  r.warnings = r.warnings?.filter((w) => !/'sharp'/.test(w.message));
  if (r.fileType === "docx") runsOrWarn(bytes, r);
  return r;
}

// kordoc reads DOCX formatting per paragraph; put back per-run formatting
function runsOrWarn(bytes, r) {
  try { applyDocxRuns(bytes, r.blocks, r.images); } catch (e) {
    (r.warnings ||= []).push(`글자 단위 서식을 읽지 못했습니다: ${e?.message || e}`);
  }
}

async function makeTab(key, label, ext, produce) {
  const t0 = now();
  try {
    const { bytes, mode, warnings = [], note } = await produce();
    const re = await reread(bytes);
    return {
      key, label, ext, mime: MIME[ext], bytes, mode, note,
      blocks: re.blocks,
      warnings: [...warnings, ...(re.warnings || []).map((w) => w.message || String(w))],
      ms: Math.round(now() - t0),
    };
  } catch (e) {
    return { key, label, ext, error: String(e?.message || e), ms: Math.round(now() - t0) };
  }
}

async function open(id, name, bytes) {
  const t0 = now();
  const src = await parse(ab(bytes));
  if (!src.success) throw new Error(`${name}: 읽을 수 없습니다 (${src.error})`);
  const type = src.fileType; // trust parse(), detectFormat() reports DOCX as hwpx
  // Markdown and heading detection read better with layout tables unfolded (src); tabs show the file as it is
  const shown = await reread(bytes);
  const base = name.replace(/\.[^.]+$/, "");
  const tabs = [];

  tabs.push({
    key: "original", label: `원본 (${type.toUpperCase()})`, ext: type, mime: MIME[type] || "application/octet-stream",
    bytes, blocks: shown.blocks, original: true,
    warnings: (shown.warnings || []).map((w) => w.message || String(w)), ms: Math.round(now() - t0),
  });

  let hwpx = type === "hwpx" ? bytes : null; // formatted HWPX, the source of the DOCX tab
  if (type === "hwp") {
    tabs.push(await makeTab("hwpx", "HWPX", "hwpx", async () => {
      const r = await convertToHwpx(bytes);
      if (r.mode === "preserve") hwpx = r.data;
      return { bytes: r.data, mode: r.mode, warnings: r.warnings, note: r.mode === "preserve" ? "서식 보존 변환" : "글·표만 옮김" };
    }));
  }
  if (type === "hwp" || type === "hwpx") {
    tabs.push(await makeTab("docx", "DOCX", "docx", async () => {
      const failed = [];
      if (hwpx) {
        try {
          const headings = src.blocks.filter((b) => b.type === "heading").map((b) => ({ text: b.text, level: b.level }));
          const r = await hwpxToDocx(hwpx, { title: base, headings });
          return { bytes: r.data, note: "서식 보존 변환(docbridge)", warnings: r.warnings };
        } catch (e) {
          failed.push(`서식 보존 변환에 실패해 구조 변환으로 만들었습니다: ${e?.message || e}`);
        }
      }
      return { bytes: new Uint8Array(await blocksToDocx(src.blocks, { title: base, sourceType: type })), note: "구조 변환(docbridge)", warnings: failed };
    }));
  }
  if (type === "docx") {
    tabs.push(await makeTab("hwpx", "HWPX", "hwpx", async () => {
      try {
        const r = await docxToHwpx(bytes);
        numbered.set(tabs[0], r.pictures);
        if (r.equations) tabs[0].warnings.push(`이 화면과 PDF에는 수식 ${r.equations}개가 보이지 않습니다. 원본 파일은 그대로지만 "고치기"로 만든 수정본에는 수식이 빠집니다.`);
        if (r.columns > 1) tabs[0].warnings.push(`이 화면에서는 ${r.columns}단 배치가 1단으로 보입니다. 원본 파일은 그대로입니다.`); // its pages are those of the HWPX
        return { bytes: r.data, warnings: r.warnings, note: "서식 보존 변환(docbridge)" };
      } catch (e) {
        return {
          bytes: new Uint8Array(await markdownToHwpx(src.markdown)), note: "Markdown 경유 변환(kordoc 기본 서식)",
          warnings: [`서식 보존 변환에 실패해 Markdown 경유로 만들었습니다: ${e?.message || e}`],
        };
      }
    }));
  }

  // Made when the user asks: it needs the 12 MB of pages-worker.js
  const from = tabs.find((t) => t.ext === "hwpx" && t.bytes);
  if (type !== "hwp" && from) tabs.push({ key: "hwp", label: "HWP", ext: "hwp", from: from.key, pending: true });


  current = { id, tabs: new Map(tabs.map((t) => [t.key, t])) };
  return { id, name, base, type, version: VERSION, totalMs: Math.round(now() - t0), tabs };
}

async function addOther({ doc, name, bytes }) {
  const r = await reread(new Uint8Array(bytes));
  if (current?.id !== doc) throw new Error("다른 문서를 열었습니다");
  const tab = { key: "other", label: name, ext: r.fileType, bytes: new Uint8Array(bytes), blocks: r.blocks };
  current.tabs.set("other", tab);
  return tab;
}

async function addHwp({ doc, bytes, warnings }) {
  if (current?.id !== doc) throw new Error("다른 문서를 열었습니다");
  const { from } = current.tabs.get("hwp"), src = current.tabs.get(from);
  const tab = await makeTab("hwp", "HWP", "hwp", async () => ({ bytes: new Uint8Array(bytes), note: "HWPX를 HWP로 저장(rhwp)", warnings: [...(src.original ? [] : src.warnings), ...warnings] }));
  if (tab.error) throw new Error(tab.error);
  if (current?.id === doc) current.tabs.set("hwp", tab);
  return tab;
}

// How a picture looks, whatever its file: the mean colours of 64 x 64 parts of it on white paper (see compare.js)
async function look({ data, mimeType }) {
  let bmp;
  try { bmp = await createImageBitmap(new Blob([data], { type: mimeType })); } catch { return null; } // WMF, EMF, TIFF
  const N = 64, K = 8, ctx = new OffscreenCanvas(N * K, N * K).getContext("2d", { willReadFrequently: true });
  ctx.fillStyle = "#fff";
  ctx.fillRect(0, 0, N * K, N * K);
  ctx.imageSmoothingQuality = "high";
  ctx.drawImage(bmp, 0, 0, N * K, N * K);
  const px = ctx.getImageData(0, 0, N * K, N * K).data, grid = new Float32Array(N * N * 3), ratio = bmp.width / bmp.height;
  bmp.close();
  for (let i = 0; i < px.length; i += 4) {
    const x = (i / 4) % (N * K), y = (i / 4 - x) / (N * K), at = ((y >> 3) * N + (x >> 3)) * 3;
    for (let c = 0; c < 3; c++) grid[at + c] += px[i + c] / (K * K);
  }
  return { grid, ratio };
}

// Made from the DOCX file itself, so the pages show what is in it and not what it was made from
const drawable = new WeakMap(); // tab -> HWPX bytes
const numbered = new WeakMap(); // DOCX tab -> numbers of its pictures in the HWPX drawn for it
async function pagesOf(key) {
  const tab = current?.tabs.get(key);
  if (tab?.ext !== "docx" || !tab.bytes) throw new Error("이 형식은 쪽 모양을 그릴 수 없습니다");
  if (!drawable.has(tab)) {
    const { data, pictures } = await docxToHwpx(tab.bytes, { preview: true });
    drawable.set(tab, data);
    numbered.set(tab, pictures);
  }
  return drawable.get(tab);
}

function diff(aKey, bKey) {
  const a = current?.tabs.get(aKey), b = current?.tabs.get(bKey);
  if (!a?.blocks || !b?.blocks) throw new Error("비교할 수 없는 탭입니다");
  return compareBlocks(a.blocks, b.blocks, look);
}

self.onmessage = async (ev) => {
  const { id, cmd } = ev.data;
  try {
    let result;
    if (cmd === "open") result = await open(id, ev.data.name, new Uint8Array(ev.data.bytes));
    else if (cmd === "diff") result = await diff(ev.data.a, ev.data.b);
    else if (cmd === "locate") { // where the places of a difference are on the drawn pages
      const tab = current?.tabs.get(ev.data.key);
      if (!tab?.blocks) throw new Error("비교할 수 없는 탭입니다");
      result = locate(tab.blocks, ev.data.pages, ev.data.places, numbered.get(tab));
    }
    else if (cmd === "other") result = await addOther(ev.data);
    else if (cmd === "pages") result = await pagesOf(ev.data.key);
    else if (cmd === "hwp") result = await addHwp(ev.data);
    else throw new Error("unknown command " + cmd);
    self.postMessage({ id, ok: true, result });
  } catch (e) {
    self.postMessage({ id, ok: false, error: String(e?.message || e) });
  }
};
self.postMessage({ ready: true, version: VERSION });
