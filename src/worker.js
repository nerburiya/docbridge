// All document work runs here, off the UI thread.
// Messages in:  { id, cmd: "open", name, bytes } | { id, cmd: "diff", a, b }
//             | { id, cmd: "hwp", doc, bytes, warnings }: finish the HWP tab with the file pages-worker.js made
// Messages out: { id, ok: true, result } | { id, ok: false, error }

import { parse, convertToHwpx, markdownToHwpx, diffBlocks, VERSION } from "kordoc";
import { blocksToDocx } from "./convert/docx-writer.js";
import { docxToHwpx, applyDocxRuns } from "./convert/docx-to-hwpx.js";
import { hwpxToDocx, plainGlyphs } from "./convert/hwpx-to-docx.js";

const MIME = {
  hwp: "application/x-hwp",
  hwpx: "application/hwp+zip",
  docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  md: "text/markdown;charset=utf-8",
};

let current = null; // { id, tabs: Map<key, tab> }

const ab = (u8) => u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength);
const now = () => performance.now();

// Every tab is built from the bytes of a real output file, parsed again,
// so what the viewer shows is what the exported file actually contains.
// Borderless layout tables stay tables, as they are in the file: by default kordoc
// turns them into paragraphs for HWP/HWPX only, joining the cells of a row into one line.
async function reread(bytes) {
  const r = await parse(ab(bytes), { layoutTables: "keep" });
  if (!r.success) throw new Error(r.error || "다시 읽기 실패");
  if (r.fileType === "docx") runsOrWarn(bytes, r);
  return r;
}

// kordoc reads DOCX formatting per paragraph; put back per-run formatting
function runsOrWarn(bytes, r) {
  // DOCX image blocks only name their file; the preview needs the data on the block, as in HWPX
  const images = new Map((r.images || []).map((i) => [i.filename, i]));
  for (const b of r.blocks) if (b.type === "image") b.imageData ??= images.get(b.text);
  try { applyDocxRuns(bytes, r.blocks); } catch (e) {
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

function hasNestedTable(blocks) {
  return blocks.some((b) => b.table?.cells?.some((row) => row.some((c) => c.blocks?.some((x) => x.type === "table" || hasNestedTable([x])))));
}

async function open(id, name, bytes) {
  const t0 = now();
  const src = await parse(ab(bytes));
  if (!src.success) throw new Error(`${name}: 읽을 수 없습니다 (${src.error})`);
  const type = src.fileType; // trust parse(), detectFormat() reports DOCX as hwpx
  if (type === "docx") runsOrWarn(bytes, src);
  // Markdown and heading detection read better with layout tables unfolded (src); tabs show the file as it is
  const shown = type === "docx" ? src.blocks : (await reread(bytes)).blocks;
  const base = name.replace(/\.[^.]+$/, "");
  const tabs = [];

  tabs.push({
    key: "original", label: `원본 (${type.toUpperCase()})`, ext: type, mime: MIME[type] || "application/octet-stream",
    bytes, blocks: shown, original: true,
    warnings: (src.warnings || []).map((w) => w.message || String(w)), ms: Math.round(now() - t0),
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
      const nested = hasNestedTable(shown)
        ? ["표 안의 표는 DOCX 파일에 표로 들어 있지만, 미리보기에 쓰는 kordoc DOCX 읽기가 셀 안의 표를 읽지 못해 여기서는 바깥 칸의 글로 보입니다."]
        : [];
      if (hwpx) {
        try {
          const headings = src.blocks.filter((b) => b.type === "heading").map((b) => ({ text: b.text, level: b.level }));
          const r = await hwpxToDocx(hwpx, { title: base, headings });
          return { bytes: r.data, note: "서식 보존 변환(docbridge)", warnings: [...nested, ...r.warnings] };
        } catch (e) {
          nested.push(`서식 보존 변환에 실패해 구조 변환으로 만들었습니다: ${e?.message || e}`);
        }
      }
      return { bytes: new Uint8Array(await blocksToDocx(src.blocks, { title: base, sourceType: type })), note: "구조 변환(docbridge)", warnings: nested };
    }));
  }
  if (type === "docx") {
    tabs.push(await makeTab("hwpx", "HWPX", "hwpx", async () => {
      try {
        const r = await docxToHwpx(bytes);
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

  const mdBytes = new TextEncoder().encode(src.markdown);
  tabs.push({ key: "md", label: "Markdown", ext: "md", mime: MIME.md, bytes: mdBytes, text: src.markdown, ms: 0 });

  current = { id, tabs: new Map(tabs.map((t) => [t.key, t])) };
  return { id, name, base, type, version: VERSION, totalMs: Math.round(now() - t0), tabs };
}

async function addHwp({ doc, bytes, warnings }) {
  if (current?.id !== doc) throw new Error("다른 문서를 열었습니다");
  const { from } = current.tabs.get("hwp"), src = current.tabs.get(from);
  const tab = await makeTab("hwp", "HWP", "hwp", async () => ({ bytes: new Uint8Array(bytes), note: "HWPX를 HWP로 저장(rhwp)", warnings: [...(src.original ? [] : src.warnings), ...warnings] }));
  if (tab.error) throw new Error(tab.error);
  if (current?.id === doc) current.tabs.set("hwp", tab);
  return tab;
}

// Compare text, line by line. Formats store the same content differently: lists
// are list items in DOCX but "- " / "1. " paragraphs from kordoc's HWPX writer,
// and kordoc reads nested tables in HWP/HWPX but only their text in DOCX. So every block becomes its text lines (table cells
// in reading order, list markers dropped), each remembering the top-level block
// it came from, and the line pairs are mapped back to block indices for the view.
const MARKER = /^\s*([-*•·▪◦○●■□※\ue000-\uf8ff]|\d+[.)]|[가-하][.)]|[①-⑳])\s+/;
function lines(blocks, top, out = []) {
  const put = (t, i) => {
    t = plainGlyphs(t || "").replace(/\\\$/g, "$").replace(/<\/?su[bp]>/g, "").replace(MARKER, "").trim(); // kordoc writes <sup> from HWP 5 only
    if (t) out.push({ e: { type: "paragraph", text: t }, i });
  };
  blocks.forEach((b, k) => {
    const i = top ?? k;
    if (b.type === "table" && b.table) {
      for (const row of b.table.cells) for (const c of row) {
        if (c.blocks?.length) lines(c.blocks, i, out);
        else for (const t of (c.text || "").split("\n")) put(t, i);
      }
    } else if (b.footnoteText) {
      // From HWPX kordoc writes "1)" into the text and in front of each note; from DOCX neither
      let text = b.text || "";
      const notes = b.footnoteText.split(/;\s+(?=\d+\))/).map((t) => t.replace(/^(\d+\))\s*/, (_, mark) => { text = text.replace(mark, ""); return ""; }));
      for (const t of text.split("\n")) put(t, i);
      put(notes.join(" "), i);
    } else if (b.type === "image") out.push({ e: { type: "image", text: "" }, i });
    else for (const t of (b.text || "").split("\n")) put(t, i);
    if (b.children) lines(b.children, i, out);
  });
  return out;
}

function diff(aKey, bKey) {
  const a = current?.tabs.get(aKey), b = current?.tabs.get(bKey);
  if (!a?.blocks || !b?.blocks) throw new Error("비교할 수 없는 탭입니다");
  const la = lines(a.blocks), lb = lines(b.blocks);
  const res = diffBlocks(la.map((x) => x.e), lb.map((x) => x.e));
  const ia = new Map(la.map((x) => [x.e, x.i])), ib = new Map(lb.map((x) => [x.e, x.i]));
  const pairs = [];
  for (const d of res.diffs) {
    const p = { type: d.type, a: d.before ? ia.get(d.before) ?? null : null, b: d.after ? ib.get(d.after) ?? null : null, similarity: d.similarity };
    const last = pairs[pairs.length - 1];
    if (last && last.type === p.type && last.a === p.a && last.b === p.b) continue; // several lines of one block
    pairs.push(p);
  }
  return { stats: res.stats, pairs };
}

self.onmessage = async (ev) => {
  const { id, cmd } = ev.data;
  try {
    let result;
    if (cmd === "open") result = await open(id, ev.data.name, new Uint8Array(ev.data.bytes));
    else if (cmd === "diff") result = diff(ev.data.a, ev.data.b);
    else if (cmd === "hwp") result = await addHwp(ev.data);
    else throw new Error("unknown command " + cmd);
    self.postMessage({ id, ok: true, result });
  } catch (e) {
    self.postMessage({ id, ok: false, error: String(e?.message || e) });
  }
};
self.postMessage({ ready: true, version: VERSION });
