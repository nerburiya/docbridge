// All document work runs here, off the UI thread.
// Messages in:  { id, cmd: "open", name, bytes } | { id, cmd: "diff", a, b }
// Messages out: { id, ok: true, result } | { id, ok: false, error }

import { parse, convertToHwpx, markdownToHwpx, diffBlocks, VERSION } from "kordoc";
import { blocksToDocx } from "./convert/docx-writer.js";
import { docxToHwpx, applyDocxRuns } from "./convert/docx-to-hwpx.js";

const MIME = {
  hwp: "application/x-hwp",
  hwpx: "application/hwp+zip",
  docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  md: "text/markdown;charset=utf-8",
};

let current = null; // { tabs: Map<key, tab> }

const ab = (u8) => u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength);
const now = () => performance.now();

// Every tab is built from the bytes of a real output file, parsed again,
// so what the viewer shows is what the exported file actually contains.
async function reread(bytes) {
  const r = await parse(ab(bytes));
  if (!r.success) throw new Error(r.error || "다시 읽기 실패");
  if (r.fileType === "docx") runsOrWarn(bytes, r);
  return r;
}

// kordoc reads DOCX formatting per paragraph; put back per-run formatting
function runsOrWarn(bytes, r) {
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

async function open(name, bytes) {
  const t0 = now();
  const src = await parse(ab(bytes));
  if (!src.success) throw new Error(`${name}: 읽을 수 없습니다 (${src.error})`);
  const type = src.fileType; // trust parse(), detectFormat() reports DOCX as hwpx
  if (type === "docx") runsOrWarn(bytes, src);
  const base = name.replace(/\.[^.]+$/, "");
  const tabs = [];

  tabs.push({
    key: "original", label: `원본 (${type.toUpperCase()})`, ext: type, mime: MIME[type] || "application/octet-stream",
    bytes, blocks: src.blocks, original: true,
    warnings: (src.warnings || []).map((w) => w.message || String(w)), ms: Math.round(now() - t0),
  });

  if (type === "hwp") {
    tabs.push(await makeTab("hwpx", "HWPX", "hwpx", async () => {
      const r = await convertToHwpx(bytes);
      return { bytes: r.data, mode: r.mode, warnings: r.warnings, note: r.mode === "preserve" ? "서식 보존 변환" : "글·표만 옮김" };
    }));
  }
  if (type === "hwp" || type === "hwpx") {
    tabs.push(await makeTab("docx", "DOCX", "docx", async () => ({
      bytes: new Uint8Array(await blocksToDocx(src.blocks, { title: base, sourceType: type })), note: "구조 변환(docbridge)",
      warnings: hasNestedTable(src.blocks)
        ? ["표 안의 표는 DOCX 파일에 들어 있지만, 미리보기에 쓰는 kordoc DOCX 읽기가 셀 안의 표를 읽지 못해 여기서는 빠져 보입니다."]
        : [],
    })));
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

  const mdBytes = new TextEncoder().encode(src.markdown);
  tabs.push({ key: "md", label: "Markdown", ext: "md", mime: MIME.md, bytes: mdBytes, text: src.markdown, ms: 0 });

  current = { name, base, type, tabs: new Map(tabs.map((t) => [t.key, t])) };
  return { name, base, type, version: VERSION, totalMs: Math.round(now() - t0), tabs };
}

// Formats store the same list differently: DOCX keeps list items, kordoc's HWPX
// writer turns them into paragraphs that start with "- " or "1. ". Compare on a
// normalized copy (one entry per block, same order) so only real content
// changes show up as differences.
const MARKER = /^\s*([-*•·▪◦○●■□※]|\d+[.)]|[가-하][.)]|[①-⑳])\s+/;
function forDiff(blocks) {
  return blocks.map((b) => {
    if (b.type === "list") return { type: "paragraph", text: (b.text || "").replace(MARKER, "") };
    if (b.type === "paragraph" && MARKER.test(b.text || "")) return { ...b, text: b.text.replace(MARKER, "") };
    return b;
  });
}

function diff(aKey, bKey) {
  const a = current?.tabs.get(aKey), b = current?.tabs.get(bKey);
  if (!a?.blocks || !b?.blocks) throw new Error("비교할 수 없는 탭입니다");
  const na = forDiff(a.blocks), nb = forDiff(b.blocks);
  const res = diffBlocks(na, nb);
  const ia = new Map(na.map((x, i) => [x, i]));
  const ib = new Map(nb.map((x, i) => [x, i]));
  return {
    stats: res.stats,
    pairs: res.diffs.map((d) => ({
      type: d.type,
      a: d.before ? ia.get(d.before) ?? null : null,
      b: d.after ? ib.get(d.after) ?? null : null,
      similarity: d.similarity,
    })),
  };
}

self.onmessage = async (ev) => {
  const { id, cmd } = ev.data;
  try {
    let result;
    if (cmd === "open") result = await open(ev.data.name, new Uint8Array(ev.data.bytes));
    else if (cmd === "diff") result = diff(ev.data.a, ev.data.b);
    else throw new Error("unknown command " + cmd);
    self.postMessage({ id, ok: true, result });
  } catch (e) {
    self.postMessage({ id, ok: false, error: String(e?.message || e) });
  }
};
self.postMessage({ ready: true, version: VERSION });
