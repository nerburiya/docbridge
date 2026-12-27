import { diffBlocks } from "kordoc";
import { plainGlyphs } from "./convert/hwpx-to-docx.js";

// Compare text, line by line. Formats store the same content differently: lists
// are list items in DOCX but "- " / "1. " paragraphs from kordoc's HWPX writer,
// and kordoc reads nested tables in HWP/HWPX but only their text in DOCX. So every block becomes its text lines (table cells
// in reading order, list markers dropped), each remembering the place it came from:
// "3" is top-level block 3, "3.0.2" row 0, column 2 of the table there, "3.0.2.1.4.0" a cell
// of the table that is block 1 in that cell. blocks-html.js puts the same places in data-i.
// "• 1. 개요" is a bullet in front of a number typed by hand
const MARKER = /^\s*(?:[•●■□]\s+(?=\d+[.)]))?([-*•·▪◦○●■□※\ue000-\uf8ff]|\d+[.)]|[가-하][.)]|[①-⑳])\s+/;
// kordoc writes links as [text](address) into the text of some formats only. An address the text does not
// show stays in, so that a changed or lost one is a difference.
const LINK = /\[((?:[^[\]]|\[[^[\]]*\])*)\]\((\S*?)\)/g;
function lines(blocks, at, out = []) {
  const put = (t, i) => {
    t = plainGlyphs(t || "").replace(/\\\$/g, "$").replace(/<\/?(su[bp]|u)>/g, "").replace(LINK, (all, text, to) => (to[0] === "#" || text.includes(to.replace(/^mailto:/, "")) ? text : all)).replace(MARKER, "").trim(); // kordoc writes <sup> from HWP 5 only
    if (t) out.push({ e: { type: "paragraph", text: t }, i });
  };
  blocks.forEach((b, k) => {
    const i = at ?? `${k}`;
    if (b.type === "table" && b.table) {
      const table = at === undefined ? k : `${at}.${k}`;
      if (!b.table.captionBelow) put(b.table.caption, i);
      b.table.cells.forEach((row, r) => row.forEach((c, col) => {
        const cell = `${table}.${r}.${col}`;
        if (c.blocks?.length) lines(c.blocks, cell, out);
        else for (const t of (c.text || "").split("\n")) put(t, cell);
      }));
      if (b.table.captionBelow) put(b.table.caption, i);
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

// A value replaced by another in the same cell comes as "removed" and "added": make it one change
function joinCells(pairs) {
  const out = [];
  const cell = (at) => at.includes(".") && at.slice(at.indexOf(".")); // the table itself may have moved
  let run = 0; // where the differences since the last equal line start in out
  for (const p of pairs) {
    if (p.type === "unchanged") { out.push(p); run = out.length; continue; }
    const mine = p.type === "added" ? "b" : "a", other = p.type === "added" ? "a" : "b";
    const k = p.type === "modified" || !cell(p[mine]) ? -1
      : out.findIndex((q, j) => j >= run && q[mine] === null && q[other] && cell(q[other]) === cell(p[mine]));
    if (k < 0) out.push(p);
    else out[k] = { ...out[k], [mine]: p[mine], type: "modified" };
  }
  return out;
}

export function compareBlocks(a, b) {
  const la = lines(a), lb = lines(b);
  const res = diffBlocks(la.map((x) => x.e), lb.map((x) => x.e));
  const ia = new Map(la.map((x) => [x.e, x.i])), ib = new Map(lb.map((x) => [x.e, x.i]));
  const found = joinCells(res.diffs.map((d) => ({ type: d.type, a: ia.get(d.before) ?? null, b: ib.get(d.after) ?? null })));
  const stats = { unchanged: 0, modified: 0, removed: 0, added: 0 };
  for (const p of found) stats[p.type]++;
  // A table that is on one side only is one difference, not one per cell
  const top = (at) => at.split(".")[0];
  for (const side of ["a", "b"]) {
    const shared = new Set(found.filter((p) => p.a !== null && p.b !== null).map((p) => top(p[side])));
    for (const p of found) if (p[side] !== null && !shared.has(top(p[side]))) p[side] = top(p[side]);
  }
  const pairs = [];
  for (const p of found) {
    const last = pairs[pairs.length - 1];
    if (last && last.type === p.type && last.a === p.a && last.b === p.b) continue; // several lines of one place
    pairs.push(p);
  }
  return { stats, pairs };
}
