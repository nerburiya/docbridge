import { diffBlocks } from "kordoc";
import { plainGlyphs } from "./convert/hwpx-to-docx.js";
import { plainEmoji } from "./convert/docx-to-hwpx.js";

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
// In headers and footers from HWP and HWPX the pictures are named in the text; they are compared as pictures
const PICTURE = /\s*!\[image\]\([^()]*\)\s*/g;
const LINK = /\[((?:[^[\]]|\[[^[\]]*\])*)\]\((\S*?)\)/g;
export function lines(blocks, names, at, out = []) {
  const put = (t, i) => {
    t = plainEmoji(plainGlyphs(t || "")).replace(PICTURE, " ").replace(/\\\$/g, "$").replace(/<\/?(su[bp]|u)>/g, "").replace(LINK, (all, text, to) => (to[0] === "#" || text.includes(to.replace(/^mailto:/, "")) ? text : all)).replace(MARKER, "").trim(); // kordoc writes <sup> from HWP 5 only
    if (t) out.push({ e: { type: "paragraph", text: t }, i });
  };
  blocks.forEach((b, k) => {
    const i = at ?? `${k}`;
    if (b.story) { // the table of a header or footer in DOCX, as kordoc reads it from the other formats
      for (const row of b.table.cells) put(row.map((c) => (c.text || "").replace(/\s*\n\s*/g, " ").trim()).filter(Boolean).join(" / "), i);
    } else if (b.type === "table" && b.table) {
      const table = at === undefined ? k : `${at}.${k}`;
      if (!b.table.captionBelow) put(b.table.caption, i);
      b.table.cells.forEach((row, r) => row.forEach((c, col) => {
        const cell = `${table}.${r}.${col}`;
        if (c.blocks?.length) lines(c.blocks, names, cell, out);
        else for (const t of (c.text || "").split("\n")) put(t, cell);
      }));
      if (b.table.captionBelow) put(b.table.caption, i);
    } else if (b.footnoteText) {
      // From HWPX kordoc writes "1)" into the text and in front of each note; from DOCX neither
      let text = b.text || "";
      const notes = b.footnoteText.split(/;\s+(?=\d+\))/).map((t) => t.replace(/^(\d+\))\s*/, (_, mark) => { text = text.replace(mark, ""); return ""; }));
      for (const t of text.split("\n")) put(t, i);
      put(notes.join(" "), i);
    } else if (b.type === "image") out.push({ e: { type: "image", alt: names.get(b.imageData) || "?" }, i }); // without text two pictures always pair up, another alt makes them "modified"
    else for (const t of (b.text || "").split("\n")) put(t, i);
    if (b.children) lines(b.children, names, i, out);
  });
  return out;
}

export const pictures = (blocks) => blocks.flatMap((b) => [
  ...(b.type === "image" && b.imageData ? [b.imageData] : []),
  ...(b.table ? b.table.cells.flat().flatMap((c) => pictures(c.blocks || [])) : []), ...pictures(b.children || [])]);

// A name for every picture, the same for the same picture. Word may compress a picture again when it saves, so files
// that are on one side only are compared by their look: look() gives the mean colours of a grid laid over the picture.
// ponytail: 12 of 255 lets heavier JPEG compression through, and with it a digit replaced by one alike in a large picture
const SAME_LOOK = 12;
async function namePictures(a, b, look) {
  const files = [], names = new Map(); // one entry per different file
  [a, b].forEach((blocks, side) => {
    for (const img of pictures(blocks)) {
      const d = img.data;
      let f = files.find((x) => x.data.length === d.length && x.data.every((v, i) => v === d[i]));
      if (!f) files.push(f = { data: d, img, name: `${files.length}`, on: [] });
      f.on[side] = true;
      names.set(img, f);
    }
  });
  if (look) {
    const alone = [0, 1].map((side) => files.filter((f) => f.on[side] && !f.on[1 - side]));
    if (alone[0].length && alone[1].length) {
      for (const f of alone.flat()) f.look = await look(f.img);
      const near = alone[0].flatMap((x) => alone[1].map((y) => ({ x, y, far: distance(x.look, y.look) }))).filter((p) => p.far <= SAME_LOOK).sort((p, q) => p.far - q.far);
      for (const { x, y } of near) if (!x.same && !y.same) { x.same = y.same = true; y.name = x.name; }
    }
  }
  return new Map([...names].map(([img, f]) => [img, f.name]));
}
function distance(x, y) {
  if (!x || !y || Math.abs(x.ratio / y.ratio - 1) > 0.05) return Infinity; // not readable here, or another shape
  let far = 0;
  for (let i = 0; i < x.grid.length; i++) far = Math.max(far, Math.abs(x.grid[i] - y.grid[i]));
  return far;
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

// HWP and HWPX tell the text before a table in the line, the table and the text after it as three pieces; from DOCX,
// where the table is in a text box, the text comes whole and then the box. Put the pieces together like that
export const bare = (x) => x.e.text?.replace(/\s+/g, "") ?? "";
function joinAround(list, other) {
  const have = new Set(list.map(bare));
  for (const whole of new Set(other.map(bare))) {
    if (!whole || have.has(whole)) continue;
    for (let i = 0; i < list.length; i++) {
      let text = bare(list[i]);
      if (!text || !whole.startsWith(text)) continue;
      const used = [], place = list[i].i, depth = place.split(".").length;
      let apart = false; // only pieces with a table between them
      for (let j = i + 1; j < Math.min(list.length, i + 60) && text !== whole; j++) {
        const x = list[j];
        if (x.i.split(".").length > depth) { apart = true; continue; }
        if (!apart || !bare(x) || !whole.startsWith(text + bare(x))) break;
        text += bare(x); used.push(j); apart = false;
      }
      if (text !== whole || !used.length) continue;
      list[i] = { ...list[i], e: { ...list[i].e, text: other.find((x) => bare(x) === whole).e.text } };
      for (const j of used.reverse()) list.splice(j, 1);
      break;
    }
  }
}

export async function compareBlocks(a, b, look) {
  const names = await namePictures(a, b, look);
  const la = lines(a, names), lb = lines(b, names);
  joinAround(la, lb);
  joinAround(lb, la);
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
