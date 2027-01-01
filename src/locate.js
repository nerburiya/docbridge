// Where the lines that compare.js compares are on the drawn pages. kordoc reads the text, rhwp draws it, and the two know
// nothing of each other, so the paragraphs on the pages are matched with the lines by what they say, in document order.
import { lines, bare, pictures } from "./compare.js";

const SPECIAL = 4294960000; // rhwp numbers the paragraphs of headers, footers and notes from the top end of 32 bits
const compareKeys = (a, b) => {
  for (let i = 0; i < Math.min(a.length, b.length); i++) if (a[i] !== b[i]) return a[i] - b[i];
  return a.length - b.length;
};

// pages: [{ runs }] as rhwp tells them -> paragraphs in document order, each with its boxes
function spotsOf(pages) {
  const texts = new Map();
  let special = 0;
  pages.forEach(({ runs }, page) => {
    for (const r of runs) {
      if (!r.text.trim()) continue;
      const path = (r.cellPath ?? []).flatMap((c) => [c.controlIndex, c.cellIndex, c.cellParaIndex]);
      const para = r.parentParaIdx ?? r.paraIdx, outside = para >= SPECIAL || r.paraIdx >= SPECIAL;
      if (outside && r.charStart <= 1) special++; // these paragraphs have no number of their own
      const key = outside ? [Infinity, special] : [r.secIdx, para, ...path], id = key.join();
      let s = texts.get(id);
      if (!s) texts.set(id, s = { key, text: "", from: new Set(), boxes: [], outside });
      if (!s.from.has(r.charStart)) { s.from.add(r.charStart); s.text += r.text; } // a repeated table heading is there once per page
      const box = s.boxes.at(-1);
      if (box?.page === page && Math.abs(box.y + box.h - r.y - r.h) < 2 && r.x >= box.x) { // the same line
        const top = Math.min(box.y, r.y);
        box.h = Math.max(box.y + box.h, r.y + r.h) - top; box.y = top; box.w = r.x + r.w - box.x;
      } else s.boxes.push({ page, x: r.x, y: r.y, w: r.w, h: r.h });
    }
  });
  const out = [], headers = new Map(); // the same header on every page is one line of the document
  for (const s of [...texts.values()].sort((a, b) => compareKeys(a.key, b.key))) {
    s.text = bare(lines([{ type: "paragraph", text: s.text }], new Map())[0] ?? { e: {} });
    if (!s.text) continue;
    const first = s.outside && headers.get(s.text);
    if (first) { first.boxes.push(...s.boxes); continue; }
    if (s.outside) headers.set(s.text, s);
    out.push(s);
  }
  return out;
}

// The number of a picture file, which rhwp tells for each picture it draws. kordoc names the files as they are in HWP
// ("BIN000A.bmp", hexadecimal) and HWPX ("image10"); numbers: for DOCX, file -> number in the HWPX drawn in its place
function numberOf({ filename = "", source }, numbers) {
  if (numbers) return numbers.get(source) ?? numbers.get(filename);
  const name = filename.split("/").pop(), hex = /^BIN([0-9A-F]{4})\b/i.exec(name);
  return hex ? parseInt(hex[1], 16) : Number(/^image(\d+)\b/i.exec(name)?.[1]) || undefined;
}

// Every line of the document: { i: its place, text, boxes: none if it was not found }
export function locateLines(blocks, pages, numbers) {
  const texts = spotsOf(pages), names = new Map(pictures(blocks).map((d) => [d, numberOf(d, numbers)]));
  const all = lines(blocks, names).map((l) => ({ i: l.i, image: l.e.type === "image", file: l.e.alt, text: l.e.text ?? "", want: bare(l), boxes: [] }));
  const said = all.filter((l) => !l.image);

  const by = (list, key) => { const m = new Map(); list.forEach((x, k) => { const t = key(x); m.has(t) ? m.get(t).push(k) : m.set(t, [k]); }); return m; };
  const spots = by(texts, (s) => s.text), wanted = by(said, (l) => l.want), used = new Set();
  const take = (l, k) => { l.at ??= k; l.boxes = [...l.boxes, ...texts[k].boxes]; used.add(k); };
  for (const [t, ls] of wanted) if (spots.get(t)?.length === ls.length) ls.forEach((k, n) => take(said[k], spots.get(t)[n]));
  // Said more often in one than in the other: the nearest after the line before
  let last = -1;
  const nearest = (ks) => ks.filter((k) => !used.has(k)).sort((a, b) => Math.abs(a - last - 1) - Math.abs(b - last - 1))[0];
  for (const l of said) {
    if (l.at === undefined) { const k = nearest(spots.get(l.want) ?? []); if (k !== undefined) take(l, k); }
    last = l.at ?? last;
  }
  // One paragraph on the page is several lines here, or the other way round (notes, tables in headers)
  last = -1;
  for (const l of said) {
    if (l.at === undefined && l.want.length > 1) {
      const around = [...texts.keys()].filter((k) => texts[k].text.includes(l.want)).sort((a, b) => Math.abs(a - last) - Math.abs(b - last))[0];
      if (around !== undefined) { l.at = around; l.boxes = texts[around].boxes; }
      else texts.forEach((s, k) => { if (!used.has(k) && s.text.length > 1 && l.want.includes(s.text)) take(l, k); });
    }
    last = l.at ?? last;
  }
  findPictures(all, pages);
  return all;
}

// The order says little: kordoc puts the backgrounds of table cells at the end of the document
function findPictures(all, pages) {
  const drawn = new Map(), wanted = new Map(); // by file
  const add = (m, k, v) => (m.get(k) ?? m.set(k, []).get(k)).push(v);
  pages.forEach(({ images }, page) => { for (const { file, x, y, w, h } of images) add(drawn, file, { page, x, y, w, h }); });
  for (const l of all) if (l.image) add(wanted, l.file, l);
  for (const [file, ls] of wanted) {
    const boxes = drawn.get(file) ?? [];
    if (ls.length === 1) ls[0].boxes = boxes; // in a header it is on every page
    else if (ls.length === boxes.length) ls.forEach((l, k) => { l.boxes = [boxes[k]]; });
    else for (const l of ls) { // the nearest to the text before
      const at = all.slice(0, all.indexOf(l)).findLast((x) => !x.image && x.boxes.length)?.boxes.at(-1) ?? { page: 0, y: 0 };
      const far = (b) => Math.abs(b.page - at.page) * 1e4 + Math.abs(b.y - at.y), free = boxes.filter((b) => !b.used);
      const b = free.sort((p, q) => far(p) - far(q))[0];
      if (b) { b.used = true; l.boxes = [b]; }
    }
  }
}

// For each place in a difference (see compare.js) the boxes to mark; near: the line before, for what could not be found
export function locate(blocks, pages, places, numbers) {
  const all = locateLines(blocks, pages, numbers);
  return places.map((place) => {
    const mine = all.filter((l) => l.i === place || l.i.startsWith(`${place}.`)), boxes = mine.flatMap((l) => l.boxes);
    const near = boxes.length ? null : all.slice(0, Math.max(0, all.indexOf(mine[0]))).findLast((l) => l.boxes.length)?.boxes.at(-1) ?? null;
    return { boxes, near, text: mine.map((l) => (l.image ? "그림" : l.text)).join(" ") };
  });
}
