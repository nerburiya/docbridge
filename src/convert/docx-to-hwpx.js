// DOCX -> HWPX that keeps formatting, without the Markdown detour.
//
// Reads word/document.xml (+ styles, numbering, theme) directly and writes the
// HWPX body ourselves. kordoc's markdownToHwpx only supplies the package skeleton
// (mimetype, manifest, header.xml with its base fonts/borders, secPr); we append
// our own fonts, charPr and paraPr to that header and replace section0.xml.
//
// Carried over: runs (bold, italic, underline, strike, size, font, colour),
// paragraph alignment, indents, spacing, line spacing, page breaks, headings,
// lists (marker as text), tables (column widths, row heights, merges, vertical
// alignment, borders and shading from the table, its style and the cells, nested
// tables), paragraph borders and background, text boxes, pictures (inline and floating, size, crop) and page
// size/orientation/margins per section, headers/footers with page numbers, footnotes and endnotes.
// Not yet: charts and shapes without text (counted, reported as a warning), a separate
// first-page header.

import { unzipSync, zipSync, strFromU8, strToU8 } from "fflate";
import { markdownToHwpx } from "kordoc";
import { presetPaths, customPaths, ellipsePoints } from "./docx-geometry.js";

// ---------- tiny XML reader (DOCX parts are machine written: no DTD) ----------
const ENT = { lt: "<", gt: ">", amp: "&", quot: '"', apos: "'" };
const unesc = (s) => s.replace(/&(#x[0-9a-f]+|#\d+|\w+);/gi, (m, e) =>
  e[0] === "#" ? String.fromCodePoint(e[1] === "x" || e[1] === "X" ? parseInt(e.slice(2), 16) : +e.slice(1)) : ENT[e] ?? m);

export function parseXml(src) {
  const root = { name: "#root", attrs: {}, kids: [] };
  const stack = [root];
  const re = /<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<!\[CDATA\[([\s\S]*?)\]\]>|<!DOCTYPE[^>]*>|<(\/?)([\w:.-]+)((?:\s+[\w:.-]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|([^<]+)/g;
  for (let m; (m = re.exec(src));) {
    const top = stack[stack.length - 1];
    if (m[1] !== undefined) top.kids.push(m[1]);
    else if (m[6] !== undefined) top.kids.push(unesc(m[6]));
    else if (m[3]) {
      if (m[2]) { if (stack.length > 1) stack.pop(); continue; }
      const attrs = {};
      for (const a of m[4].matchAll(/([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) attrs[a[1]] = unesc(a[2] ?? a[3]);
      const el = { name: m[3], attrs, kids: [] };
      top.kids.push(el);
      if (!m[5]) stack.push(el);
    }
  }
  return root;
}

export const kids = (el, name) => (el ? el.kids.filter((k) => typeof k === "object" && (!name || k.name === name)) : []);
export const kid = (el, name) => el?.kids.find((k) => typeof k === "object" && k.name === name);
const val = (el, a = "w:val") => el?.attrs[a];
const num = (el, a) => { const v = el?.attrs[a]; return v == null || v === "" || isNaN(+v) ? undefined : +v; };
const on = (el) => (el ? !/^(0|false|off)$/i.test(val(el) ?? "1") : undefined);
const flag = (el, a) => { const v = el?.attrs[a]; return v == null ? undefined : !/^(0|false|off)$/i.test(v); };
const def = (o) => Object.fromEntries(Object.entries(o).filter(([, v]) => v !== undefined));

// ---------- DOCX reading ----------
function runProps(rPr, theme) {
  if (!rPr) return {};
  const f = kid(rPr, "w:rFonts");
  const u = kid(rPr, "w:u");
  const color = val(kid(rPr, "w:color"));
  return def({
    rStyle: val(kid(rPr, "w:rStyle")),
    bold: on(kid(rPr, "w:b")),
    italic: on(kid(rPr, "w:i")),
    underline: u ? val(u) !== "none" : undefined,
    script: { superscript: "sup", subscript: "sub", baseline: "" }[val(kid(rPr, "w:vertAlign"))],
    strike: on(kid(rPr, "w:strike")) ?? on(kid(rPr, "w:dstrike")),
    ratio: num(kid(rPr, "w:w"), "w:val"), // %
    spacing: num(kid(rPr, "w:spacing"), "w:val"), // twips
    size: num(kid(rPr, "w:sz"), "w:val") && num(kid(rPr, "w:sz"), "w:val") / 2, // pt
    fontH: f && (f.attrs["w:eastAsia"] || theme[f.attrs["w:eastAsiaTheme"]] || undefined),
    fontL: f && (f.attrs["w:ascii"] || theme[f.attrs["w:asciiTheme"]] || f.attrs["w:hAnsi"] || theme[f.attrs["w:hAnsiTheme"]] || undefined),
    color: /^[0-9a-f]{6}$/i.test(color || "") ? "#" + color.toUpperCase() : undefined,
  });
}

const JC = { left: "LEFT", start: "LEFT", center: "CENTER", right: "RIGHT", end: "RIGHT", both: "JUSTIFY", distribute: "DISTRIBUTE" };
function paraProps(pPr) {
  if (!pPr) return {};
  const ind = kid(pPr, "w:ind"), sp = kid(pPr, "w:spacing"), np = kid(pPr, "w:numPr");
  const hanging = num(ind, "w:hanging");
  return def({
    align: JC[val(kid(pPr, "w:jc"))],
    left: num(ind, "w:left") ?? num(ind, "w:start"),
    right: num(ind, "w:right") ?? num(ind, "w:end"),
    inLetters: ind && ["left", "right", "firstLine", "hanging"].map((k) => [num(ind, `w:${k}Chars`), num(ind, `w:${k}`) || 0]).filter(([n]) => n),
    first: hanging != null ? -hanging : num(ind, "w:firstLine"),
    before: num(sp, "w:before"),
    after: num(sp, "w:after"),
    beforeAuto: flag(sp, "w:beforeAutospacing"),
    afterAuto: flag(sp, "w:afterAutospacing"),
    line: num(sp, "w:line"),
    lineRule: sp?.attrs["w:lineRule"],
    outline: num(kid(pPr, "w:outlineLvl"), "w:val"),
    numId: val(kid(np, "w:numId")),
    ilvl: num(kid(np, "w:ilvl"), "w:val"),
    pageBreak: on(kid(pPr, "w:pageBreakBefore")),
    wordWrap: on(kid(pPr, "w:wordWrap")),
    widow: on(kid(pPr, "w:widowControl")), // on unless switched off
    keepNext: on(kid(pPr, "w:keepNext")),
    keepLines: on(kid(pPr, "w:keepLines")),
    contextual: on(kid(pPr, "w:contextualSpacing")),
    borders: kid(pPr, "w:pBdr") && readBorders(kid(pPr, "w:pBdr")),
    shade: readShade(pPr),
    tabs: kid(pPr, "w:tabs") && readTabs(kid(pPr, "w:tabs")),
  });
}

// Tab stops by position (null: takes away one of the style below), so that they merge like properties
const TAB = { left: "LEFT", start: "LEFT", num: "LEFT", center: "CENTER", right: "RIGHT", end: "RIGHT", decimal: "DECIMAL" };
// Hangul's names do not match what it draws: DASH is a row of dots, DOT one of short dashes
const LEADER = { dot: "DASH", middleDot: "DASH", hyphen: "DOT", underscore: "SOLID", heavy: "SOLID" };
function readTabs(el) {
  const out = {};
  for (const t of kids(el, "w:tab")) {
    const pos = num(t, "w:pos"), type = TAB[val(t)];
    if (pos != null && (type || val(t) === "clear")) out[pos] = type ? { type, leader: LEADER[t.attrs["w:leader"]] || "NONE" } : null;
  }
  return out;
}

// Paragraph properties on top of each other, weakest first. Tab stops add up, the rest replace
const mergeP = (...ps) => {
  const p = Object.assign({}, ...ps), tabs = ps.map((x) => x?.tabs).filter(Boolean);
  return tabs.length > 1 ? { ...p, tabs: Object.assign({}, ...tabs) } : p;
};

function readTheme(xml) {
  if (!xml) return {};
  const t = {};
  const scan = (el) => {
    for (const k of kids(el)) {
      if (k.name === "a:majorFont" || k.name === "a:minorFont") {
        const kind = k.name === "a:majorFont" ? "major" : "minor";
        const latin = val(kid(k, "a:latin"), "typeface");
        const hang = kids(k, "a:font").find((f) => f.attrs.script === "Hang")?.attrs.typeface;
        const ea = val(kid(k, "a:ea"), "typeface");
        t[kind + "Ascii"] = t[kind + "HAnsi"] = latin || undefined;
        t[kind + "EastAsia"] = hang || ea || latin || undefined;
      } else scan(k);
    }
  };
  const doc = parseXml(xml);
  scan(doc);
  t.colors = {};
  for (const c of kids(find(doc, "a:clrScheme")[0])) t.colors[c.name.slice(2)] = kids(c)[0]?.attrs.lastClr || kids(c)[0]?.attrs.val;
  return t;
}

// ---------- table borders and shading ----------
const SIDES = ["top", "left", "bottom", "right", "insideH", "insideV"];
function readBorders(el) {
  const out = {};
  for (const side of SIDES) {
    const b = kid(el, "w:" + side) || kid(el, { left: "w:start", right: "w:end" }[side]);
    if (!b) continue;
    const type = val(b), color = b.attrs["w:color"];
    out[side] = !type || type === "nil" || type === "none" ? { type: null }
      : { type, sz: num(b, "w:sz") || 4, space: num(b, "w:space") || 0, color: /^[0-9a-f]{6}$/i.test(color || "") ? "#" + color.toUpperCase() : "#000000" };
  }
  return out;
}
// "#RRGGBB", null for no fill, undefined when nothing is said
function readShade(el) {
  const s = kid(el, "w:shd");
  if (!s) return undefined;
  const rgb = (a, auto) => (/^[0-9a-f]{6}$/i.test(s.attrs[a] || "") ? s.attrs[a] : auto);
  const type = val(s) || "clear", pct = type === "solid" ? 1 : /^pct(\d+)$/.test(type) ? +type.slice(3) / 100 : 0;
  if (!pct) { const f = rgb("w:fill"); return f && type !== "nil" ? "#" + f.toUpperCase() : null; }
  const ink = rgb("w:color", "000000"), paper = rgb("w:fill", "FFFFFF");
  const mix = (i) => Math.round(parseInt(ink.slice(i, i + 2), 16) * pct + parseInt(paper.slice(i, i + 2), 16) * (1 - pct));
  return "#" + [0, 2, 4].map((i) => mix(i).toString(16).padStart(2, "0")).join("").toUpperCase();
}
// Cell padding in twips
const readMargins = (el) => def(Object.fromEntries([["top"], ["left", "w:start"], ["bottom"], ["right", "w:end"]].map(([side, alt]) => [side, num(kid(el, "w:" + side) || (alt && kid(el, alt)), "w:w")])));
function tableStyle(s, theme) {
  const tblPr = kid(s, "w:tblPr"), part = (el) => def({
    p: paraProps(kid(el, "w:pPr")), r: runProps(kid(el, "w:rPr"), theme),
    borders: readBorders(kid(kid(el, "w:tcPr"), "w:tcBorders")), shade: readShade(kid(el, "w:tcPr")),
  });
  return {
    borders: readBorders(kid(tblPr, "w:tblBorders")), margins: readMargins(kid(tblPr, "w:tblCellMar")), whole: part(s),
    cond: Object.fromEntries(kids(s, "w:tblStylePr").map((c) => [c.attrs["w:type"], part(c)])),
    rowBand: num(kid(tblPr, "w:tblStyleRowBandSize"), "w:val"), colBand: num(kid(tblPr, "w:tblStyleColBandSize"), "w:val"),
  };
}
const mergePart = (a = {}, b = {}) => ({ p: { ...a.p, ...b.p }, r: { ...a.r, ...b.r }, borders: { ...a.borders, ...b.borders }, shade: b.shade !== undefined ? b.shade : a.shade });
function resolveTableStyle(styles, id, seen = new Set()) {
  const s = styles.get(id)?.table;
  if (!s || seen.has(id)) return { borders: {}, margins: {}, whole: {}, cond: {}, rowBand: 1, colBand: 1 };
  seen.add(id);
  const base = resolveTableStyle(styles, styles.get(id).basedOn, seen), cond = { ...base.cond };
  for (const [k, v] of Object.entries(s.cond)) cond[k] = mergePart(cond[k], v);
  return { borders: { ...base.borders, ...s.borders }, margins: { ...base.margins, ...s.margins }, whole: mergePart(base.whole, s.whole), cond, rowBand: s.rowBand || base.rowBand, colBand: s.colBand || base.colBand };
}

// Parts of the table style that apply to a cell, weakest first, each with the block of cells it covers
function styleParts(st, look, r, c, rows, cols) {
  const val = parseInt(look?.attrs["w:val"] || "0", 16);
  const has = (name, bit) => { const a = look?.attrs["w:" + name]; return a != null ? /^(1|true|on)$/.test(a) : !!(val & bit); };
  const fr = has("firstRow", 0x20), lr = has("lastRow", 0x40), fc = has("firstColumn", 0x80), lc = has("lastColumn", 0x100);
  const all = { r0: 0, r1: rows - 1, c0: 0, c1: cols - 1 }, out = [];
  const add = (name, area) => { if (st.cond[name]) out.push({ ...st.cond[name], area: { ...all, ...area } }); };
  const band = (i, first, last, n, size) => {
    if ((first && i === 0) || (last && i === n - 1)) return null;
    const k = Math.floor((i - (first ? 1 : 0)) / size), from = k * size + (first ? 1 : 0);
    return { odd: k % 2 === 0, from, to: Math.min(from + size - 1, n - 1 - (last ? 1 : 0)) };
  };
  const v = !has("noVBand", 0x400) && band(c, fc, lc, cols, st.colBand), h = !has("noHBand", 0x200) && band(r, fr, lr, rows, st.rowBand);
  if (v) add(v.odd ? "band1Vert" : "band2Vert", { c0: v.from, c1: v.to });
  if (h) add(h.odd ? "band1Horz" : "band2Horz", { r0: h.from, r1: h.to });
  const top = fr && r === 0, bottom = lr && r === rows - 1, left = fc && c === 0, right = lc && c === cols - 1;
  if (left) add("firstCol", { c1: 0 });
  if (right) add("lastCol", { c0: cols - 1 });
  if (top) add("firstRow", { r1: 0 });
  if (bottom) add("lastRow", { r0: rows - 1 });
  const corner = (name) => add(name, { r0: r, r1: r, c0: c, c1: c });
  if (top && left) corner("nwCell"); if (top && right) corner("neCell");
  if (bottom && left) corner("swCell"); if (bottom && right) corner("seCell");
  return out;
}

const LINES = { double: 2, triple: 3 };
// Two cells share an edge: a line beats none, the cell's own beats the table's, then heavier, then darker
function strongerBorder(a, b) {
  if (!a?.type || !b?.type) return a?.type ? a : b?.type ? b : null;
  const rank = (x) => [x.own ? 1 : 0, x.sz * (LINES[x.type] || 1), -parseInt(x.color.slice(1, 3), 16) - parseInt(x.color.slice(3, 5), 16) - parseInt(x.color.slice(5), 16)];
  const ra = rank(a), rb = rank(b), i = ra.findIndex((v, k) => v !== rb[k]);
  return i < 0 || ra[i] > rb[i] ? a : b;
}
const sameBorder = (a, b) => (!a && !b) || (a && b && a.type === b.type && a.sz === b.sz && a.color === b.color);

function settleBorders(rows, cols) {
  const owner = rows.map(() => new Array(cols));
  rows.forEach((row, r) => row.cells.forEach((c) => {
    for (let i = r; i < Math.min(rows.length, r + c.rowSpan); i++) for (let j = c.col; j < c.col + c.colSpan; j++) owner[i][j] = c;
  }));
  const settled = rows.map((row, r) => row.cells.map((c) => {
    const line = (n, f) => Array.from({ length: n }, (_, i) => f(i));
    const across = {
      top: line(c.colSpan, (i) => owner[r - 1]?.[c.col + i]?.edges.bottom), bottom: line(c.colSpan, (i) => owner[r + c.rowSpan]?.[c.col + i]?.edges.top),
      left: line(c.rowSpan, (i) => owner[r + i]?.[c.col - 1]?.edges.right), right: line(c.rowSpan, (i) => owner[r + i]?.[c.col + c.colSpan]?.edges.left),
    };
    return Object.fromEntries(Object.entries(across).map(([side, others]) => {
      const won = others.map((o) => strongerBorder(c.edges[side], o));
      return [side, won.every((x) => sameBorder(x, won[0])) ? won[0] : null]; // several neighbours that differ draw their own part
    }));
  }));
  rows.forEach((row, r) => row.cells.forEach((c, i) => { c.edges = settled[r][i]; }));
}

function readStyles(xml, theme) {
  const styles = new Map();
  const out = { styles, defaults: { p: {}, r: {} }, defaultP: undefined };
  if (!xml) return out;
  const root = kid(parseXml(xml), "w:styles");
  const dd = kid(root, "w:docDefaults");
  const plain = kid(kid(dd, "w:rPrDefault"), "w:rPr");
  out.defaults.r = runProps(plain, theme);
  if (/^ko/i.test(val(kid(plain, "w:lang")) ?? "")) out.defaults.r.korean = true; // Word looks at the language of the Latin text only here
  out.defaults.p = paraProps(kid(kid(dd, "w:pPrDefault"), "w:pPr"));
  for (const s of kids(root, "w:style")) {
    const id = s.attrs["w:styleId"];
    styles.set(id, {
      type: s.attrs["w:type"], name: val(kid(s, "w:name")) || id, basedOn: val(kid(s, "w:basedOn")),
      p: paraProps(kid(s, "w:pPr")), r: runProps(kid(s, "w:rPr"), theme),
      table: s.attrs["w:type"] === "table" ? tableStyle(s, theme) : undefined,
    });
    if (s.attrs["w:default"] === "1" && s.attrs["w:type"] === "paragraph") out.defaultP = id;
    if (s.attrs["w:default"] === "1" && s.attrs["w:type"] === "table") out.defaultT = id;
  }
  return out;
}

// Merge a style with everything it is based on (base first)
function resolveStyle(styles, id, seen = new Set()) {
  const s = styles.get(id);
  if (!s || seen.has(id)) return { p: {}, r: {}, names: [] };
  seen.add(id);
  const base = resolveStyle(styles, s.basedOn, seen);
  return { p: mergeP(base.p, s.p), r: { ...base.r, ...s.r }, names: [...base.names, s.name, id] };
}

function readNumbering(xml) {
  const abs = new Map(), nums = new Map();
  if (!xml) return { abs, nums };
  const root = kid(parseXml(xml), "w:numbering");
  for (const a of kids(root, "w:abstractNum")) {
    const lvls = [];
    for (const l of kids(a, "w:lvl")) {
      lvls[+l.attrs["w:ilvl"]] = {
        fmt: val(kid(l, "w:numFmt")) || "decimal", text: val(kid(l, "w:lvlText")) ?? "",
        start: num(kid(l, "w:start"), "w:val") ?? 1, p: paraProps(kid(l, "w:pPr")),
      };
    }
    abs.set(a.attrs["w:abstractNumId"], lvls);
  }
  for (const n of kids(root, "w:num")) nums.set(n.attrs["w:numId"], val(kid(n, "w:abstractNumId")));
  return { abs, nums };
}

const ROMAN = [[1000, "m"], [900, "cm"], [500, "d"], [400, "cd"], [100, "c"], [90, "xc"], [50, "l"], [40, "xl"], [10, "x"], [9, "ix"], [5, "v"], [4, "iv"], [1, "i"]];
const roman = (n) => ROMAN.reduce((s, [v, r]) => { while (n >= v) { s += r; n -= v; } return s; }, "");
const letter = (n) => String.fromCharCode(97 + ((n - 1) % 26)).repeat(Math.floor((n - 1) / 26) + 1);
export const FMT = {
  decimal: String, decimalZero: (n) => String(n).padStart(2, "0"),
  lowerLetter: letter, upperLetter: (n) => letter(n).toUpperCase(),
  lowerRoman: roman, upperRoman: (n) => roman(n).toUpperCase(),
  ganada: (n) => "가나다라마바사아자차카타파하"[(n - 1) % 14], chosung: (n) => "ㄱㄴㄷㄹㅁㅂㅅㅇㅈㅊㅋㅌㅍㅎ"[(n - 1) % 14],
  decimalEnclosedCircle: (n) => (n >= 1 && n <= 20 ? String.fromCharCode(0x245f + n) : String(n)),
};

// The list marker Word would draw, as plain text ("1. ", "가. ", "• ")
function listMarker(ctx, numId, ilvl) {
  const lvls = ctx.numbering.abs.get(ctx.numbering.nums.get(numId));
  const lvl = lvls?.[ilvl];
  if (!lvl) return null;
  const c = (ctx.counters[numId] ||= []);
  c[ilvl] = c[ilvl] == null ? lvl.start : c[ilvl] + 1;
  c.length = ilvl + 1; // a new item resets deeper levels
  if (lvl.fmt === "none") return { text: "", p: lvl.p };
  if (lvl.fmt === "bullet") {
    const ch = lvl.text && !/[-]/.test(lvl.text) ? lvl.text : "•"; // Symbol-font glyphs → •
    return { text: ch + " ", p: lvl.p };
  }
  const text = lvl.text.replace(/%(\d)/g, (_, k) => {
    const i = +k - 1;
    const n = c[i] ?? lvls[i]?.start ?? 1;
    return (FMT[lvls[i]?.fmt] || String)(n);
  });
  return { text: text + " ", p: lvl.p };
}

function headingLevel(names, outline) {
  for (const n of names) {
    const m = /^heading\s*(\d)$/i.exec(n);
    if (m) return Math.min(6, +m[1]);
  }
  return outline != null && outline < 9 ? Math.min(6, outline + 1) : 0;
}

const HU_EMU = 127; // EMU per HWPUNIT (914400 / 7200)
// all descendants with this name; the text of a text box is a story of its own and is left out
function find(el, name, out = []) {
  for (const k of kids(el)) { if (k.name === name) out.push(k); if (k.name !== "w:txbxContent") find(k, name, out); }
  return out;
}

// "#RRGGBB" of the colour inside a DrawingML element (a:solidFill, a style reference)
const SCHEME = { bg1: "lt1", tx1: "dk1", bg2: "lt2", tx2: "dk2" };
const PRESET = { black: "000000", white: "FFFFFF", red: "FF0000", green: "008000", blue: "0000FF", yellow: "FFFF00", gray: "808080" };
function drawColor(el, theme) {
  const c = kids(el).find((k) => /Clr$/.test(k.name));
  if (!c) return undefined;
  const v = c.attrs.val;
  const base = c.name === "a:srgbClr" ? v : c.name === "a:schemeClr" ? theme.colors?.[SCHEME[v] || v] : c.name === "a:prstClr" ? PRESET[v] : c.attrs.lastClr;
  if (!/^[0-9a-f]{6}$/i.test(base || "")) return undefined;
  let rgb = [0, 2, 4].map((i) => parseInt(base.slice(i, i + 2), 16));
  for (const m of kids(c)) { // ponytail: worked out in RGB, Office uses HSL; close for the usual lighter/darker variants
    const f = (num(m, "val") || 0) / 100000;
    if (m.name === "a:lumMod" || m.name === "a:shade") rgb = rgb.map((x) => x * f);
    else if (m.name === "a:lumOff") rgb = rgb.map((x) => x + 255 * f);
    else if (m.name === "a:tint") rgb = rgb.map((x) => x * f + 255 * (1 - f));
  }
  return "#" + rgb.map((x) => Math.min(255, Math.round(x)).toString(16).padStart(2, "0")).join("").toUpperCase();
}

function boxBlocks(content, color, ctx) {
  const outer = ctx.cell;
  ctx.cell = { r: def({ color }) }; // the box's text does not take over the table's formatting
  const blocks = readBody(content, ctx);
  ctx.cell = outer;
  return blocks;
}

// Hangul's DASH draws dots and its DOT short dashes, as with borders
const LINE_DASH = { dot: "DASH", sysDot: "DASH", dash: "DOT", sysDash: "DOT", lgDash: "LONG_DASH", dashDot: "DASH_DOT", sysDashDot: "DASH_DOT", lgDashDot: "DASH_DOT", sysDashDotDot: "DASH_DOT_DOT", lgDashDotDot: "DASH_DOT_DOT" };

// Colours, lines and text of a shape: wps:wsp
function readBox(wsp, ctx) {
  const { theme } = ctx, spPr = kid(wsp, "wps:spPr"), style = kid(wsp, "wps:style"), ln = kid(spPr, "a:ln"), body = kid(wsp, "wps:bodyPr");
  const ref = (name) => { const r = kid(style, name); return num(r, "idx") ? drawColor(r, theme) : undefined; };
  const inset = (k, d) => (num(body, k) ?? d) / HU_EMU;
  const dash = val(kid(ln, "a:prstDash"), "val") || "";
  const text = kid(kid(wsp, "wps:txbx"), "w:txbxContent"), grad = kid(spPr, "a:gradFill"), stops = find(grad, "a:gs").sort((a, b) => a.attrs.pos - b.attrs.pos);
  const paint = kid(spPr, "a:solidFill") || stops[stops.length >> 1]; // of a gradient, the colour in the middle
  const arrow = (k) => (kid(ln, k)?.attrs.type || "none") !== "none";
  return {
    blocks: text && boxBlocks(text, drawColor(kid(style, "a:fontRef"), theme), ctx),
    fill: kid(spPr, "a:noFill") ? undefined : drawColor(paint, theme) || ref("a:fillRef"),
    // Word: 0 runs from left to right, 90 down; Hangul the other way round
    grad: kid(grad, "a:lin") && { angle: (450 - (num(kid(grad, "a:lin"), "ang") || 0) / 60000) % 360, colors: stops.map((s) => drawColor(s, theme)).filter(Boolean) },
    clear: Math.round(255 * (1 - (num(find(paint, "a:alpha")[0], "val") ?? 100000) / 100000)),
    head: arrow("a:headEnd"), tail: arrow("a:tailEnd"),
    line: kid(ln, "a:noFill") ? undefined : drawColor(kid(ln, "a:solidFill"), theme) || ref("a:lnRef"),
    lineW: (num(ln, "w") || 9525) / HU_EMU, dash: LINE_DASH[dash] || "SOLID",
    vAlign: { ctr: "CENTER", b: "BOTTOM" }[body?.attrs.anchor] || "TOP",
    inset: [inset("lIns", 91440), inset("rIns", 91440), inset("tIns", 45720), inset("bIns", 45720)],
  };
}
const PIC_MIME = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", bmp: "image/bmp", tif: "image/tiff", tiff: "image/tiff", emf: "image/x-emf", wmf: "image/x-wmf" };

// Pictures in a w:drawing / w:pict / w:object. Whatever has no usable picture
// (text box, chart, linked or unsupported file) is counted for the warning.
function readPictures(el, ctx) {
  if (el.name === "mc:AlternateContent") {
    const alt = kid(el, "mc:Choice") || kid(el, "mc:Fallback");
    return kids(alt).flatMap((k) => readPictures(k, ctx));
  }
  const out = [];
  const add = (relId, w, h, more) => {
    const file = ctx.rels.get(relId);
    if (file && PIC_MIME[file.split(".").pop().toLowerCase()] && ctx.has(file) && w > 0 && h > 0) out.push({ file, w, h, ...more });
    else ctx.skipped++;
  };
  if (el.name !== "w:drawing") { // VML: legacy pictures and the preview of an OLE object
    for (const shape of ["v:shape", "v:rect", "v:roundrect"].flatMap((name) => find(el, name))) {
      const data = kid(shape, "v:imagedata"), text = kid(kid(shape, "v:textbox"), "w:txbxContent");
      if (!data && !text) { ctx.skipped++; continue; }
      const len = (k) => {
        const m = new RegExp(`(?:^|;)\\s*${k}:\\s*([\\d.]+)(pt|in|cm|mm|px)?`).exec(shape.attrs.style || "");
        return m ? m[1] * { pt: 100, in: 7200, cm: 7200 / 2.54, mm: 720 / 2.54, px: 75 }[m[2] || "px"] : 0;
      };
      if (data) { add(data.attrs["r:id"], len("width"), len("height"), { anchor: vmlAnchor(shape) }); continue; }
      if (!(len("width") > 0 && len("height") > 0)) { ctx.skipped++; continue; }
      const color = (name, flag, d) => { const c = (shape.attrs[name] || d).split(" ")[0]; return /^(f|false)$/.test(shape.attrs[flag] || "") ? undefined : /^#[0-9a-f]{6}$/i.test(c) ? c.toUpperCase() : "#" + (PRESET[c] || d.slice(1)); };
      out.push({
        w: len("width"), h: len("height"), anchor: vmlAnchor(shape), blocks: boxBlocks(text, undefined, ctx),
        fill: color("fillcolor", "filled", "#FFFFFF"), line: color("strokecolor", "stroked", "#000000"), lineW: (parseFloat(shape.attrs.strokeweight) || 0.75) * 100,
        dash: "SOLID", round: shape.name === "v:roundrect", vAlign: { middle: "CENTER", bottom: "BOTTOM" }[/v-text-anchor:(\w+)/.exec(shape.attrs.style || "")?.[1]] || "TOP", inset: [720, 720, 360, 360],
      });
    }
    return out;
  }
  const box = kid(el, "wp:inline") || kid(el, "wp:anchor");
  const ext = kid(box, "wp:extent"), cx = num(ext, "cx") || 0, cy = num(ext, "cy") || 0;
  const parts = [], more = { ctx, add: (relId, x) => { const n = out.length; add(relId, x.w, x.h, x); if (out.length > n) parts.push(out.pop()); } };
  const known = readParts(kid(kid(box, "a:graphic"), "a:graphicData"), null, { cx, cy }, parts, more);
  if (!known) ctx.skipped++; // a chart, SmartArt
  if (!parts.length) return out;
  // The parts decide the size: turned ones reach over the edge of their box
  const x0 = Math.min(...parts.map((p) => p.x)), y0 = Math.min(...parts.map((p) => p.y));
  for (const p of parts) { p.x -= x0; p.y -= y0; }
  const anchor = box.name === "wp:anchor" ? readAnchor(box) : undefined;
  if (anchor) for (const [k, d] of [["h", x0], ["v", y0]]) if (!anchor[k].align) anchor[k].off += Math.round(d);
  const w = Math.max(...parts.map((p) => p.x + p.w)), h = Math.max(...parts.map((p) => p.y + p.h));
  if (!(w > 0 || h > 0)) return out;
  return [parts.length === 1 ? { ...parts[0], anchor } : { w, h, anchor, parts }];
}

const times = (a, b) => [a[0] * b[0] + a[1] * b[3], a[0] * b[1] + a[1] * b[4], a[0] * b[2] + a[1] * b[5] + a[2], a[3] * b[0] + a[4] * b[3], a[3] * b[1] + a[4] * b[4], a[3] * b[2] + a[4] * b[5] + a[5]];
// From a box of w x h at 0,0 to where an a:xfrm puts it: flipped and turned around its middle
function boxMatrix(xfrm, w, h, x, y) {
  const on = (k) => /^(1|true)$/.test(xfrm?.attrs[k] || ""), t = ((num(xfrm, "rot") || 0) / 10800000) * Math.PI;
  const [fx, fy, c, s] = [on("flipH") ? -1 : 1, on("flipV") ? -1 : 1, Math.cos(t), Math.sin(t)];
  const m = [c * fx, -s * fy, 0, s * fx, c * fy, 0];
  return times([1, 0, x + w / 2, 0, 1, y + h / 2], times(m, [1, 0, -w / 2, 0, 1, -h / 2]));
}

// The shapes and pictures of a drawing, groups in groups included, each where it ends up in HWPUNIT.
// up: matrix (EMU) of the group around them, null at the top. False if there is something unknown.
function readParts(el, up, size, out, more) {
  const { ctx } = more;
  let known = false;
  for (let k of kids(el)) {
    if (k.name === "mc:AlternateContent") k = kid(k, "mc:Choice") || kid(k, "mc:Fallback");
    if (k.name === "wpg:wgp" || k.name === "wpg:grpSp" || k.name === "wpc:wpc" || /^mc:/.test(k.name)) {
      const x = kid(kid(k, "wpg:grpSpPr"), "a:xfrm");
      let m = up || [1, 0, 0, 0, 1, 0];
      if (x) {
        const [off, ext, cOff, cExt] = ["a:off", "a:ext", "a:chOff", "a:chExt"].map((n) => kid(x, n));
        const w = up ? num(ext, "cx") || 0 : size.cx, h = up ? num(ext, "cy") || 0 : size.cy;
        const kx = w / (num(cExt, "cx") || w || 1), ky = h / (num(cExt, "cy") || h || 1);
        m = times(m, times(boxMatrix(x, w, h, up ? num(off, "x") || 0 : 0, up ? num(off, "y") || 0 : 0), [kx, 0, -kx * (num(cOff, "x") || 0), 0, ky, -ky * (num(cOff, "y") || 0)]));
      }
      readParts(k, m, size, out, more);
      known = true;
      continue;
    }
    const pic = k.name === "pic:pic";
    if (!pic && k.name !== "wps:wsp") continue;
    known = true;
    const spPr = kid(k, pic ? "pic:spPr" : "wps:spPr"), x = kid(spPr, "a:xfrm"), off = kid(x, "a:off"), ext = kid(x, "a:ext");
    const bw = up ? num(ext, "cx") || 0 : size.cx, bh = up ? num(ext, "cy") || 0 : size.cy;
    const m = times(up || [1, 0, 0, 0, 1, 0], boxMatrix(x, bw, bh, up ? num(off, "x") || 0 : 0, up ? num(off, "y") || 0 : 0));
    const to = ([px, py]) => [(m[0] * px + m[1] * py + m[2]) / HU_EMU, (m[3] * px + m[4] * py + m[5]) / HU_EMU];
    const w = (bw * Math.hypot(m[0], m[3])) / HU_EMU, h = (bh * Math.hypot(m[1], m[4])) / HU_EMU, mid = to([bw / 2, bh / 2]);
    const rot = (Math.round((Math.atan2(m[3], m[0]) * 180) / Math.PI) + 360) % 360;
    // x, y, w, h: the space it takes; box: its own size, turned by rot in that space
    const t = (rot * Math.PI) / 180, [c, s] = [Math.abs(Math.cos(t)), Math.abs(Math.sin(t))], tw = w * c + h * s, th = w * s + h * c;
    const upright = { x: mid[0] - tw / 2, y: mid[1] - th / 2, w: tw, h: th, ...(rot ? { rot, box: [w, h] } : {}) };
    if (pic) {
      const fill = kid(k, "pic:blipFill"), src = kid(fill, "a:srcRect");
      const crop = ["l", "t", "r", "b"].map((s) => Math.max(0, (num(src, s) || 0) / 100000));
      const ln = kid(spPr, "a:ln"), line = kid(ln, "a:noFill") ? undefined : drawColor(kid(ln, "a:solidFill"), ctx.theme);
      const border = line && { line, lineW: (num(ln, "w") || 9525) / HU_EMU, dash: LINE_DASH[val(kid(ln, "a:prstDash"), "val")] || "SOLID" };
      more.add(kid(fill, "a:blip")?.attrs["r:embed"], { ...upright, ...border, crop: crop.some(Boolean) && crop[0] + crop[2] < 1 && crop[1] + crop[3] < 1 ? crop : undefined });
      continue;
    }
    const look = readBox(k, ctx), prst = kid(spPr, "a:prstGeom"), name = prst?.attrs.prst;
    if (!look.blocks && !look.fill && !look.line) continue; // nothing to see
    if (look.blocks && rot) ctx.rotated++;
    const box = /^(rect|flowChartProcess)$/.test(name) ? "rect" : /^(roundRect|flowChartAlternateProcess|flowChartTerminator)$/.test(name) ? "round" : /^(ellipse|flowChartConnector)$/.test(name) ? "ellipse" : "";
    if (box && (look.blocks || rot % 180 === 0)) { out.push({ ...upright, ...look, round: box === "round", ellipse: box === "ellipse" }); continue; }
    const adj = Object.fromEntries(find(kid(prst, "a:avLst"), "a:gd").map((g) => [g.attrs.name, g.attrs.fmla]));
    const paths = box === "ellipse" ? [{ pts: ellipsePoints(bw, bh), closed: true, filled: true }] : box ? [{ pts: [[0, 0], [bw, 0], [bw, bh], [0, bh]], closed: true, filled: true }]
      : name ? presetPaths(name, bw, bh, adj) : customPaths(kids(kid(kid(spPr, "a:custGeom"), "a:pathLst"), "a:path"), bw, bh);
    if (!paths?.length) {
      if (look.blocks) out.push({ ...upright, ...look }); // its text in a plain box
      else ctx.skipped++;
      continue;
    }
    paths.forEach((p, i) => {
      const pts = p.pts.map(to), [xs, ys] = [0, 1].map((n) => pts.map((q) => q[n])), px = Math.min(...xs), py = Math.min(...ys);
      if (p.closed) pts.push(pts[0]);
      const part = { ...look, blocks: i ? undefined : look.blocks, fill: p.filled ? look.fill : undefined, x: px, y: py, w: Math.max(...xs) - px, h: Math.max(...ys) - py, pts: pts.map(([a, b]) => [a - px, b - py]) };
      if (part.fill || part.line || part.blocks) out.push(part);
    });
  }
  return known;
}

const H_REL = { page: "PAPER", margin: "PAGE", column: "COLUMN", character: "PARA" };
const V_REL = { page: "PAPER", margin: "PAGE", paragraph: "PARA", line: "PARA" };
function vmlAnchor(shape) {
  const st = Object.fromEntries((shape.attrs.style || "").split(";").map((x) => x.split(":").map((y) => y.trim())));
  if (st.position !== "absolute") return undefined;
  const len = (v) => { const m = /^(-?[\d.]+)(pt|in|cm|mm|px)?/.exec(v || ""); return m ? Math.round(m[1] * { pt: 100, in: 7200, cm: 7200 / 2.54, mm: 720 / 2.54, px: 75 }[m[2] || "px"]) : 0; };
  const type = kids(shape).find((k) => k.name === "w10:wrap")?.attrs.type;
  const place = (rel, v, off) => ({ rel, align: up(v), off: up(v) ? 0 : len(off) });
  const up = (v) => ({ left: "LEFT", center: "CENTER", right: "RIGHT", top: "TOP", bottom: "BOTTOM" })[v];
  return {
    wrap: type === "topAndBottom" ? "TOP_AND_BOTTOM" : type && type !== "none" ? "SQUARE" : +st["z-index"] < 0 ? "BEHIND_TEXT" : "IN_FRONT_OF_TEXT",
    h: place({ margin: "PAGE", page: "PAPER", char: "PARA" }[st["mso-position-horizontal-relative"]] || "COLUMN", st["mso-position-horizontal"], st["margin-left"]),
    v: place({ margin: "PAGE", page: "PAPER" }[st["mso-position-vertical-relative"]] || "PARA", st["mso-position-vertical"], st["margin-top"]),
    dist: ["left", "right", "top", "bottom"].map((k) => len(st["mso-wrap-distance-" + k])),
  };
}

function readAnchor(a) {
  const pos = (el, rel, aligns) => {
    const text = (k) => kid(el, k)?.kids.join("").trim();
    return { rel: rel[el?.attrs.relativeFrom] || "PAPER", align: aligns[text("wp:align")], off: Math.round((+text("wp:posOffset") || 0) / HU_EMU) };
  };
  const wrap = kid(a, "wp:wrapNone") ? (/^(1|true)$/.test(a.attrs.behindDoc || "") ? "BEHIND_TEXT" : "IN_FRONT_OF_TEXT")
    : kid(a, "wp:wrapTopAndBottom") ? "TOP_AND_BOTTOM" : "SQUARE";
  const dist = (k) => Math.round((num(a, k) || 0) / HU_EMU);
  return {
    wrap, h: pos(kid(a, "wp:positionH"), H_REL, { left: "LEFT", center: "CENTER", right: "RIGHT", inside: "INSIDE", outside: "OUTSIDE" }),
    v: pos(kid(a, "wp:positionV"), V_REL, { top: "TOP", center: "CENTER", bottom: "BOTTOM" }),
    byLine: kid(a, "wp:positionV")?.attrs.relativeFrom === "line",
    dist: [dist("distL"), dist("distR"), dist("distT"), dist("distB")],
  };
}

const DRAWN = new Set(["w:drawing", "w:pict", "w:object", "mc:AlternateContent"]);

const pageField = (instr) => ({ PAGE: "PAGE", NUMPAGES: "TOTAL_PAGE" })[/^\s*(\w+)/.exec(instr || "")?.[1].toUpperCase()];

function collectRuns(el, ctx, baseR, out, para) {
  for (const k of kids(el)) {
    switch (k.name) {
      case "w:r": {
        const direct = runProps(kid(k, "w:rPr"), ctx.theme);
        const rs = direct.rStyle ? resolveStyle(ctx.styles.styles, direct.rStyle).r : {};
        const props = { ...baseR, ...rs, ...direct };
        delete props.rStyle;
        for (const c of kids(k)) {
          const fld = para.fields.at(-1);
          if (c.name === "w:fldChar") {
            const type = c.attrs["w:fldCharType"];
            if (type === "begin") para.fields.push({ instr: "" });
            else if (fld && !fld.kind && (fld.kind = pageField(fld.instr))) out.push({ props, text: "", field: fld.kind });
            if (type === "end") para.fields.pop();
          } else if (c.name === "w:instrText") { if (fld) fld.instr += c.kids.join(""); }
          else if (para.fields.some((f) => f.kind)) continue; // the number Word last showed
          else if (c.name === "w:footnoteReference" || c.name === "w:endnoteReference") {
            const note = readNote(c, ctx);
            if (note) out.push({ props, text: "", note });
          } else if (c.name === "w:footnoteRef" || c.name === "w:endnoteRef") out.push({ props, text: "", noteMark: ctx.note });
          else if (c.name === "w:t") push(out, props, c.kids.filter((x) => typeof x === "string").join(""));
          else if (c.name === "w:tab" || c.name === "w:ptab") push(out, props, "\t");
          else if (c.name === "w:br" || c.name === "w:cr") {
            if (c.attrs["w:type"] === "page") para[out.length ? "breakAfter" : "pageBreak"] = true;
            else push(out, props, "\n");
          } else if (c.name === "w:noBreakHyphen") push(out, props, "-");
          else if (DRAWN.has(c.name)) for (const img of readPictures(c, ctx)) out.push({ props, text: "", img });
        }
        break;
      }
      case "w:fldSimple": {
        const field = pageField(k.attrs["w:instr"]);
        if (field) out.push({ props: { ...baseR, ...runProps(kid(kid(k, "w:r"), "w:rPr"), ctx.theme) }, text: "", field });
        else collectRuns(k, ctx, baseR, out, para);
        break;
      }
      case "w:hyperlink": case "w:ins": case "w:smartTag": case "w:customXml": case "w:moveTo":
        collectRuns(k, ctx, baseR, out, para); break;
      case "w:sdt": collectRuns(kid(k, "w:sdtContent"), ctx, baseR, out, para); break;
      case "mc:AlternateContent":
        for (const img of readPictures(k, ctx)) out.push({ props: baseR, text: "", img });
        break;
    }
  }
}
const same = (a, b) => ["bold", "italic", "underline", "strike", "script", "size", "ratio", "spacing", "fontH", "fontL", "color"].every((k) => a[k] === b[k]);
function push(out, props, text) {
  if (!text) return;
  const last = out[out.length - 1];
  if (last?.text && same(last.props, props)) last.text += text;
  else out.push({ props, text });
}

function readNote(ref, ctx) {
  const end = ref.name === "w:endnoteReference", kind = end ? "endnote" : "footnote";
  const el = ctx.notes[kind].get(ref.attrs["w:id"]);
  if (!el) return null;
  const note = { end, number: ++ctx.noteCount[kind] };
  const outer = [ctx.note, ctx.rels];
  ctx.note = note; ctx.rels = ctx.relsOf(`${kind}s.xml`);
  note.blocks = readBody(el, ctx);
  [ctx.note, ctx.rels] = outer;
  return note;
}

function readPara(p, ctx) {
  const pPr = kid(p, "w:pPr");
  const style = val(kid(pPr, "w:pStyle")) || ctx.styles.defaultP;
  const st = resolveStyle(ctx.styles.styles, style);
  const direct = paraProps(pPr);
  const base = mergeP(ctx.styles.defaults.p, ctx.cell?.p, st.p); // a table style sits below the paragraph style
  let pp = mergeP(base, direct);
  let marker = null;
  if (pp.numId && pp.numId !== "0") {
    marker = listMarker(ctx, pp.numId, pp.ilvl ?? 0);
    if (marker) pp = mergeP(base, marker.p, direct);
  }
  if (pp.beforeAuto) pp.before = 280; // "auto" is 14 pt, whatever the number next to it says
  if (pp.afterAuto) pp.after = 280;
  const baseR = { ...ctx.styles.defaults.r, ...ctx.cell?.r, ...st.r };
  const para = { kind: "p", style, pp, runs: [], heading: headingLevel(st.names, pp.outline), pageBreak: !!pp.pageBreak, fields: [] };
  collectRuns(p, ctx, baseR, para.runs, para);
  // a paragraph with nothing but a page break stays on the page before it
  if (para.pageBreak && !para.runs.length && !pp.pageBreak) { para.pageBreak = false; para.breakAfter = true; }
  // the last paragraph of a section: the next section starts a page
  para.sect = kid(pPr, "w:sectPr");
  if (ctx.newPage?.has(para.sect)) para.breakAfter = para.sectionEnd = true;
  // Hangul measures a floating picture from the line it is anchored in, Word from the paragraph's top
  const atTop = (r) => r.img?.anchor?.v.rel === "PARA" && !r.img.anchor.byLine;
  para.runs = [...para.runs.filter(atTop), ...para.runs.filter((r) => !atTop(r))];
  if (marker?.text) para.runs.unshift({ props: para.runs[0]?.props || baseR, text: marker.text, marker: true });
  para.empty = { props: { ...baseR, ...runProps(kid(pPr, "w:rPr"), ctx.theme) } }; // the paragraph mark sets the height of an empty line
  // Word has a stop of its own at a hanging indent
  if (!para.runs.some((r) => r.text?.includes("\t"))) delete pp.tabs;
  else if (pp.first < 0 && pp.left > 0) pp.tabs = { [pp.left]: { type: "LEFT", leader: "NONE" }, ...pp.tabs };
  return para;
}

function readTable(tbl, ctx) {
  const grid = kids(kid(tbl, "w:tblGrid"), "w:gridCol").map((g) => num(g, "w:w") || 0);
  const rows = [];
  const tblPr = kid(tbl, "w:tblPr"), look = kid(tblPr, "w:tblLook");
  const st = resolveTableStyle(ctx.styles.styles, val(kid(tblPr, "w:tblStyle")) || ctx.styles.defaultT);
  const direct = readBorders(kid(tblPr, "w:tblBorders"));
  const margins = { top: 0, left: 0, bottom: 0, right: 0, ...st.margins, ...readMargins(kid(tblPr, "w:tblCellMar")) };
  const trs = kids(tbl, "w:tr"), nCols = grid.length || 1;
  const outer = ctx.cell;
  for (const [r, tr] of trs.entries()) {
    const trPr = kid(tr, "w:trPr");
    const rowDirect = { ...direct, ...readBorders(kid(kid(tr, "w:tblPrEx"), "w:tblBorders")) };
    const row = { height: num(kid(trPr, "w:trHeight"), "w:val"), exact: kid(trPr, "w:trHeight")?.attrs["w:hRule"] === "exact", header: !!on(kid(trPr, "w:tblHeader")), whole: !!on(kid(trPr, "w:cantSplit")), cells: [] };
    let col = num(kid(trPr, "w:gridBefore"), "w:val") || 0;
    for (const tc of kids(tr, "w:tc")) {
      const tcPr = kid(tc, "w:tcPr");
      const span = num(kid(tcPr, "w:gridSpan"), "w:val") || 1;
      const vm = kid(tcPr, "w:vMerge");
      const parts = styleParts(st, look, r, col, trs.length, nCols);
      const merged = parts.reduce(mergePart, st.whole), last = col + span - 1;
      const own = readBorders(kid(tcPr, "w:tcBorders"));
      const pick = (b, side, area) => b[{ top: r === area.r0, bottom: r === area.r1, left: col === area.c0, right: last >= area.c1 }[side] ? side : side === "top" || side === "bottom" ? "insideH" : "insideV"];
      const all = { r0: 0, r1: trs.length - 1, c0: 0, c1: nCols - 1 };
      const edges = Object.fromEntries(["top", "left", "bottom", "right"].map((side) => {
        const layers = [pick(st.borders, side, all), pick(st.whole.borders || {}, side, all), ...parts.map((p) => pick(p.borders, side, p.area)), pick(rowDirect, side, all)];
        return [side, own[side] ? { ...own[side], own: true } : layers.filter(Boolean).at(-1)];
      }));
      const shade = readShade(tcPr);
      ctx.cell = { p: { ...outer?.p, ...merged.p }, r: { ...outer?.r, ...merged.r } };
      row.cells.push({
        col, colSpan: span, rowSpan: 1, width: num(kid(tcPr, "w:tcW"), "w:w"),
        merge: vm ? (val(vm) === "restart" ? "restart" : "cont") : null,
        vAlign: { center: "CENTER", bottom: "BOTTOM" }[val(kid(tcPr, "w:vAlign"))] || "TOP",
        margins: { ...margins, ...readMargins(kid(tcPr, "w:tcMar")) },
        edges, fill: shade !== undefined ? shade : merged.shade,
        blocks: readBody(tc, ctx),
      });
      ctx.cell = outer;
      col += span;
    }
    rows.push(row);
  }
  // Vertical merges: a "continue" cell extends the anchor above it
  rows.forEach((row, r) => {
    row.cells = row.cells.filter((c) => {
      if (c.merge !== "cont") return true;
      for (let u = r - 1; u >= 0; u--) {
        const a = rows[u].cells.find((x) => x.col === c.col && x.merge !== "cont");
        if (a) { a.rowSpan = r - u + 1; a.edges.bottom = c.edges.bottom; return false; }
      }
      return true;
    });
  });
  const cols = Math.max(grid.length, ...rows.map((r) => r.cells.reduce((m, c) => Math.max(m, c.col + c.colSpan), 0)));
  settleBorders(rows, cols);
  return { kind: "tbl", grid, cols, rows, align: { center: "CENTER", right: "RIGHT", end: "RIGHT" }[val(kid(tblPr, "w:jc"))] || "LEFT" };
}

function readBody(el, ctx) {
  const out = [];
  for (const k of kids(el)) {
    const prev = out[out.length - 1];
    if (k.name === "w:p") out.push(readPara(k, ctx));
    else if (k.name === "w:tbl") out.push(readTable(k, ctx));
    else if (k.name === "w:sdt") out.push(...readBody(kid(k, "w:sdtContent"), ctx));
    else if (k.name === "w:customXml") out.push(...readBody(k, ctx));
    const next = prev && out[out.indexOf(prev) + 1];
    if (prev?.breakAfter && next) { next.pageBreak = true; next.newSection = prev.sectionEnd; }
  }
  if (out[0]?.pp?.beforeAuto) out[0].pp.before = 0;
  // Word drops the space before the first paragraph after a page break, not after a section break
  for (const b of out) if (b.kind === "p" && b.pageBreak && !b.newSection && !(b.pp.pageBreak && ctx.mode < 15)) b.pp.before = 0;
  // Between two paragraphs Word uses the larger of "after" and "before" (none of a paragraph's own
  // between equal styles with contextualSpacing); Hangul adds the two up
  for (let i = 1; i < out.length; i++) {
    const a = out[i - 1], b = out[i];
    // Hangul ignores the space before a paragraph right below a table: make it the table's outer margin
    if (a.kind === "tbl" && b.kind === "p" && !b.pageBreak && b.pp.before) { a.gap = b.pp.before; b.pp.before = 0; }
    if (a.kind !== "p" || b.kind !== "p" || a.spaced === b) continue;
    a.spaced = b; // content controls run through here twice
    const box = (pp) => JSON.stringify([pp.borders, pp.shade, pp.left, pp.right]);
    if ((a.pp.borders || a.pp.shade) && box(a.pp) === box(b.pp)) a.pp.joinNext = b.pp.joinPrev = true;
    if (a.style === b.style && a.pp.contextual) a.pp.after = 0;
    if (a.style === b.style && b.pp.contextual) b.pp.before = 0;
    if (!b.pageBreak) b.pp.before = Math.max(0, (b.pp.before || 0) - (a.pp.after || 0));
    // Hangul draws a paragraph's border around the space before and after it too, and does not make room
    // for the distance between border and text: leave the gap to the neighbour without a border
    const boxed = (pp) => pp.shade || SIDES.some((k) => pp.borders?.[k]?.type);
    const room = (pp, side) => (pp.borders?.[side]?.type ? pp.borders[side].space * 20 : 0);
    const ba = boxed(a.pp) && !a.pp.joinNext, bb = boxed(b.pp) && !b.pp.joinPrev;
    if ((ba || bb) && !b.pageBreak) {
      const gap = (a.pp.after || 0) + (b.pp.before || 0) + (ba ? room(a.pp, "bottom") : 0) + (bb ? room(b.pp, "top") : 0);
      a.pp.after = ba ? 0 : gap; b.pp.before = ba && !bb ? gap : 0;
      if (ba && bb && gap) { // two different boxes: only an empty paragraph can keep them apart
        const spacer = { kind: "p", pp: { line: gap, lineRule: "exact" }, runs: [], heading: 0, empty: { props: { size: 1 } }, spaced: b };
        a.spaced = spacer; out.splice(i++, 0, spacer);
      }
    }
  }
  // Word drops the space before a paragraph that starts a page, Hangul only the space after one that ends a page
  const plain = (b) => b.kind === "p" && !b.pp.borders && !b.pp.shade;
  for (let i = 1; i < out.length; i++) {
    const a = out[i - 1], b = out[i];
    if (plain(a) && plain(b) && !b.pageBreak && b.pp.before) { a.pp.after = (a.pp.after || 0) + b.pp.before; b.pp.before = 0; }
  }
  return out;
}

const filled = (blocks) => blocks.some((b) => (b.kind === "tbl" ? b.rows.some((r) => r.cells.some((c) => filled(c.blocks))) : b.runs.some((r) => r.text.trim() || r.img || r.field)));

// The sections in order: page setup, headers and footers (a section without its own keeps the
// previous section's), and how it starts
function readSections(sects, ctx, part, evenOdd) {
  const refs = {}, warnings = new Set();
  const read = (kind, type) => {
    const file = refs[kind + type], xml = file && part(file);
    if (!xml) return [];
    const outer = ctx.rels;
    ctx.rels = ctx.relsOf(file.replace("word/", ""));
    const blocks = readBody(kid(parseXml(xml), kind === "header" ? "w:hdr" : "w:ftr"), ctx);
    ctx.rels = outer;
    return filled(blocks) ? blocks : [];
  };
  const list = sects.map((el) => {
    const sz = kid(el, "w:pgSz"), mar = kid(el, "w:pgMar"), pg = kid(el, "w:pgNumType"), titlePg = !!on(kid(el, "w:titlePg"));
    const page = {
      w: num(sz, "w:w") ?? 11906, h: num(sz, "w:h") ?? 16838, landscape: sz?.attrs["w:orient"] === "landscape",
      top: num(mar, "w:top") ?? 1440, bottom: num(mar, "w:bottom") ?? 1440, left: num(mar, "w:left") ?? 1440, right: num(mar, "w:right") ?? 1440,
      header: num(mar, "w:header") ?? 720, footer: num(mar, "w:footer") ?? 720, gutter: num(mar, "w:gutter") ?? 0,
    };
    const hf = [], hide = {};
    for (const kind of ["header", "footer"]) {
      for (const r of kids(el, `w:${kind}Reference`)) refs[kind + r.attrs["w:type"]] = ctx.rels.get(r.attrs["r:id"]);
      const main = read(kind, "default"), even = evenOdd ? read(kind, "even") : [];
      if (main.length) hf.push({ kind, page: evenOdd ? "ODD" : "BOTH", blocks: main });
      if (even.length) hf.push({ kind, page: "EVEN", blocks: even });
      if (titlePg) {
        const first = read(kind, "first");
        if (!first.length) hide[kind] = true;
        else if (plainText(first) !== plainText(main)) warnings.add("첫 쪽 전용 머리말·꼬리말은 한글에 같은 기능이 없어 옮기지 않았습니다.");
      }
    }
    const start = num(pg, "w:start"), format = pg?.attrs["w:fmt"];
    return { page, titlePg, hf, hide, start, format, inPage: /^(continuous|nextColumn)$/.test(val(kid(el, "w:type")) || ""), key: JSON.stringify([page, titlePg, format, refs]) };
  });
  list.forEach((s, i) => {
    const before = list[i - 1], sameSize = s.page.w === before?.page.w && s.page.h === before?.page.h;
    s.newPage = i > 0 && !(s.inPage && sameSize); // Word cannot change the paper within a page
    // what needs a section of its own in Hangul; the rest is at most a page break.
    // ponytail: a section that starts within a page keeps the setup of the one above it
    s.own = i === 0 || (s.newPage && (s.start != null || s.titlePg || s.key !== before.key));
  });
  return { list, warnings: [...warnings] };
}

export function readDocx(bytes) {
  const z = unzipSync(bytes);
  const part = (n) => (z[n] ? strFromU8(z[n]) : null);
  const theme = readTheme(part("word/theme/theme1.xml"));
  const ctx = {
    theme, styles: readStyles(part("word/styles.xml"), theme), numbering: readNumbering(part("word/numbering.xml")),
    counters: {}, skipped: 0, rotated: 0, has: (n) => !!z[n],
    notes: {}, noteCount: { footnote: 0, endnote: 0 }, note: null,
    relsOf: (name) => {
      const rels = part(`word/_rels/${name}.rels`), map = new Map();
      for (const r of kids(rels && kid(parseXml(rels), "Relationships"), "Relationship")) {
        const t = r.attrs.Target || "";
        if (r.attrs.TargetMode !== "External") map.set(r.attrs.Id, t[0] === "/" ? t.slice(1) : "word/" + t);
      }
      return map;
    },
  };
  ctx.rels = ctx.relsOf("document.xml");
  for (const kind of ["footnote", "endnote"]) {
    const xml = part(`word/${kind}s.xml`);
    ctx.notes[kind] = new Map(kids(xml && kid(parseXml(xml), `w:${kind}s`), `w:${kind}`).map((e) => [e.attrs["w:id"], e]));
  }
  const body = kid(kid(parseXml(part("word/document.xml")), "w:document"), "w:body");
  if (!body) throw new Error("DOCX 본문(word/document.xml)을 찾을 수 없습니다");
  const settings = part("word/settings.xml");
  ctx.mode = +/w:name="compatibilityMode"[^>]*w:val="(\d+)"/.exec(settings || "")?.[1] || 12;
  // each section is described at its end: in its last paragraph, the last one in the body
  const sects = [...find(body, "w:pPr").map((p) => kid(p, "w:sectPr")).filter(Boolean), kid(body, "w:sectPr")];
  const evenOdd = !!on(kid(settings && kid(parseXml(settings), "w:settings"), "w:evenAndOddHeaders"));
  const { list, warnings } = readSections(sects, ctx, part, evenOdd);
  ctx.newPage = new Set(sects.filter((_, i) => list[i + 1]?.newPage));
  const blocks = readBody(body, ctx);
  const sections = [];
  let at = 0;
  const open = (s) => { if (s.own) sections.push({ ...s, blocks: [] }); };
  open(list[0]);
  for (const b of blocks) {
    sections.at(-1).blocks.push(b);
    if (b.sect && list[at + 1]) open(list[++at]);
  }
  for (const s of sections) if (s.blocks[0]) s.blocks[0].pageBreak = false; // the section itself starts the page
  const tabStep = num(kid(settings && kid(parseXml(settings), "w:settings"), "w:defaultTabStop"), "w:val") || 720;
  // When an indent among the defaults is given both in letters (1/100) and as a length, and the two disagree,
  // Word keeps room for a header and a footer that are not there: one empty default paragraph each
  const base = resolveStyle(ctx.styles.styles, ctx.styles.defaultP), pp = mergeP(ctx.styles.defaults.p, base.p);
  const letter = ({ ...ctx.styles.defaults.r, ...base.r }.size || 10) / 5; // twips per 1/100
  const bare = [ctx.styles.defaults.p, base.p].some((x) => x.inLetters?.some(([n, len]) => Math.abs(n * letter - len) > 1))
    ? { kind: "p", pp: { ...pp, before: pp.beforeAuto ? 0 : pp.before, after: pp.afterAuto ? 280 : pp.after }, runs: [], empty: { props: { ...ctx.styles.defaults.r, ...base.r } } } : null;
  // as a number, or only as a list of widths
  const columns = Math.max(1, ...sects.map((s) => { const c = kid(s, "w:cols"); return Math.max(num(c, "w:num") ?? 1, kids(c, "w:col").length); }));
  // a text box is there twice, the second time for old versions
  const equations = ["document", "footnotes", "endnotes"].reduce((sum, n) => sum + (part(`word/${n}.xml`) || "").replace(/<mc:Fallback>[\s\S]*?<\/mc:Fallback>/g, "").split(/<m:oMath[\s>]/).length - 1, 0);
  return { sections, blocks, bare, columns, equations, warnings, tabStep, skipped: ctx.skipped, rotated: ctx.rotated, file: (n) => z[n] };
}

// ---------- HWPX writing ----------
const HU = 5; // HWPUNIT per twip (1 pt = 20 twips = 100 HWPUNIT)
const esc = (s) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const LANGS = ["HANGUL", "LATIN", "HANJA", "JAPANESE", "OTHER", "SYMBOL", "USER"];
const ALL7 = (v) => `hangul="${v}" latin="${v}" hanja="${v}" japanese="${v}" other="${v}" symbol="${v}" user="${v}"`;

const WIDTHS = [0.1, 0.12, 0.15, 0.2, 0.25, 0.3, 0.4, 0.5, 0.6, 0.7, 1, 1.5, 2, 3, 4, 5];
const LINE_TYPE = [[/^triple|^thinThickThin/, "SLIM_THICK_SLIM"], [/^thinThick/, "SLIM_THICK"], [/^thickThin/, "THICK_SLIM"], [/^doubleWave/, "DOUBLEWAVE"], [/^wave/, "WAVE"],
  [/^double/, "DOUBLE_SLIM"], [/^dotDotDash/, "DASH_DOT_DOT"], [/^dotDash|^dashDot/, "DASH_DOT"], [/^dotted/, "DASH"], [/^dash/, "DOT"]]; // the last two as in LEADER: Hangul draws them the other way round

// Height of a "single" line in Word per point of font size, measured in Word (20 pt). Korean fonts take
// 1.3 times the height in the font file (OS/2 usWinAscent + usWinDescent), others the height itself
const KOREAN = [[/^(맑은 고딕|Malgun Gothic)/i, 1.73], [/^(함초롬|HCR |한컴 ?고딕|Hancom Gothic|한컴 ?산뜻돋움|Han Santteut)/i, 1.691], [/^(나눔고딕|NanumGothic)(?! ?코딩|Coding)/i, 1.496],
  [/^(바탕|굴림|돋움|궁서|새굴림|HY|한양|Batang|Gulim|Dotum|Gungsuh|New Gulim)/i, 1.301], [/^휴먼명조/, 1.371], [/^휴먼(모음T|엑스포)/, 1.451], [/^휴먼옛체/, 1.375],
  [/^휴먼편지체/, 1.512], [/^휴먼아미체/, 1.404], [/^휴먼매직체/, 1.305], [/^휴먼둥근헤드라인/, 1.355], [/^한컴 ?말랑말랑/, 1.679], [/^한컴 훈민정음/, 1.404], [/^Noto Sans (CJK )?KR/i, 1.882], [/^Noto Serif (CJK )?KR/i, 1.869]];
const LATIN = [[/^(Calibri|Aptos|Candara|Constantia|Corbel|Impact)/i, 1.221], [/^(Cambria|Consolas)/i, 1.172], [/^(Arial|Times New Roman|Liberation|Helvetica)/i, 1.15], [/^Segoe UI/i, 1.331],
  [/^Verdana/i, 1.216], [/^Tahoma/i, 1.207], [/^(Georgia|Courier New|Microsoft Sans Serif|Franklin Gothic)/i, 1.135], [/^Trebuchet/i, 1.161], [/^Century Gothic/i, 1.226], [/^Garamond/i, 1.125], [/^Comic Sans/i, 1.394],
  [/^Palatino/i, 1.349], [/^Book Antiqua/i, 1.243], [/^Lucida Console/i, 1], [/^Open Sans/i, 1.361], [/^Andika/i, 1.613], [/^(SimSun|MS Gothic|MS Mincho|MS 明朝|MS ゴシック)/i, 1.297], [/^(Yu |游)/i, 1.674], [/^(Microsoft (YaHei|JhengHei)|PMingLiU)/i, 1.73]];
const HAN = /[\u1100-\u11ff\u2e80-\u9fff\uac00-\ud7af\uf900-\ufaff\uff00-\uffef]/;
const DEFAULT_H = "맑은 고딕"; // what Word draws Korean text in when nothing names a font for it
const look = (table, font) => table.find(([re]) => re.test(font))?.[1];
// Word draws Korean text in Batang when the font is missing or has no Korean, in Malgun Gothic next to a few
const koreanLine = (font = DEFAULT_H) => look(KOREAN, font) ?? (/^(Times New Roman|MS |Yu |游|Microsoft (YaHei|JhengHei))/i.test(font) ? 1.73 : 1.301);
const latinLine = (font = DEFAULT_H) => look(KOREAN, font) ?? look(LATIN, font) ?? 1.2;
// Width of a space over the font size in the fonts Word finds; those of Windows and Office (바탕, 굴림, HY…) have a third
const SPACE = [[/^(바탕|굴림|돋움|궁서)체/, 0.5], [/^맑은 고딕/, 0.352], [/^(함초롬|한컴 ?말랑)/, 0.3], [/^(한컴 ?고딕|한컴 ?산뜻돋움)/, 0.264], [/^나눔고딕/, 0.28], [/^휴먼모음T/, 0.551], [/^휴먼둥근헤드라인/, 0.5], [/^휴먼/, 0.4], [/^Noto Sans/, 0.22], [/^Noto Serif/, 0.259]];
const spaceOf = (font = "") => SPACE.find(([re]) => re.test(font))?.[1] ?? 1 / 3;
// What a font's space lacks to half an em, in pt: Hangul's own spaces are that wide (useFontSpace="0")
export const halfSpaceRest = ({ fontH, fontL = fontH, size, ratio }) => ((0.5 - spaceOf(fontL)) * (size || 10) * (ratio || 100)) / 100;
// ponytail: other Latin fonts count as 1.2; a document grid (w:docGrid type="lines") is ignored
function lineShape(b) {
  let runs = b.runs.filter((r) => r.text?.trim());
  if (!runs.length) runs = b.runs.filter((r) => r.text);
  let size = 0, line = 0;
  for (const r of runs.length ? runs : [{ props: b.empty.props, text: "" }]) { // an empty line takes the Latin font
    const { fontH, fontL = fontH, size: s = 10, korean } = r.props, han = HAN.test(r.text);
    const latin = !han || [...r.text].some((c) => c.trim() && !HAN.test(c));
    size = Math.max(size, s);
    line = Math.max(line, s * Math.max(han || korean ? koreanLine(fontH) : 0, latin ? latinLine(fontL) : 0));
  }
  // A line of nothing but pictures is as high as they are (measured in Word)
  const pics = b.runs.some((r) => r.img && !r.img.anchor) && !b.runs.some((r) => r.text?.trim() || r.field || r.note || r.noteMark);
  return { size, factor: line / size, pics };
}

// Height of a line in HWPUNIT, as Word has it
function lineHeight(b) {
  const { size, factor } = lineShape(b), pp = b.pp, one = size * factor * 100;
  if (!pp.line || !pp.lineRule || pp.lineRule === "auto") return one * ((pp.line || 240) / 240);
  return pp.lineRule === "exact" ? pp.line * HU : Math.max(one, pp.line * HU);
}

// Lines a paragraph takes in a cell. ponytail: letter widths are guessed (1 em Korean, 0.55 em the rest)
const cellWidth = (t, c) => t.grid.slice(c.col, c.col + c.colSpan).reduce((a, b) => a + (b || 0), 0) - c.margins.left - c.margins.right; // twips
const linesIn = (b, width) => b.runs.map((r) => r.text || "").join("").split("\n").reduce((n, s) =>
  n + Math.max(1, Math.ceil(([...s].reduce((x, ch) => x + (HAN.test(ch) ? 1 : 0.55), 0) * lineShape(b).size * 20) / Math.max(width, 200))), 0);

// Word adds the padding to a row height written in the file: the top one to an exact height, both and the border to a minimum
const givenHeight = (r) => (r.height ? r.height + Math.max(0, ...r.cells.map((c) => (r.exact ? c.margins.top
  : c.margins.top + c.margins.bottom + (c.edges.top?.type ? c.edges.top.sz * 2.5 : 0)))) : 0);

// Height of a header or footer in twips. ponytail: a paragraph outside a table counts as one line, a wrapped one comes out short
const storyHeight = (blocks, width) => blocks.reduce((sum, b) => sum + (b.kind === "p"
  ? (b.pp.before || 0) + (b.pp.after || 0) + Math.max((lineHeight(b) / HU) * (width ? linesIn(b, width) : 1), ...b.runs.map((r) => (r.img && !r.img.anchor ? r.img.h / HU : 0)))
  : b.rows.reduce((h, row) => h + (row.exact && row.height ? givenHeight(row)
    : Math.max(givenHeight(row), ...row.cells.map((c) => (c.rowSpan > 1 ? 0 : c.margins.top + c.margins.bottom + storyHeight(c.blocks, cellWidth(b, c)))))), 0)), 0);

// Word starts a row with a minimum height only where that height still fits on the page, Hangul where a line of text
// fits. Follow the page as Word fills it and break the page before such a row. Sizes in twips.
// Heights are estimates (see linesIn) and a wrong break is worse than none: it must hold for wider and narrower
// letters, and only counts as long as the start of the page is certain. ponytail: tables further on stay as they are
function followPages(blocks, w, h) {
  const moves = (scale) => {
    const found = new Set();
    let y = 0, sure = true;
    const add = (size) => { y += size; if (y > h) { y %= h; sure = false; } };
    blocks.forEach((b, i) => {
      if (b.pageBreak) { y = 0; sure = true; }
      if (b.kind === "p") return add(storyHeight([b], (w - (b.pp.left || 0) - (b.pp.right || 0)) * scale));
      const wide = { ...b, grid: b.grid.map((g) => g * scale) };
      b.rows.forEach((row, r) => {
        const given = givenHeight(row);
        if (given && given < h && y + given > h) {
          if (sure) found.add(`${i} ${r}`);
          y = 0;
        }
        add(storyHeight([{ ...wide, rows: [row] }]));
      });
      add(b.gap || 0);
    });
    return found;
  };
  const [a, ...rest] = [1.1, 1.02, 1.2].map(moves); // linesIn counts spaces too wide
  for (const key of [...a].filter((k) => rest.every((s) => s.has(k))).reverse()) { // from the end: the places stay valid
    let [i, r] = key.split(" ").map(Number);
    const b = blocks[i];
    if (r) { // Hangul has no such setting for a row: two tables, unless a cell or repeated heading rows span the place
      if (rowLines(b, b.rows[r]) <= 1) continue; // nothing in it to break
      if (b.rows[0].header || b.rows.some((row, k) => k < r && row.cells.some((c) => k + c.rowSpan > r))) continue;
      blocks.splice(i, 1, { ...b, rows: b.rows.slice(0, r), gap: 0 }, { ...b, rows: b.rows.slice(r), pageBreak: true });
      continue;
    }
    while (i > 0 && blocks[i - 1].kind === "p" && blocks[i - 1].pp.keepNext && !blocks[i].pageBreak) i--; // headings go along
    if (i) blocks[i].pageBreak = true;
  }
}

// Word centres text in its line, Hangul puts the whole gap below it: half of that gap, in HWPUNIT
function halfLead(pp, { size, factor }) {
  if (pp.line && pp.lineRule && pp.lineRule !== "auto") return Math.max(0, Math.round((pp.line * HU - size * 100) / 2));
  return Math.max(0, Math.round(size * (factor * ((pp.line || 240) / 240) - 1) * 50));
}

class Header {
  constructor(xml) {
    this.xml = xml;
    this.fonts = [...xml.matchAll(/<hh:fontface lang="HANGUL"[\s\S]*?<\/hh:fontface>/g)][0][0]
      .match(/face="[^"]*"/g).map((f) => f.slice(6, -1));
    this.baseFonts = this.fonts.length;
    this.chars = new Map(); this.charNext = this.count("charProperties");
    this.paras = new Map(); this.paraNext = this.count("paraProperties");
    this.tabs = new Map(); this.tabNext = this.count("tabProperties");
    this.fills = new Map(); this.fillNext = this.count("borderFills") + 1; // ids start at 1
  }
  count(tag) { return +new RegExp(`<hh:${tag} itemCnt="(\\d+)"`).exec(this.xml)[1]; }
  font(name) {
    if (!name) return 0;
    let i = this.fonts.indexOf(name);
    if (i < 0) { i = this.fonts.length; this.fonts.push(name); }
    return i;
  }
  // In a document whose own language is Korean, Word draws Latin letters and digits in the Korean font too
  char(r) {
    const h = this.font(r.fontH || DEFAULT_H), l = this.font(r.korean ? (look(LATIN, r.fontH) && !/^Arial Unicode/i.test(r.fontH) ? "바탕" : r.fontH || DEFAULT_H) : r.fontL || r.fontH || DEFAULT_H);
    const size = Math.round((r.size || 10) * 100);
    // Hangul counts letter spacing in % of the font size
    const ratio = Math.min(200, Math.max(50, r.ratio || 100)), spacing = Math.min(50, Math.max(-50, Math.round(((r.spacing || 0) * HU * 100) / size)));
    const key = [h, l, size, ratio, spacing, !!r.halfSpace, r.color, !!r.bold, !!r.italic, !!r.underline, !!r.strike, r.script || ""].join("|");
    if (!this.chars.has(key)) {
      const id = this.charNext++;
      this.chars.set(key, `<hh:charPr id="${id}" height="${size}" textColor="${r.color || "#000000"}" shadeColor="none" useFontSpace="${r.halfSpace ? 0 : 1}" useKerning="0" symMark="NONE" borderFillIDRef="1">`
        + `<hh:fontRef hangul="${h}" latin="${l}" hanja="${h}" japanese="${h}" other="${l}" symbol="${l}" user="${l}"/>`
        + `<hh:ratio ${ALL7(ratio)}/><hh:spacing ${ALL7(spacing)}/><hh:relSz ${ALL7(100)}/><hh:offset ${ALL7(0)}/>`
        + (r.italic ? "<hh:italic/>" : "") + (r.bold ? "<hh:bold/>" : "")
        + (r.underline ? '<hh:underline type="BOTTOM" shape="SOLID" color="#000000"/>' : "")
        + (r.strike ? '<hh:strikeout shape="SOLID" color="#000000"/>' : "")
        + (r.script ? `<hh:${r.script === "sup" ? "supscript" : "subscript"}/>` : "")
        + "</hh:charPr>");
    }
    return /id="(\d+)"/.exec(this.chars.get(key))[1];
  }
  tab(tabs) {
    const items = Object.entries(tabs || {}).filter(([pos, t]) => t && pos > 0).sort((a, b) => a[0] - b[0]);
    if (!items.length) return 0;
    // like Hangul: HWPUNIT for current readers, doubled for old ones
    const body = items.map(([pos, t]) => {
      const item = (v, unit) => `<hh:tabItem pos="${v}" type="${t.type}" leader="${t.leader}"${unit}/>`;
      return `<hp:switch><hp:case hp:required-namespace="http://www.hancom.co.kr/hwpml/2016/HwpUnitChar">${item(pos * HU, ' unit="HWPUNIT"')}</hp:case><hp:default>${item(pos * HU * 2, "")}</hp:default></hp:switch>`;
    }).join("");
    if (!this.tabs.has(body)) this.tabs.set(body, `<hh:tabPr id="${this.tabNext++}" autoTabLeft="0" autoTabRight="0">${body}</hh:tabPr>`);
    return /id="(\d+)"/.exec(this.tabs.get(body))[1];
  }
  // factor: height of a single line over the font size, what Hangul's percentage counts
  para(pp, heading, shape = { size: 10, factor: 1.6 }) {
    const { factor } = shape;
    const left = (pp.left || 0) * HU, right = (pp.right || 0) * HU, first = (pp.first || 0) * HU;
    // HWPX indents a hanging first line by moving the left edge; Word keeps the left edge
    const m = { intent: first, left: first < 0 ? left + first : left, right, prev: (pp.before || 0) * HU, next: (pp.after || 0) * HU };
    let ls = { type: "PERCENT", value: Math.round(factor * 100) };
    const auto = !pp.lineRule || pp.lineRule === "auto";
    if (shape.pics && (!pp.line || auto)) ls.value = Math.round(100 + Math.max(0, (pp.line || 240) / 240 - 1) * factor * 100);
    else if (pp.line && auto) ls.value = Math.round((pp.line / 240) * factor * 100);
    else if (pp.line && pp.lineRule === "exact") ls = { type: "FIXED", value: pp.line * HU };
    else if (pp.line && pp.lineRule === "atLeast") ls = { type: "AT_LEAST", value: pp.line * HU };
    const align = pp.align || "LEFT";
    const edges = pp.borders || {}, boxed = pp.shade || ["top", "left", "bottom", "right"].some((k) => edges[k]?.type);
    const fill = boxed ? this.fill(edges, pp.shade) : 1;
    const lead = boxed ? halfLead(pp, shape) : 0;
    const gap = (side) => Math.max(0, (edges[side]?.type ? edges[side].space * 100 : 0) + ({ top: lead, bottom: -lead }[side] || 0));
    const joined = boxed && (pp.joinNext || pp.joinPrev) ? 1 : 0;
    const tab = this.tab(pp.tabs);
    const breaks = pp.wordWrap === false ? "KEEP_WORD" : "BREAK_WORD"; // named the wrong way round: KEEP_WORD breaks between any two letters
    const keep = `widowOrphan="${pp.widow === false ? 0 : 1}" keepWithNext="${pp.keepNext ? 1 : 0}" keepLines="${pp.keepLines ? 1 : 0}"`;
    const key = [align, breaks, keep, heading, tab, fill, joined, gap("left"), gap("right"), gap("top"), gap("bottom"), m.intent, m.left, m.right, m.prev, m.next, ls.type, ls.value].join("|");
    if (!this.paras.has(key)) {
      const id = this.paraNext++;
      const hm = (t, v) => `<hc:${t} value="${Math.round(v)}" unit="HWPUNIT"/>`;
      this.paras.set(key, `<hh:paraPr id="${id}" tabPrIDRef="${tab}" condense="0" fontLineHeight="0" snapToGrid="0" suppressLineNumbers="0" checked="0" textDir="AUTO">`
        + `<hh:align horizontal="${align}" vertical="BASELINE"/>`
        + (heading ? `<hh:heading type="OUTLINE" idRef="0" level="${heading - 1}"/>` : '<hh:heading type="NONE" idRef="0" level="0"/>')
        + `<hh:breakSetting breakLatinWord="KEEP_WORD" breakNonLatinWord="${breaks}" ${keep} pageBreakBefore="0" lineWrap="BREAK"/>`
        + '<hh:autoSpacing eAsianEng="0" eAsianNum="0"/>'
        + `<hh:margin>${hm("intent", m.intent)}${hm("left", m.left)}${hm("right", m.right)}${hm("prev", m.prev)}${hm("next", m.next)}</hh:margin>`
        + `<hh:lineSpacing type="${ls.type}" value="${Math.round(ls.value)}" unit="HWPUNIT"/>`
        // neighbours with the same border share one box, as in Word
        + `<hh:border borderFillIDRef="${fill}" offsetLeft="${gap("left")}" offsetRight="${gap("right")}" offsetTop="${gap("top")}" offsetBottom="${gap("bottom")}" connect="${joined}" ignoreMargin="0"/>`
        + "</hh:paraPr>");
    }
    return /id="(\d+)"/.exec(this.paras.get(key))[1];
  }
  // Borders and background of a cell
  fill(edges, face) {
    const line = (side) => {
      const b = edges[side];
      if (!b?.type) return `<hh:${side}Border type="NONE" width="0.1 mm" color="#000000"/>`;
      const type = LINE_TYPE.find(([re]) => re.test(b.type))?.[1] || "SOLID";
      // Word gives the thickness of one line in 1/8 pt, Hangul that of the whole border in fixed steps
      const mm = (b.sz / 8) * (25.4 / 72) * (/DOUBLE|THICK/.test(type) ? 3 : 1);
      const width = WIDTHS.reduce((a, w) => (Math.abs(w - mm) < Math.abs(a - mm) ? w : a));
      return `<hh:${side}Border type="${type}" width="${width < 1 ? width : width.toFixed(1)} mm" color="${b.color}"/>`;
    };
    const body = ["left", "right", "top", "bottom"].map(line).join("")
      + (face ? `<hc:fillBrush xmlns:hc="http://www.hancom.co.kr/hwpml/2011/core"><hc:winBrush faceColor="${face}" hatchColor="#999999" alpha="0"/></hc:fillBrush>` : "");
    if (!this.fills.has(body)) {
      const id = this.fillNext++;
      this.fills.set(body, `<hh:borderFill id="${id}" threeD="0" shadow="0" centerLine="NONE" breakCellSeparateLine="0"><hh:slash type="NONE" Crooked="0" isCounter="0"/><hh:backSlash type="NONE" Crooked="0" isCounter="0"/>${body}</hh:borderFill>`);
    }
    return /id="(\d+)"/.exec(this.fills.get(body))[1];
  }
  toString() {
    let x = this.xml;
    const add = (tag, items, next) => {
      x = x.replace(new RegExp(`<hh:${tag} itemCnt="\\d+">`), `<hh:${tag} itemCnt="${next}">`)
        .replace(`</hh:${tag}>`, [...items.values()].join("") + `</hh:${tag}>`);
    };
    add("charProperties", this.chars, this.charNext);
    add("tabProperties", this.tabs, this.tabNext);
    add("paraProperties", this.paras, this.paraNext);
    add("borderFills", this.fills, this.fillNext - 1);
    const extra = this.fonts.slice(this.baseFonts);
    if (extra.length) {
      for (const lang of LANGS) {
        x = x.replace(new RegExp(`(<hh:fontface lang="${lang}" fontCnt=")(\\d+)("[\\s\\S]*?)(</hh:fontface>)`), (_, a, n, body, end) =>
          a + (+n + extra.length) + body
          + extra.map((f, i) => `<hh:font id="${+n + i}" face="${esc(f)}" type="TTF" isEmbedded="0"/>`).join("") + end);
      }
    }
    return x;
  }
}

// Width and height of a picture in pixels, from the start of the file
function pixels(d) {
  const at = (i, n, little) => { let v = 0; for (let k = 0; k < n; k++) v = v * 256 + (d[little ? i + n - 1 - k : i + k] || 0); return v; };
  if (at(0, 4) === 0x89504e47) return [at(16, 4), at(20, 4)]; // PNG
  if (at(0, 3) === 0x474946) return [at(6, 2, true), at(8, 2, true)]; // GIF
  if (at(0, 2) === 0x424d) return [at(18, 4, true), at(22, 4, true)]; // BMP
  if (at(0, 2) === 0xffd8) for (let i = 2; i < d.length && d[i] === 0xff; i += 2 + at(i + 2, 2)) // JPEG: up to the frame header
    if (d[i + 1] >= 0xc0 && d[i + 1] <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(d[i + 1])) return [at(i + 7, 2), at(i + 5, 2)];
  return null;
}

// Pictures used by the body: one BinData part per media file
class Pictures {
  constructor(read) { this.read = read; this.maxH = 0; this.items = new Map(); this.seq = 0; }
  write(img, maxW, head) {
    const a = img.anchor;
    // Floating pictures may sit in the margins; inline ones must fit the column or cell
    const fit = a ? 1 : Math.min(1, maxW / img.w, this.maxH / img.h);
    const w = Math.max(1, Math.round(img.w * fit)), h = Math.max(1, Math.round(img.blocks ? img.h : img.h * fit)); // a narrower box needs its height
    const u32 = (v) => v >>> 0; // Hangul stores negative offsets as unsigned
    const I = 'e1="1" e2="0" e3="0" e4="0" e5="1" e6="0"';
    let [dl, dr, dt, db] = a?.dist || [0, 0, 0, 0];
    // Hangul aligns the outer margin, Word the picture itself
    if (a?.h.align === "RIGHT") dr = 0; else if (a?.h.align === "LEFT") dl = 0;
    const pos = a
      ? `treatAsChar="0" affectLSpacing="0" flowWithText="${a.v.rel === "PARA" && !/TEXT$/.test(a.wrap) ? 1 : 0}" allowOverlap="1" holdAnchorAndSO="0" vertRelTo="${a.v.rel}" horzRelTo="${a.h.rel}" vertAlign="${a.v.align || "TOP"}" horzAlign="${a.h.align || "LEFT"}" vertOffset="${u32(a.v.off)}" horzOffset="${u32(a.h.off)}"`
      : 'treatAsChar="1" affectLSpacing="0" flowWithText="1" allowOverlap="0" holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="PARA" vertAlign="TOP" horzAlign="LEFT" vertOffset="0" horzOffset="0"';
    const place = `<hp:sz width="${w}" widthRelTo="ABSOLUTE" height="${h}" heightRelTo="ABSOLUTE" protect="0"/><hp:pos ${pos}/><hp:outMargin left="${dl}" right="${dr}" top="${dt}" bottom="${db}"/>`;
    const wrap = a?.wrap || "TOP_AND_BOTTOM";
    const scaled = (p) => ({ ...p, box: p.box?.map((v) => v * fit), pts: p.pts?.map((q) => q.map((v) => v * fit)) });
    if (this.preview && !img.parts && !img.pts && !img.ellipse && !img.rot && img.blocks?.some((b) => b.kind !== "p")) return this.cell(img, w, h, wrap, place, head);
    if (!img.parts) return this.part({ ...scaled(img), x: 0, y: 0, w, h }, this.attrs(a ? this.seq + 1 : 0, wrap, 0), place, head);
    const inside = img.parts.map((p) => this.part({ ...scaled(p), x: p.x * fit, y: p.y * fit, w: p.w * fit, h: p.h * fit }, this.attrs(0, wrap, 1), "", head)).join("");
    return `<hp:container ${this.attrs(a ? this.seq + 1 : 0, wrap, 0)}>${frame({ x: 0, y: 0, w, h })}${inside}${place}</hp:container>`;
  }
  // A text box as a table of one cell, for the page view only: in the tables of a text box rhwp leaves out the
  // tables inside and gets the heights wrong. Round corners and gradients are lost
  cell(p, w, h, wrap, place, head) {
    const [il, ir, it, ib] = p.inset.map(Math.round), edge = p.line && { type: "single", sz: p.lineW * 0.08, color: p.line };
    const fill = head.fill({ left: edge, right: edge, top: edge, bottom: edge }, p.fill);
    return `<hp:tbl ${this.attrs(p.anchor ? this.seq + 1 : 0, wrap, 0).replace("PICTURE", "TABLE")} pageBreak="NONE" repeatHeader="0" rowCnt="1" colCnt="1" cellSpacing="0" borderFillIDRef="${fill}" noShading="0">${place}<hp:inMargin left="0" right="0" top="0" bottom="0"/>`
      + `<hp:tr><hp:tc name="" header="0" hasMargin="1" protect="0" editable="1" dirty="0" borderFillIDRef="${fill}">${subList(writeBlocks(p.blocks, head, Math.max(w - il - ir, 1000)), `vertAlign="${p.vAlign}" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0"`)}`
      + `<hp:cellAddr colAddr="0" rowAddr="0"/><hp:cellSpan colSpan="1" rowSpan="1"/><hp:cellSz width="${w}" height="${h}"/><hp:cellMargin left="${il}" right="${ir}" top="${it}" bottom="${ib}"/></hp:tc></hp:tr></hp:tbl>`;
  }
  attrs(z, wrap, level) {
    const n = 2000000 + ++this.seq;
    return `id="${level ? 0 : n}" zOrder="${z}" numberingType="PICTURE" textWrap="${wrap}" textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" href="" groupLevel="${level}" instid="${n}" xmlns:hc="http://www.hancom.co.kr/hwpml/2011/core"`;
  }
  // One shape or picture; place is empty inside a group
  part(p, attrs, place, head) {
    const [w, h] = (p.box || [p.w, p.h]).map(Math.round), box = frame(p);
    const arrow = (on) => (on ? "ARROW" : "NORMAL");
    const line = `<hp:lineShape color="${p.line || "#000000"}" width="${p.line ? Math.round(p.lineW) : 0}" style="${p.line ? p.dash : "NONE"}" endCap="FLAT" headStyle="${arrow(p.head)}" tailStyle="${arrow(p.tail)}" headfill="1" tailfill="1" headSz="SMALL_SMALL" tailSz="SMALL_SMALL" outlineStyle="NORMAL" alpha="0"/>`;
    if (!p.file) {
      const shadow = '<hp:shadow type="NONE" color="#000000" offsetX="0" offsetY="0" alpha="0"/>';
      const pt = (name, [x, y]) => `<hc:${name} x="${Math.round(x)}" y="${Math.round(y)}"/>`;
      if (p.pts?.length === 2) return `<hp:line ${attrs} isReverseHV="0">${box}${line}${shadow}${pt("startPt", p.pts[0])}${pt("endPt", p.pts[1])}${place}</hp:line>`;
      let text = "";
      if (p.blocks) {
        const [il, ir, it, ib] = p.inset.map(Math.round), top = p.blocks[0];
        const lead = top?.kind === "p" && p.vAlign === "TOP" ? halfLead(top.pp, lineShape(top)) : 0;
        text = `<hp:drawText lastWidth="${w}" name="" editable="0">${subList(writeBlocks(p.blocks, head, Math.max(w - il - ir, 1000)), `vertAlign="${p.vAlign}" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0"`)}<hp:textMargin left="${il}" right="${ir}" top="${it + lead}" bottom="${ib}"/></hp:drawText>`;
      }
      const body = box + line + (p.fill && p.grad?.colors.length > 1 ? `<hc:fillBrush><hc:gradation type="LINEAR" angle="${Math.round(p.grad.angle)}" centerX="0" centerY="0" step="255" colorNum="${p.grad.colors.length}" stepCenter="50" alpha="${p.clear}">${p.grad.colors.map((c) => `<hc:color value="${c}"/>`).join("")}</hc:gradation></hc:fillBrush>`
        : p.fill ? `<hc:fillBrush><hc:winBrush faceColor="${p.fill}" hatchColor="#000000" alpha="${p.clear || 0}"/></hc:fillBrush>` : "") + shadow + text;
      if (p.pts) return `<hp:polygon ${attrs}>${body}${p.pts.map((q) => pt("pt", q)).join("")}${place}</hp:polygon>`;
      if (p.ellipse) return `<hp:ellipse ${attrs} intervalDirty="0" hasArcPr="0" arcType="NORMAL">${body}${pt("center", [w / 2, h / 2])}${pt("ax1", [w, h / 2])}${pt("ax2", [w / 2, 0])}${["start1", "end1", "start2", "end2"].map((k) => pt(k, [0, 0])).join("")}${place}</hp:ellipse>`;
      return `<hp:rect ${attrs} ratio="${p.round ? 20 : 0}">${body}${[[0, 0], [w, 0], [w, h], [0, h]].map((q, i) => pt("pt" + i, q)).join("")}${place}</hp:rect>`;
    }
    if (!this.items.has(p.file)) this.items.set(p.file, { id: `image${this.items.size + 1}`, ext: p.file.split(".").pop().toLowerCase(), px: pixels(this.read(p.file) || []) });
    const { id, px } = this.items.get(p.file), [l, t, r, b] = p.crop || [0, 0, 0, 0];
    // The clip counts in the picture's own size, 75 to a pixel: HWPX files get away with other units, HWP files do not
    const [fw, fh] = px?.[0] && px[1] ? px.map((v) => v * 75) : [Math.round(w / (1 - l - r)), Math.round(h / (1 - t - b))];
    return `<hp:pic ${attrs} reverse="0">${box}${p.line ? line : ""}`
      + `<hp:imgRect><hc:pt0 x="0" y="0"/><hc:pt1 x="${w}" y="0"/><hc:pt2 x="${w}" y="${h}"/><hc:pt3 x="0" y="${h}"/></hp:imgRect>`
      + `<hp:imgClip left="${Math.round(fw * l)}" right="${Math.round(fw * (1 - r))}" top="${Math.round(fh * t)}" bottom="${Math.round(fh * (1 - b))}"/>`
      + `<hp:inMargin left="0" right="0" top="0" bottom="0"/><hp:imgDim dimwidth="${fw}" dimheight="${fh}"/>`
      + `<hc:img binaryItemIDRef="${id}" bright="0" contrast="0" effect="REAL_PIC" alpha="0"/><hp:effects/>`
      + `${place}</hp:pic>`;
  }
}

// Size and position of an object, within its group if it is in one
function frame({ x, y, w: tw, h: th, box = [tw, th], rot = 0 }) {
  const [w, h] = box.map(Math.round), t = (rot * Math.PI) / 180, [c, s] = [Math.cos(t), Math.sin(t)];
  const m = (e3 = 0, e6 = 0) => `e1="1" e2="0" e3="${e3}" e4="0" e5="1" e6="${e6}"`;
  [x, y] = [x + (tw - w) / 2, y + (th - h) / 2].map(Math.round); // turned around its middle
  const turn = rot ? `e1="${c}" e2="${-s}" e3="${w / 2 - (c * w) / 2 + (s * h) / 2}" e4="${s}" e5="${c}" e6="${h / 2 - (s * w) / 2 - (c * h) / 2}"` : m();
  return `<hp:offset x="${x}" y="${y}"/><hp:orgSz width="${w}" height="${h}"/><hp:curSz width="${w}" height="${h}"/><hp:flip horizontal="0" vertical="0"/>`
    + `<hp:rotationInfo angle="${rot}" centerX="${w >> 1}" centerY="${h >> 1}" rotateimage="1"/><hp:renderingInfo><hc:transMatrix ${m(x, y)}/><hc:scaMatrix ${m()}/><hc:rotMatrix ${turn}/></hp:renderingInfo>`;
}

const autoNum = (num, type, suffix = "", format = "DIGIT") => `<hp:autoNum num="${num}" numType="${type}"><hp:autoNumFormat type="${format}" userChar="" prefixChar="" suffixChar="${suffix}" supscript="0"/></hp:autoNum>`;
const subList = (body, more = 'vertAlign="TOP" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0"') =>
  `<hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" ${more} hasTextRef="0" hasNumRef="0">${body}</hp:subList>`;

function writeCtrl(r, head, w) {
  if (r.field) return autoNum(1, r.field, "", r.field === "PAGE" ? head.pageFmt : "DIGIT");
  if (r.noteMark) return autoNum(r.noteMark.number, r.noteMark.end ? "ENDNOTE" : "FOOTNOTE", ")");
  const { end, number, blocks } = r.note, tag = end ? "hp:endNote" : "hp:footNote";
  return `<${tag} number="${number}" suffixChar="41" instId="${3000000 + number * 2 + (end ? 1 : 0)}">${subList(writeBlocks(blocks, head, w))}</${tag}>`;
}

// Hangul draws the invisible parts of an emoji (variation selector, joiner, skin colour) as boxes over the next letter
export const plainEmoji = (s) => s.replace(/[\ufe0e\ufe0f\u{1f3fb}-\u{1f3ff}]|\u200d(?=\p{Extended_Pictographic})/gu, "");

// Keycaps such as 6️⃣ are a digit and a frame. Hangul joins them only within one run and in this font.
function joinKeycaps(runs) {
  const out = [];
  for (const r of runs) {
    let text = plainEmoji(r.text || "");
    const last = out.at(-1);
    if (text[0] === "\u20e3" && /[0-9#*]$/.test(last?.text || "")) {
      text = last.text.slice(-1) + text;
      last.text = last.text.slice(0, -1);
    }
    if (!text.includes("\u20e3")) out.push({ ...r, text });
    else for (const t of text.split(/([0-9#*]\u20e3)/)) if (t) out.push({ ...r, text: t, props: t[1] === "\u20e3" ? { ...r.props, fontH: "Segoe UI Emoji", fontL: "Segoe UI Emoji" } : r.props });
  }
  return out;
}

// Spaces hwpxToDocx widened to Hangul's half em become such spaces again, in one run with the words around them.
// Letter spacing would not do: Hangul counts it by the width of the letter, and a space is narrow
function joinSpaces(runs) {
  const words = (r) => r?.text?.trim(), out = [];
  runs.forEach((r, i) => {
    const rest = r.text && !/[^ ]/.test(r.text) ? halfSpaceRest(r.props) * 20 : 0; // twips, like the spacing
    const around = rest && [words(runs[i - 1]) && runs[i - 1], words(runs[i + 1]) && runs[i + 1], { props: {} }].find((x) => x && Math.abs((r.props.spacing || 0) - (x.props.spacing || 0) - rest) <= 1);
    if (around) r = { ...r, props: { ...r.props, spacing: around.props.spacing, halfSpace: true } };
    const last = out.at(-1), half = (x) => x.props.halfSpace || !x.text.includes(" ");
    if (last?.text && r.text && (last.props.halfSpace || r.props.halfSpace) && half(last) && half(r) && same(last.props, r.props)) {
      out[out.length - 1] = { ...last, text: last.text + r.text, props: { ...last.props, halfSpace: true } };
    } else out.push(r);
  });
  return out;
}

function writeRuns(para, head, w) {
  const runs = para.runs.length ? joinSpaces(joinKeycaps(para.runs)) : [{ props: para.empty.props, text: "" }];
  return runs.map((r) => {
    if (r.img) return `<hp:run charPrIDRef="${head.char(r.props)}">${head.pics.write(r.img, w, head)}<hp:t></hp:t></hp:run>`;
    if (r.field || r.noteMark || r.note) return `<hp:run charPrIDRef="${head.char(r.props)}"><hp:ctrl>${writeCtrl(r, head, w)}</hp:ctrl><hp:t></hp:t></hp:run>`;
    const t = esc(r.text).replace(/\t/g, "<hp:tab/>").replace(/\n/g, "<hp:lineBreak/>");
    return `<hp:run charPrIDRef="${head.char(r.props)}"><hp:t>${t}</hp:t></hp:run>`;
  }).join("");
}

function writeBlocks(blocks, head, w, first = "") {
  let out = "";
  for (const b of blocks) {
    if (b.kind === "p") {
      const inner = w - (Math.max(b.pp.left || 0, 0) + Math.max(b.pp.right || 0, 0)) * HU;
      const runs = writeRuns(b, head, Math.max(inner, 1000));
      out += `<hp:p paraPrIDRef="${head.para(b.pp, b.heading, lineShape(b))}" styleIDRef="0"${b.pageBreak ? ' pageBreak="1"' : ""}>`
        + (first ? runs.replace(/^<hp:run charPrIDRef="\d+">/, (m) => m + first) : runs) + "</hp:p>";
    } else {
      out += `<hp:p paraPrIDRef="${isFigure(b) ? head.para({ align: b.align }, 0, { size: 10, factor: 1 }) : head.para({}, 0)}" styleIDRef="0"${b.pageBreak ? ' pageBreak="1"' : ""}><hp:run charPrIDRef="${head.char({})}">${first}${writeTable(b, head, w)}</hp:run></hp:p>`;
    }
    first = "";
  }
  return out;
}

// A one-row table around a picture cannot break. As a floating table that no longer fits the page,
// Hangul moves it to the next one and lets the text after it run ahead; in the line, the text waits.
const isFigure = (t) => t.rows.length === 1 && (keepsRows(t) || t.rows[0].cells.some((c) => c.blocks.some((b) => b.kind === "p" && b.runs.some((r) => r.img && !r.img.anchor))));

// Lines of text in the fullest cell of a row
const rowLines = (t, row) => Math.max(0, ...row.cells.map((c) => c.blocks.reduce((n, b) => n + (b.kind === "p" ? linesIn(b, cellWidth(t, c)) : 99), 0)));
// Rows that must not break (w:cantSplit). Hangul has this for a whole table only, and clips a row taller than the page.
// When the first row does not fit, it lets the text after the table run ahead, so that row may have one line at most
const keepsRows = (t) => t.rows.every((r) => r.whole && rowLines(t, r) <= 20) && (t.rows.length === 1 || rowLines(t, t.rows[0]) <= 1);

let tableId = 1000;
function writeTable(t, head, maxW) {
  // Column widths in HWPUNIT, scaled down if wider than the space they sit in
  let cols = Array.from({ length: t.cols }, (_, i) => (t.grid[i] || 0) * HU);
  if (cols.some((c) => !c)) cols = cols.map(() => maxW / t.cols);
  const total = cols.reduce((a, b) => a + b, 0);
  if (total > maxW) cols = cols.map((c) => (c * maxW) / total);
  cols = cols.map(Math.round);
  const width = cols.reduce((a, b) => a + b, 0);
  const span = (c) => cols.slice(c.col, c.col + c.colSpan).reduce((a, b) => a + b, 0);
  // Hangul leaves out what follows the text of a cell's last line (the rest of the line height and the
  // space after the paragraph); Word keeps it, with the text in the middle of its line. Put it in the padding.
  for (const row of t.rows) for (const c of row.cells) {
    const m = Object.fromEntries(Object.entries(c.margins).map(([k, v]) => [k, v * HU]));
    const last = c.blocks.at(-1);
    if (last?.kind === "p" && !row.exact) {
      const rest = last.runs.some((r) => r.img && !r.img.anchor) ? 0 : Math.max(0, lineHeight(last) - lineShape(last).size * 100);
      m.top += rest / 2; m.bottom += rest / 2 + (last.pp.after || 0) * HU;
    }
    c.pad = Object.fromEntries(Object.entries(m).map(([k, v]) => [k, Math.round(v)]));
  }
  const inner = (c) => Math.max(span(c) - c.pad.left - c.pad.right, 1000);
  // Hangul lays the table out from the stored heights, so a row must already have room for its text and pictures
  const need = (c) => (c.rowSpan > 1 ? 0 : c.pad.top + c.pad.bottom + c.blocks.reduce((sum, b) => sum + (b.kind !== "p" ? 0
    : Math.max(lineShape(b).size * 100, ...b.runs.map((r) => (r.img && !r.img.anchor ? r.img.h * Math.min(1, inner(c) / r.img.w) : 0)))), 0));
  const rowH = t.rows.map((r) => {
    const given = givenHeight(r) * HU;
    return Math.round(r.exact && given ? given : Math.max(given, 1000, ...r.cells.map(need)));
  });
  const height = rowH.reduce((a, b) => a + b, 0);
  const rows = t.rows.map((row, r) => "<hp:tr>" + row.cells.map((c) => {
    const cw = span(c);
    const body = writeBlocks(c.blocks.length ? c.blocks : [{ kind: "p", pp: {}, runs: [], empty: { props: {} } }], head, inner(c));
    return `<hp:tc name="" header="${row.header ? 1 : 0}" hasMargin="1" protect="0" editable="1" dirty="0" borderFillIDRef="${head.fill(c.edges, c.fill)}">`
      + `<hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="${c.vAlign}" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">${body}</hp:subList>`
      + `<hp:cellAddr colAddr="${c.col}" rowAddr="${r}"/><hp:cellSpan colSpan="${c.colSpan}" rowSpan="${c.rowSpan}"/>`
      + `<hp:cellSz width="${cw}" height="${rowH.slice(r, r + c.rowSpan).reduce((a, b) => a + b, 0)}"/>`
      + `<hp:cellMargin left="${c.pad.left}" right="${c.pad.right}" top="${c.pad.top}" bottom="${c.pad.bottom}"/></hp:tc>`;
  }).join("") + "</hp:tr>").join("");
  return `<hp:tbl id="${++tableId}" zOrder="0" numberingType="TABLE" textWrap="TOP_AND_BOTTOM" textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" pageBreak="${keepsRows(t) ? "TABLE" : "CELL"}" repeatHeader="${t.rows[0]?.header ? 1 : 0}" rowCnt="${t.rows.length}" colCnt="${t.cols}" cellSpacing="0" borderFillIDRef="2" noShading="0">`
    + `<hp:sz width="${width}" widthRelTo="ABSOLUTE" height="${height}" heightRelTo="ABSOLUTE" protect="0"/>`
    + `<hp:pos treatAsChar="${isFigure(t) ? 1 : 0}"` + ' affectLSpacing="0" flowWithText="1" allowOverlap="0" holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="COLUMN" vertAlign="TOP" horzAlign="' + t.align + '" vertOffset="0" horzOffset="0"/>'
    + '<hp:outMargin left="0" right="0" top="0" bottom="' + (t.gap || 0) * HU + '"/><hp:inMargin left="510" right="510" top="141" bottom="141"/>'
    + rows + "</hp:tbl>";
}

function plainText(blocks) {
  return blocks.map((b) => (b.kind === "p" ? b.runs.map((r) => r.text).join("")
    : b.rows.map((r) => r.cells.map((c) => plainText(c.blocks)).join("\t")).join("\n"))).join("\n");
}

const emptyPara = () => ({ kind: "p", pp: {}, runs: [], heading: 0, empty: { props: {} } });
const PAGE_FMT = { decimalEnclosedCircle: "CIRCLED_DIGIT", ganada: "HANGUL_SYLLABLE", chosung: "HANGUL_JAMO", upperLetter: "LATIN_CAPITAL", lowerLetter: "LATIN_SMALL", upperRoman: "ROMAN_CAPITAL", lowerRoman: "ROMAN_SMALL" };

// What Word needs at the foot of a page for a line beyond its text, in twips. Spacing above single may hang over
const pageRest = (b) => {
  const { size, factor } = lineShape(b);
  return Math.max(0, Math.min(lineHeight(b), /exact|atLeast/.test(b.pp.lineRule) ? Infinity : size * factor * 100) - size * 100) / HU;
};

function writeSection(s, skeleton, head, carried, bare) {
  const p = { ...s.page };
  // A header or footer taller than its margin pushes the body away in Word and runs into it in Hangul.
  // A negative margin in Word means: do not push
  for (const [side, kind] of [["top", "header"], ["bottom", "footer"]]) {
    const stories = s.hf.filter((h) => h.kind === kind).map((h) => h.blocks);
    const tall = Math.max(0, ...(stories.length || !bare ? stories : [[bare]]).map((b) => p[kind] + storyHeight(b)));
    p[side] = p[side] < 0 ? -p[side] : Math.round(Math.max(p[side], tall));
  }
  followPages(s.blocks, p.w - p.left - p.right, p.h - p.top - p.bottom);
  // Word fits a line on the page if its whole height fits, Hangul if its text does: take the difference off the body.
  // ponytail: the middle value of the section's paragraphs and table rows (whole in both), exact only where all lines are alike
  const rests = s.blocks.flatMap((b) => (b.kind === "p" ? pageRest(b) : b.rows.map(() => 0))).sort((a, b) => a - b);
  p.bottom += Math.round(rests[rests.length >> 1] || 0);
  const [pw, ph] = p.landscape ? [Math.min(p.w, p.h), Math.max(p.w, p.h)] : [p.w, p.h];
  // Hangul's body starts at top + header: "top" is paper to header, "header" is header to body
  const top = Math.min(p.header, p.top), bottom = Math.min(p.footer, p.bottom);
  let secPr = skeleton
    .replace(/<hp:pagePr [^>]*>/, `<hp:pagePr landscape="${p.landscape ? "NARROWLY" : "WIDELY"}" width="${pw * HU}" height="${ph * HU}" gutterType="LEFT_ONLY">`)
    .replace(/<hp:margin [^>]*\/>/, `<hp:margin header="${(p.top - top) * HU}" footer="${(p.bottom - bottom) * HU}" gutter="${p.gutter * HU}" left="${p.left * HU}" right="${p.right * HU}" top="${top * HU}" bottom="${bottom * HU}"/>`);
  const bodyW = (p.w - p.left - p.right) * HU;
  head.pics.maxH = (p.h - p.top - p.bottom) * HU;
  head.pageFmt = PAGE_FMT[s.format] || "DIGIT";
  const flag = (x, name) => x.replace(new RegExp(`${name}="0"`), `${name}="1"`);
  if (s.hide.header) secPr = flag(secPr, "hideFirstHeader");
  if (s.hide.footer) secPr = flag(secPr, "hideFirstFooter");
  if (s.start) secPr = secPr.replace(/(<hp:startNum [^>]*?page=")\d+/, (_, a) => a + s.start);
  // Hangul carries the previous section's headers on, an empty one stops that
  const id = (h) => `${h.kind} ${h.page}`, own = new Set(s.hf.map(id));
  const blank = [...carried].filter((k) => !own.has(k)).map((k) => ({ kind: k.split(" ")[0], page: k.split(" ")[1], blocks: [emptyPara()] }));
  own.forEach((k) => carried.add(k)); blank.forEach((h) => carried.delete(id(h)));
  [...s.hf, ...blank].forEach(({ kind, page, blocks: story }, i) => {
    const area = (kind === "header" ? p.top - top : p.bottom - bottom) * HU;
    const box = `vertAlign="${kind === "header" ? "TOP" : "BOTTOM"}" linkListIDRef="0" linkListNextIDRef="0" textWidth="${bodyW}" textHeight="${area}"`;
    secPr += `<hp:ctrl><hp:${kind} id="${i + 1}" applyPageType="${page}">${subList(writeBlocks(story, head, bodyW), box)}</hp:${kind}></hp:ctrl>`;
  });
  return writeBlocks(s.blocks.length ? s.blocks : [emptyPara()], head, bodyW, secPr);
}

export async function docxToHwpx(bytes, { preview } = {}) { // preview: only to be drawn by rhwp
  const doc = readDocx(bytes);
  const z = unzipSync(new Uint8Array(await markdownToHwpx("x")));
  const head = new Header(strFromU8(z["Contents/header.xml"]));
  const sec = strFromU8(z["Contents/section0.xml"]);

  head.pics = new Pictures(doc.file);
  head.pics.preview = preview;
  const skeleton = /<hp:secPr[\s\S]*?<\/hp:secPr>(?:<hp:ctrl>[\s\S]*?<\/hp:ctrl>)?/.exec(sec)[0]
    .replace(/ tabStop="\d+"/, ` tabStop="${doc.tabStep * HU * 2}" tabStopVal="${doc.tabStep * HU}" tabStopUnit="HWPUNIT"`);
  const carried = new Set(); // headers and footers Hangul would go on using
  const files = doc.sections.map((s) => {
    const body = writeSection(s, skeleton, head, carried, doc.bare);
    return sec.replace(/(<hs:sec[^>]*>)[\s\S]*(<\/hs:sec>)/, (_, a, b) => `${a}${body}${b}`);
  });

  let items = "";
  for (const [file, { id, ext }] of head.pics.items) {
    z[`BinData/${id}.${ext}`] = doc.file(file);
    items += `<opf:item id="${id}" href="BinData/${id}.${ext}" media-type="${PIC_MIME[ext]}" isEmbeded="1"/>`;
  }
  let spine = "";
  files.forEach((xml, i) => {
    z[`Contents/section${i}.xml`] = strToU8(xml);
    if (!i) return; // the skeleton has the first
    items += `<opf:item id="section${i}" href="Contents/section${i}.xml" media-type="application/xml"/>`;
    spine += `<opf:itemref idref="section${i}" linear="yes"/>`;
  });
  z["Contents/content.hpf"] = strToU8(strFromU8(z["Contents/content.hpf"]).replace("</opf:manifest>", items + "</opf:manifest>").replace("</opf:spine>", spine + "</opf:spine>"));
  // Heading numbers are plain text here; Hangul would still leave the gap after its own (empty) number
  z["Contents/header.xml"] = strToU8(head.toString().replace(/secCnt="\d+"/, `secCnt="${files.length}"`).replace(/ textOffset="\d+"/g, ' textOffset="0"'));
  if (z["Preview/PrvText.txt"]) z["Preview/PrvText.txt"] = strToU8(plainText(doc.blocks).slice(0, 1024));
  const parts = {};
  for (const [name, data] of Object.entries(z)) if (!name.endsWith("/")) parts[name] = name === "mimetype" ? [data, { level: 0 }] : data;
  const warnings = [...doc.warnings];
  if (doc.equations) warnings.unshift(`수식 ${doc.equations}개는 아직 옮기지 못해 빠졌습니다. 받은 파일에 직접 넣어야 합니다.`);
  if (doc.columns > 1) warnings.push(`${doc.columns}단 배치는 아직 옮기지 못해 1단으로 바뀝니다. 글은 모두 남지만 쪽 나눔이 달라질 수 있습니다.`);
  if (doc.skipped) warnings.push(`차트·도형 등 ${doc.skipped}개는 아직 HWPX로 옮기지 않습니다.`);
  if (doc.rotated) warnings.push(`돌린 글상자 ${doc.rotated}개는 한글에서 안의 글이 똑바로 서서 보입니다.`);
  // pictures: file in the DOCX -> N of its "imageN" in the HWPX
  return { data: zipSync(parts), warnings, columns: doc.columns, equations: doc.equations, pictures: new Map([...head.pics.items.keys()].map((file, k) => [file, k + 1])) };
}

// ---------- run-level formatting for kordoc's DOCX blocks ----------
// kordoc's DOCX reader marks a whole paragraph bold if any run is bold. Re-read
// the runs here and fix the blocks in place: uniform formatting goes to
// block.style, mixed formatting to block.spans (as kordoc's HWPX reader does,
// so the compare view lines the two up). Blocks are matched by text, in order.
const FLAGS = ["bold", "italic", "underline", "strike"];
const squash = (s) => (s || "").replace(/\\\$/g, "$").replace(/\s+/g, "");

export function applyDocxRuns(bytes, blocks, images = []) {
  // DOCX image blocks only name their file; the preview and the comparison need the data on the block, as in HWPX
  const files = new Map(images.map((i) => [i.filename, i]));
  for (const b of blocks) if (b.type === "image") b.imageData ??= files.get(b.text);
  const doc = readDocx(bytes);
  fillCells(doc, blocks, images);
  const paras = doc.blocks.filter((b) => b.kind === "p");
  let at = 0;
  const visit = (b) => {
    if (b.type === "paragraph" || b.type === "heading" || b.type === "list") fix(b);
    b.children?.forEach(visit);
  };
  const fix = (b) => {
    const want = squash(b.text);
    if (!want) return;
    for (let i = at; i < Math.min(paras.length, at + 30); i++) {
      const runs = paras[i].runs.filter((r) => !r.marker && r.text);
      const body = runs.map((r) => r.text).join("");
      if (!squash(body) || !want.endsWith(squash(body))) continue;
      at = i + 1;
      // kordoc keeps the text as is; only use the runs when they spell it exactly
      if (!b.text.endsWith(body)) return;
      const spans = [];
      const prefix = b.text.slice(0, b.text.length - body.length); // list number kordoc put in the text
      if (prefix) spans.push({ text: prefix });
      for (const r of runs) {
        const sp = { text: r.text };
        for (const f of FLAGS) if (r.props[f]) sp[f] = true;
        const last = spans[spans.length - 1];
        if (last && FLAGS.every((f) => !!last[f] === !!sp[f])) last.text += sp.text;
        else spans.push(sp);
      }
      const style = { ...(b.style || {}) };
      for (const f of FLAGS) delete style[f];
      const uniform = spans.length === 1 || spans.every((s) => FLAGS.every((f) => !!s[f] === !!spans[spans.length - 1][f]));
      if (uniform) {
        for (const f of FLAGS) if (spans[spans.length - 1][f]) style[f] = true;
        delete b.spans;
      } else b.spans = spans;
      if (Object.keys(style).length) b.style = style; else delete b.style;
      return;
    }
  };
  blocks.forEach(visit);
  return blocks;
}

// kordoc reads a DOCX cell as plain text: a table in it becomes lines, and its pictures go to the end of the
// document, each file once. Put both back where they are, keeping kordoc's text to the letter.
const linkText = (s) => (s || "").replace(/<\/?su[bp]>/g, "").replace(/\[((?:[^[\]]|\[[^[\]]*\])*)\]\(\S*?\)/g, "$1");
const ownText = (p) => squash(p.runs.filter((r) => !r.marker).map((r) => r.text || "").join(""));
const partsOf = (p) => p.runs.flatMap((r) => (r.img ? r.img.parts || [r.img] : []));
const boxed = (p) => partsOf(p).flatMap((x) => x.blocks || []);
const files = (p) => partsOf(p).flatMap((x) => (x.file ? [x.file] : []));
const parasIn = (bs) => bs.flatMap((b) => (b.kind === "p" ? [b, ...parasIn(boxed(b))] : b.rows.flatMap((r) => r.cells.flatMap((c) => parasIn(c.blocks)))));
const filesIn = (bs, tables) => bs.flatMap((b) => (b.kind === "p" ? [...files(b), ...filesIn(boxed(b), tables)]
  : tables ? b.rows.flatMap((r) => r.cells.flatMap((c) => filesIn(c.blocks, tables))) : []));

function fillCells(doc, blocks, images) {
  const names = new Map(images.map((i) => [i.source, i.filename]));
  const picture = (file) => ({ type: "image", text: names.get(file) || file, imageData: { data: doc.file(file), mimeType: PIC_MIME[file.split(".").pop().toLowerCase()], filename: file } });
  // Blocks of a cell, taking the text line by line from what kordoc read; null when the two do not match
  const build = (own, lines) => {
    const out = [];
    for (const b of own) {
      if (b.kind === "tbl") {
        const cols = Math.max(1, ...b.rows.flatMap((r) => r.cells.map((c) => c.col + c.colSpan)));
        const cells = b.rows.map(() => Array.from({ length: cols }, () => ({ text: "", colSpan: 1, rowSpan: 1 })));
        for (const [r, row] of b.rows.entries()) for (const c of row.cells) {
          const inner = build(c.blocks, lines);
          if (!inner) return null;
          cells[r][c.col] = { text: inner.map((x) => x.text || "").filter(Boolean).join("\n"), colSpan: c.colSpan, rowSpan: c.rowSpan, blocks: inner };
        }
        out.push({ type: "table", table: { rows: b.rows.length, cols, cells } });
        continue;
      }
      const want = ownText(b);
      if (want) {
        let text = lines.shift();
        while (text !== undefined && !squash(linkText(text)).replace(/\(주:.*\)$/, "").endsWith(want)) text = lines.length ? text + "\n" + lines.shift() : undefined;
        if (text === undefined) return null;
        out.push({ type: "paragraph", text });
      }
      out.push(...files(b).map(picture));
      const box = build(boxed(b), lines);
      if (!box) return null;
      out.push(...box);
    }
    return out;
  };
  const cellAt = (t, r, c) => t.cells[r]?.[c.col];
  const fits = (t, own) => own.rows.every((row, r) => row.cells.every((c) => {
    const text = squash(linkText(cellAt(t, r, c)?.text));
    return parasIn(c.blocks).every((p) => text.includes(ownText(p)));
  }));
  const tables = blocks.filter((b) => b.table), placed = new Set();
  let at = 0;
  for (const own of doc.blocks.filter((b) => b.kind === "tbl")) {
    const k = tables.findIndex((b, i) => i >= at && fits(b.table, own));
    if (k < 0) continue;
    at = k + 1;
    for (const [r, row] of own.rows.entries()) for (const c of row.cells) {
      const cell = cellAt(tables[k].table, r, c), files = filesIn(c.blocks, true);
      if (!cell || !(files.length || c.blocks.some((b) => b.kind === "tbl"))) continue;
      const lines = cell.text ? cell.text.split("\n") : [], built = build(c.blocks, lines);
      cell.blocks = built && !lines.length ? built : [...(cell.text ? [{ type: "paragraph", text: cell.text }] : []), ...files.map(picture)];
      for (const f of files) placed.add(names.get(f));
    }
  }
  // what kordoc put at the end for the pictures now in their cells
  const count = (xs) => xs.reduce((m, x) => m.set(x, (m.get(x) || 0) + 1), new Map());
  const keep = count(filesIn(doc.blocks).map((f) => names.get(f))), have = count(blocks.filter((b) => b.type === "image").map((b) => b.text));
  for (let i = blocks.length - 1; i >= 0; i--) {
    const b = blocks[i];
    if (b.type !== "image" || !placed.has(b.text) || have.get(b.text) <= (keep.get(b.text) || 0)) continue;
    have.set(b.text, have.get(b.text) - 1);
    blocks.splice(i, 1);
  }
  fillStories(doc, blocks, picture);
}

// Headers and footers. From HWP and HWPX kordoc reads their tables as lines of text and puts their pictures at the
// end of the document, each file once; from DOCX it keeps the tables and leaves the pictures out. Mark such tables
// for the comparison (story) and add the pictures in the same place
function fillStories(doc, blocks, picture) {
  const stories = doc.sections.flatMap((s) => s.hf);
  const say = (t) => squash(linkText(t)), all = (own) => parasIn([own]).map(ownText).join("");
  for (const { kind, blocks: own } of stories) for (const t of own.filter((b) => b.kind === "tbl")) {
    const same = (b) => b.table && !b.story && b.table.rows === t.rows.length && b.table.cells.flat().map((c) => say(c.text)).join("") === all(t);
    const b = kind === "header" ? blocks.find(same) : blocks.findLast(same); // headers come first, footers last
    if (b) b.story = true;
  }
  const shown = new Set();
  (function see(bs) { for (const b of bs) { if (b.type === "image") shown.add(b.text); b.table?.cells.flat().forEach((c) => see(c.blocks || [])); see(b.children || []); } })(blocks);
  for (const f of stories.flatMap((s) => filesIn(s.blocks, true))) {
    const b = picture(f);
    if (b.imageData.data && !shown.has(b.text)) { shown.add(b.text); blocks.push(b); }
  }
}
