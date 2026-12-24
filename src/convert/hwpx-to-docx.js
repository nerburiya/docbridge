// HWPX -> DOCX that keeps formatting. HWP 5 goes through kordoc's convertToHwpx
// first (it keeps formatting), so this one reader serves both.
//
// Reads header.xml (fonts, charPr, paraPr, borderFill, styles) and section*.xml
// directly. Carried over: runs (bold, italic, underline, strike, size, fonts,
// colour), paragraph alignment, indents, spacing, line spacing, page breaks,
// tables (column widths, row heights, merges, vertical alignment, borders,
// shading, nested tables), text box contents (as body text, like kordoc does),
// images, headers/footers (both/odd/even pages, page numbers), footnotes and endnotes,
// page size/orientation/margins.
// Hangul automatic numbering, outline numbers and bullets become plain text in front of the
// paragraph, the way kordoc reads them. Not yet: headers that change mid-document,
// equations, multi-column layout.

import {
  Document, Packer, Paragraph, TextRun, Tab, Table, TableRow, TableCell, ImageRun, HeadingLevel,
  WidthType, AlignmentType, BorderStyle, LineRuleType, VerticalAlign, ShadingType, PageOrientation,
  HeightRule, TableLayoutType, TableBorders, Header, Footer, PageNumber, FootnoteReferenceRun, EndnoteReferenceRun,
} from "docx";
import { unzipSync, strFromU8 } from "fflate";
import { parseXml, kids, kid, FMT } from "./docx-to-hwpx.js";

const TW = 1 / 5; // twips per HWPUNIT
const ALIGN = { LEFT: AlignmentType.LEFT, CENTER: AlignmentType.CENTER, RIGHT: AlignmentType.RIGHT, JUSTIFY: AlignmentType.JUSTIFIED, DISTRIBUTE: AlignmentType.DISTRIBUTE, DISTRIBUTE_SPACE: AlignmentType.DISTRIBUTE };
const HEADINGS = [null, HeadingLevel.HEADING_1, HeadingLevel.HEADING_2, HeadingLevel.HEADING_3, HeadingLevel.HEADING_4, HeadingLevel.HEADING_5, HeadingLevel.HEADING_6];
const BORDER = { NONE: BorderStyle.NONE, SOLID: BorderStyle.SINGLE, DASH: BorderStyle.DASHED, DOT: BorderStyle.DOTTED, DOUBLE_SLIM: BorderStyle.DOUBLE, SLIM_THICK: BorderStyle.DOUBLE, THICK_SLIM: BorderStyle.DOUBLE, SLIM_THICK_SLIM: BorderStyle.TRIPLE };
const MIME = { png: "png", jpg: "jpg", jpeg: "jpg", gif: "gif", bmp: "bmp" };

const at = (el, a) => el?.attrs[a];
const n = (el, a) => { const v = +at(el, a); return isFinite(v) ? v : 0; };
// Hangul writes paragraph margins and line spacing twice in <hp:switch>: <hp:case> (2016
// HwpUnitChar namespace, what current Hangul reads) in HWPUNIT, <hp:default> for old readers
// with the values doubled. Read the case.
function pick(el, name) {
  const sw = kid(el, "hp:switch");
  return kid(el, name) || kid(kid(sw, "hp:case"), name) || kid(kid(sw, "hp:default"), name);
}
// Fonts that come with Hangul only, and the look-alike that ships with Korean Office
const FONT_ALIAS = { "한양견고딕": "HY견고딕", "한양중고딕": "HY중고딕", "한양신명조": "HY신명조", "한양견명조": "HY견명조", "한양그래픽": "HY그래픽", "한양궁서": "HY궁서" };
const alias = (f) => FONT_ALIAS[f] || f;
const hex = (c) => (/^#[0-9a-f]{6}$/i.test(c || "") ? c.slice(1).toUpperCase() : undefined);

// ---------- header.xml ----------
function readHeader(xml) {
  const head = parseXml(xml);
  const ref = (function find(el) { return el.name === "hh:refList" ? el : kids(el).map(find).find(Boolean); })(head);
  const fonts = {};
  for (const ff of kids(kid(ref, "hh:fontfaces"), "hh:fontface")) fonts[at(ff, "lang")] = kids(ff, "hh:font").map((f) => alias(at(f, "face")));
  const chars = new Map();
  for (const c of kids(kid(ref, "hh:charProperties"), "hh:charPr")) {
    const fr = kid(c, "hh:fontRef"), u = kid(c, "hh:underline"), s = kid(c, "hh:strikeout");
    chars.set(at(c, "id"), {
      size: n(c, "height") / 100,
      color: hex(at(c, "textColor")),
      fontH: fonts.HANGUL?.[n(fr, "hangul")], fontL: fonts.LATIN?.[n(fr, "latin")],
      bold: !!kid(c, "hh:bold"), italic: !!kid(c, "hh:italic"),
      // 장평 (glyph width %) and 자간 (% of the font size); Hangul forms shrink these to fit lines
      ratio: n(kid(c, "hh:ratio"), "hangul") || 100, spacing: n(kid(c, "hh:spacing"), "hangul"),
      underline: !!u && at(u, "type") !== "NONE",
      strike: !!s && at(s, "shape") !== "NONE" && at(s, "shape") !== undefined,
    });
  }
  const paras = new Map();
  for (const p of kids(kid(ref, "hh:paraProperties"), "hh:paraPr")) {
    const m = pick(p, "hh:margin"), ls = pick(p, "hh:lineSpacing"), h = pick(p, "hh:heading");
    const mv = (t) => n(kid(m, "hc:" + t), "value");
    paras.set(at(p, "id"), {
      align: at(kid(p, "hh:align"), "horizontal"),
      intent: mv("intent"), left: mv("left"), right: mv("right"), prev: mv("prev"), next: mv("next"),
      lsType: at(ls, "type"), lsValue: n(ls, "value"),
      outline: at(h, "type") === "OUTLINE" ? n(h, "level") + 1 : 0,
      head: h && at(h, "type") !== "NONE" ? { type: at(h, "type"), id: at(h, "idRef"), level: n(h, "level") + 1 } : null,
    });
  }
  // automatic numbering: id -> level (1-based) -> { text: "^1.", fmt, start }
  const numberings = new Map();
  for (const nb of kids(kid(ref, "hh:numberings"), "hh:numbering")) {
    numberings.set(at(nb, "id"), new Map(kids(nb, "hh:paraHead").map((h) => [n(h, "level"), { text: textOf(h).trim(), fmt: at(h, "numFormat"), start: at(h, "start") == null ? 1 : n(h, "start") }])));
  }
  const bullets = new Map(kids(kid(ref, "hh:bullets"), "hh:bullet").map((b) => [at(b, "id"), at(b, "char")]));
  const fills = new Map();
  for (const b of kids(kid(ref, "hh:borderFills"), "hh:borderFill")) {
    const side = (s) => {
      const e = kid(b, `hh:${s}Border`);
      const type = at(e, "type") || "NONE";
      if (type === "NONE") return { style: BorderStyle.NIL };
      return { style: BORDER[type] || BorderStyle.SINGLE, size: Math.max(2, Math.round(parseFloat(at(e, "width")) * 2.835 * 8) || 4), color: hex(at(e, "color")) || "000000" };
    };
    const face = at(kid(kid(b, "hc:fillBrush"), "hc:winBrush"), "faceColor");
    fills.set(at(b, "id"), {
      borders: { top: side("top"), bottom: side("bottom"), left: side("left"), right: side("right") },
      fill: hex(face) && hex(face) !== "FFFFFF" ? hex(face) : undefined,
    });
  }
  return { chars, paras, fills, numberings, bullets };
}

// ---------- section*.xml -> model ----------
// model: { kind:"p", pp, runs:[{text, ...charPr}], pageBreak } | { kind:"tbl", ... } | { kind:"img", ... }
function textOf(t) {
  let s = "";
  for (const k of t.kids) {
    if (typeof k === "string") s += k;
    else if (k.name === "hp:lineBreak") s += "\n";
    else if (k.name === "hp:tab") s += "\t";
    else if (k.name === "hp:nbSpace" || k.name === "hp:fwSpace") s += " ";
    else if (k.name === "hp:hyphen") s += "-";
  }
  return s;
}

// Hangul number formats -> formatters (ponytail: 가나다 and Latin wrap differently from Hangul
// after 14/26 items; fine for real lists)
const NUM_FMT = { DIGIT: "decimal", CIRCLED_DIGIT: "decimalEnclosedCircle", HANGUL_SYLLABLE: "ganada", HANGUL_JAMO: "chosung", LATIN_CAPITAL: "upperLetter", LATIN_SMALL: "lowerLetter", ROMAN_CAPITAL: "upperRoman", ROMAN_SMALL: "lowerRoman" };

// Hangul bullets are often Wingdings glyphs in the private use area, which Word would show as boxes
const WINGDINGS = { "\uf06c": "●", "\uf06e": "■", "\uf0a7": "▪", "\uf0d8": "➢", "\uf0fc": "✓", "\uf075": "◆", "\uf077": "◆", "\uf09f": "•" };
const bulletChar = (c) => (!c ? "" : WINGDINGS[c] || (/[\ue000-\uf8ff]/.test(c) ? "•" : c));

// The marker Hangul draws in front of a numbered/bulleted/outline paragraph ("1.", "가)", "-").
// Counts every paragraph with the heading, empty or not, like Hangul and kordoc.
function paraMarker(head, ctx) {
  if (!head) return "";
  if (head.type === "BULLET") return bulletChar(ctx.head.bullets.get(head.id));
  const id = head.type === "OUTLINE" ? ctx.outlineId : head.id;
  const levels = ctx.head.numberings.get(id);
  if (!levels) return "";
  const lv = Math.min(head.level, 10);
  const c = (ctx.counts[id] ||= []);
  c[lv] = (c[lv] || 0) + 1;
  c.length = lv + 1; // a new item resets deeper levels
  const fmt = (levels.get(lv)?.text || `^${lv}.`).replace(/\^([nN])/g, (_, x) => Array.from({ length: lv }, (_, i) => `^${i + 1}`).join(".") + (x === "N" ? "." : ""));
  return fmt.replace(/\^(10|[1-9])/g, (_, d) => {
    const h = levels.get(+d);
    const num = (h?.start ?? 1) + Math.max((c[+d] || 0) - 1, 0);
    return (FMT[NUM_FMT[h?.fmt]] || String)(Math.max(num, 1));
  }).replace(/\^/g, "").trim();
}

const SHAPES = new Set(["hp:rect", "hp:ellipse", "hp:polygon", "hp:arc", "hp:curve", "hp:container"]);

const PAGE_FIELD = { PAGE: PageNumber.CURRENT, TOTAL_PAGE: PageNumber.TOTAL_PAGES };

// Headers, footers, notes and page numbers. Returns the runs that stay in the paragraph.
function readCtrl(ctrl, cp, ctx) {
  const out = [];
  for (const c of kids(ctrl)) {
    const sub = kid(c, "hp:subList");
    if (c.name === "hp:header" || c.name === "hp:footer") {
      ctx.hf.push({ kind: c.name.slice(3), page: at(c, "applyPageType") || "BOTH", vAlign: at(sub, "vertAlign"), blocks: readParas(sub, ctx) });
    } else if (c.name === "hp:footNote" || c.name === "hp:endNote") {
      out.push({ ...cp, text: "", note: { end: c.name === "hp:endNote", blocks: readParas(sub, ctx) } });
    } else if (c.name === "hp:autoNum" && PAGE_FIELD[at(c, "numType")]) { // a note's own number is drawn by Word
      ctx.pageFmt ||= at(kid(c, "hp:autoNumFormat"), "type");
      out.push({ ...cp, text: "", field: PAGE_FIELD[at(c, "numType")] });
    } else if (c.name === "hp:pageNum" && !ctx.pageNum && /^(OUTSIDE_|INSIDE_)?(TOP|BOTTOM)/.test(at(c, "pos") || "")) {
      ctx.pageNum = { pos: at(c, "pos"), side: at(c, "sideChar") || "" };
      ctx.pageFmt ||= at(c, "formatType");
    }
  }
  return out;
}

function readParas(list, ctx) {
  const out = [];
  for (const p of kids(list, "hp:p")) {
    const pp = ctx.head.paras.get(at(p, "paraPrIDRef")) || {};
    // the first run's character shape sizes empty lines (Hangul uses small blank lines as spacers)
    const mark = ctx.head.chars.get(at(kid(p, "hp:run"), "charPrIDRef")) || {};
    // Hangul's own layout of the paragraph: line height and the gap below each line
    const segs = kids(kid(p, "hp:linesegarray"), "hp:lineseg");
    const seg = segs[0] && {
      height: n(segs[0], "vertsize"), gap: n(segs[0], "spacing"), lines: segs.length,
      bottom: n(segs.at(-1), "vertpos") + n(segs.at(-1), "vertsize"), // from the top of the cell/text box
    };
    let cur = { kind: "p", pp, mark, seg, runs: [], pageBreak: at(p, "pageBreak") === "1" };
    const flush = (force) => {
      if (force || cur.runs.some((r) => r.text.trim() || r.note || r.field)) out.push(cur);
      cur = { kind: "p", pp, mark, seg, runs: [], pageBreak: false };
    };
    let objects = 0;
    let marker = paraMarker(pp.head, ctx);
    for (const run of kids(p, "hp:run")) {
      const cp = ctx.head.chars.get(at(run, "charPrIDRef")) || {};
      for (const k of kids(run)) {
        if (k.name === "hp:t") {
          const t = textOf(k);
          if (marker && t.trim()) { cur.runs.push({ ...cp, text: marker + " " }); marker = ""; }
          if (t) cur.runs.push({ ...cp, text: t });
        }
        else if (k.name === "hp:ctrl") cur.runs.push(...readCtrl(k, cp, ctx));
        else if (k.name === "hp:tbl") { flush(); out.push({ ...readTable(k, ctx), align: pp.align }); objects++; }
        else if (k.name === "hp:pic") { flush(); const img = readPic(k, ctx); if (img) out.push(img); objects++; }
        else if (SHAPES.has(k.name)) {
          const dt = kid(k, "hp:drawText");
          if (dt) { flush(); out.push(...readParas(kid(dt, "hp:subList"), ctx)); objects++; }
        }
      }
    }
    // keep empty paragraphs (they are spacing in Hangul documents), drop the shell around objects
    if (cur.runs.length || !objects) flush(true);
  }
  return out;
}

function readTable(tbl, ctx) {
  const cells = [];
  for (const [r, tr] of kids(tbl, "hp:tr").entries()) {
    for (const tc of kids(tr, "hp:tc")) {
      const own = at(tc, "hasMargin") === "1" ? kid(tc, "hp:cellMargin") : null;
      const addr = kid(tc, "hp:cellAddr"), span = kid(tc, "hp:cellSpan"), sz = kid(tc, "hp:cellSz"), sub = kid(tc, "hp:subList");
      cells.push({
        row: addr ? n(addr, "rowAddr") : r, col: n(addr, "colAddr"),
        colSpan: Math.max(1, n(span, "colSpan")), rowSpan: Math.max(1, n(span, "rowSpan")),
        width: n(sz, "width"), height: n(sz, "height"),
        margin: own && margins(own), vAlign: at(sub, "vertAlign"), fill: ctx.head.fills.get(at(tc, "borderFillIDRef")),
        blocks: readParas(sub, ctx),
      });
      const cell = cells[cells.length - 1];
      const last = cell.blocks.at(-1);
      if (last?.kind === "p") last.lastInCell = true;
      // Does Hangul's own layout (one line per paragraph) fit the stored cell height?
      const pad = own || kid(tbl, "hp:inMargin");
      const oneLine = cell.blocks.every((b) => b.kind === "p" && (!b.seg || b.seg.lines <= 1));
      const bottom = Math.max(0, ...cell.blocks.map((b) => b.seg?.bottom || 0));
      cell.fits = oneLine && bottom + n(pad, "top") + n(pad, "bottom") <= cell.height + 10;
    }
  }
  const rows = Math.max(n(tbl, "rowCnt"), ...cells.map((c) => c.row + c.rowSpan));
  const cols = Math.max(n(tbl, "colCnt"), ...cells.map((c) => c.col + c.colSpan));
  // Column widths: single-column cells first, then share what spanning cells leave over
  const w = new Array(cols).fill(0);
  for (const c of cells) if (c.colSpan === 1 && c.width && !w[c.col]) w[c.col] = c.width;
  for (let pass = 0; pass < 3; pass++) {
    for (const c of cells) {
      const idx = Array.from({ length: c.colSpan }, (_, i) => c.col + i).filter((i) => i < cols);
      const unknown = idx.filter((i) => !w[i]);
      if (!unknown.length || !c.width) continue;
      const rest = c.width - idx.reduce((s, i) => s + w[i], 0);
      if (rest > 0) for (const i of unknown) w[i] = rest / unknown.length;
    }
  }
  const avg = w.filter(Boolean).reduce((a, b) => a + b, 0) / (w.filter(Boolean).length || 1) || 5000;
  const rowH = new Array(rows).fill(0);
  for (const c of cells) if (c.rowSpan === 1) rowH[c.row] = Math.max(rowH[c.row], c.height);
  return { kind: "tbl", margin: margins(kid(tbl, "hp:inMargin")), rows, cols, widths: w.map((x) => x || avg), rowH, cells };
}

// cell padding in twips (Word's default 0.19 cm sides would wrap text earlier than Hangul)
function margins(m) {
  return m ? { top: Math.round(n(m, "top") * TW), bottom: Math.round(n(m, "bottom") * TW), left: Math.round(n(m, "left") * TW), right: Math.round(n(m, "right") * TW) } : undefined;
}

function readPic(pic, ctx) {
  const id = at(kid(pic, "hc:img"), "binaryItemIDRef");
  const file = ctx.bin(id);
  if (!file) return null;
  const sz = kid(pic, "hp:curSz") || kid(pic, "hp:sz");
  return { kind: "img", ...file, w: n(sz, "width"), h: n(sz, "height") };
}

export function readHwpx(bytes) {
  const z = unzipSync(bytes);
  const part = (name) => (z[name] ? strFromU8(z[name]) : null);
  const head = readHeader(part("Contents/header.xml"));
  // manifest: binary item id -> BinData file
  const items = new Map();
  const hpf = part("Contents/content.hpf");
  if (hpf) for (const m of hpf.matchAll(/<opf:item\b[^>]*>/g)) {
    const id = /\bid="([^"]*)"/.exec(m[0])?.[1], href = /\bhref="([^"]*)"/.exec(m[0])?.[1];
    if (id && href) items.set(id, href);
  }
  const ctx = {
    head, counts: {}, outlineId: "1", hf: [], pageNum: null, pageFmt: undefined,
    bin: (id) => {
      const href = items.get(id) || Object.keys(z).find((k) => k.startsWith("BinData/" + id + "."));
      const data = href && (z[href] || z["Contents/" + href]);
      const type = MIME[(href || "").split(".").pop().toLowerCase()];
      return data && type ? { data, type } : null;
    },
  };
  const sections = Object.keys(z).filter((k) => /^Contents\/section\d+\.xml$/.test(k)).sort((a, b) => parseInt(a.slice(16)) - parseInt(b.slice(16)));
  let page = null, first = {};
  const blocks = [];
  for (const s of sections) {
    const sec = kid(parseXml(part(s)), "hs:sec");
    const secPr = (function find(el) { return el.name === "hp:secPr" ? el : kids(el).map(find).find(Boolean); })(sec);
    if (at(secPr, "outlineShapeIDRef")) ctx.outlineId = at(secPr, "outlineShapeIDRef");
    if (!page) {
      const vis = kid(secPr, "hp:visibility");
      first = {
        hideHeader: at(vis, "hideFirstHeader") === "1", hideFooter: at(vis, "hideFirstFooter") === "1",
        hideNumber: at(vis, "hideFirstPageNum") === "1", number: n(kid(secPr, "hp:startNum"), "page"),
      };
      const pagePr = (function find(el) { return el.name === "hp:pagePr" ? el : kids(el).map(find).find(Boolean); })(sec);
      const m = kid(pagePr, "hp:margin");
      if (pagePr) page = {
        w: n(pagePr, "width"), h: n(pagePr, "height"), landscape: at(pagePr, "landscape") === "NARROWLY",
        top: n(m, "top"), bottom: n(m, "bottom"), left: n(m, "left"), right: n(m, "right"), header: n(m, "header"), footer: n(m, "footer"), gutter: n(m, "gutter"),
      };
    }
    blocks.push(...readParas(sec, ctx));
  }
  return { page: page || { w: 59528, h: 84188, top: 5668, bottom: 4252, left: 8504, right: 8504, header: 4252, footer: 4252, gutter: 0 }, blocks, first, hf: ctx.hf, pageNum: ctx.pageNum, pageFmt: ctx.pageFmt };
}

// ---------- model -> DOCX ----------
function markRun(m) {
  return m?.size ? { size: Math.round(m.size * 2), font: m.fontH || m.fontL ? { ascii: m.fontL || m.fontH, hAnsi: m.fontL || m.fontH, eastAsia: m.fontH || m.fontL } : undefined } : undefined;
}

function textRuns(r, ctx) {
  if (r.note) {
    const Ref = r.note.end ? EndnoteReferenceRun : FootnoteReferenceRun;
    return [new Ref({ children: children(r.note.blocks, { ...ctx, headings: [], hi: 0 }, ctx.bodyW) })];
  }
  const base = {
    bold: r.bold || undefined, italics: r.italic || undefined, strike: r.strike || undefined,
    underline: r.underline ? {} : undefined, color: r.color || "000000",
    size: r.size ? Math.round(r.size * 2) : undefined,
    scale: r.ratio && r.ratio !== 100 ? r.ratio : undefined,
    characterSpacing: r.spacing ? Math.round(((r.size || 10) * r.spacing) / 100 * 20) : undefined,
    font: r.fontH || r.fontL ? { ascii: r.fontL || r.fontH, hAnsi: r.fontL || r.fontH, eastAsia: r.fontH || r.fontL } : undefined,
  };
  if (r.field) return [new TextRun({ ...base, children: [r.field] })];
  const out = [];
  r.text.split("\n").forEach((line, i) => {
    const children = [];
    line.split("\t").forEach((piece, j) => { if (j) children.push(new Tab()); if (piece) children.push(piece); });
    out.push(new TextRun({ ...base, break: i ? 1 : undefined, children }));
  });
  return out;
}

const squash = (s) => (s || "").replace(/\\\$/g, "$").replace(/\s+/g, "");

function paragraph(b, ctx) {
  const pp = b.pp;
  let level = pp.outline || 0;
  // Headings kordoc found in the source (by text, in order), so the DOCX reads back the same
  const text = squash(b.runs.map((r) => r.text).join(""));
  const hint = ctx.headings[ctx.hi];
  if (text && hint && hint.text === text) { level = hint.level; ctx.hi++; }
  const indent = {};
  if (pp.intent < 0) { indent.left = Math.round((pp.left - pp.intent) * TW); indent.hanging = Math.round(-pp.intent * TW); }
  else { if (pp.left) indent.left = Math.round(pp.left * TW); if (pp.intent) indent.firstLine = Math.round(pp.intent * TW); }
  if (pp.right) indent.right = Math.round(pp.right * TW);
  const spacing = { before: Math.round((pp.prev || 0) * TW), after: Math.round((pp.next || 0) * TW) };
  // Hangul's percent spacing is a multiple of the largest font size on the line, the same pitch
  // whatever the font; Word's "auto" depends on font metrics, so use an exact pitch instead.
  const size = Math.max(...b.runs.map((r) => r.size || 0), b.runs.length ? 0 : b.mark.size || 0) || 10;
  // Hangul leaves out the gap below the last line of a cell; Word cannot, so a one-line
  // paragraph at the end of a cell gets just the line height (else rows grow and forms spill).
  const seg = b.seg?.height > 0 ? b.seg : null;
  if (seg && b.lastInCell && seg.lines === 1) Object.assign(spacing, { line: Math.round(seg.height * TW), lineRule: LineRuleType.EXACT });
  else if (seg && pp.lsType === "PERCENT") Object.assign(spacing, { line: Math.round((seg.height + seg.gap) * TW), lineRule: LineRuleType.EXACT });
  else if (pp.lsType === "PERCENT" && pp.lsValue) Object.assign(spacing, { line: Math.round(size * pp.lsValue / 100 * 20), lineRule: LineRuleType.EXACT });
  else if (pp.lsType === "FIXED" && pp.lsValue) Object.assign(spacing, { line: Math.round(pp.lsValue * TW), lineRule: LineRuleType.EXACT });
  else if (pp.lsType === "AT_LEAST" && pp.lsValue) Object.assign(spacing, { line: Math.round(pp.lsValue * TW), lineRule: LineRuleType.AT_LEAST });
  return new Paragraph({
    alignment: ALIGN[pp.align], indent, spacing,
    heading: level ? HEADINGS[Math.min(6, level)] : undefined,
    pageBreakBefore: b.pageBreak || undefined,
    run: markRun(b.mark),
    children: b.runs.flatMap((r) => textRuns(r, ctx)),
  });
}

function table(t, ctx, maxW) {
  let widths = t.widths.map((x) => x * TW);
  const total = widths.reduce((a, b) => a + b, 0);
  if (total > maxW) widths = widths.map((x) => (x * maxW) / total);
  widths = widths.map(Math.round);
  const byRow = Array.from({ length: t.rows }, () => []);
  for (const c of t.cells) if (c.row < t.rows) byRow[c.row].push(c);
  // Rows whose cells Hangul laid out as one-line paragraphs that fit keep Hangul's height
  // exactly. With "at least", Word's slightly taller rows add up and full-page form tables
  // spill onto the next page. Rows with wrapped text, tables or pictures stay "at least" so
  // nothing gets clipped.
  const exact = byRow.map((cells) => cells.length > 0 && cells.every((c) => c.fits)); // a merged cell is checked against its whole height
  const rows = byRow.map((cells, r) => new TableRow({
    height: t.rowH[r] ? { value: Math.round(t.rowH[r] * TW), rule: exact[r] ? HeightRule.EXACT : HeightRule.ATLEAST } : undefined,
    children: cells.sort((a, b) => a.col - b.col).map((c) => {
      const w = widths.slice(c.col, c.col + c.colSpan).reduce((a, b) => a + b, 0);
      const inner = children(c.blocks, ctx, Math.max(w - 200, 600));
      return new TableCell({
        children: inner.length && !(inner[inner.length - 1] instanceof Table) ? inner : [...inner, spacer()],
        columnSpan: c.colSpan > 1 ? c.colSpan : undefined,
        rowSpan: c.rowSpan > 1 ? c.rowSpan : undefined,
        width: { size: w, type: WidthType.DXA },
        margins: c.margin,
        verticalAlign: { CENTER: VerticalAlign.CENTER, BOTTOM: VerticalAlign.BOTTOM }[c.vAlign] || VerticalAlign.TOP,
        borders: c.fill?.borders,
        shading: c.fill?.fill ? { type: ShadingType.CLEAR, color: "auto", fill: c.fill.fill } : undefined,
      });
    }),
  }));
  return new Table({
    rows, margins: t.margin, columnWidths: widths, layout: TableLayoutType.FIXED, borders: TableBorders.NONE, // cells carry their own
    alignment: { CENTER: AlignmentType.CENTER, RIGHT: AlignmentType.RIGHT }[t.align],
    width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA },
  });
}

function image(b, maxW) {
  // 75 HWPUNIT per px at 96 dpi; fit the column
  let w = b.w / 75 || 300, h = b.h / 75 || 200;
  const maxPx = maxW / 15;
  if (w > maxPx) { h *= maxPx / w; w = maxPx; }
  return new Paragraph({ children: [new ImageRun({ type: b.type, data: b.data, transformation: { width: Math.round(w), height: Math.round(h) } })] });
}

// Word needs a paragraph after a table at the end of a cell and between two tables;
// Hangul has none there, so make it 1 pt high instead of a full line.
const spacer = () => new Paragraph({ spacing: { before: 0, after: 0, line: 20, lineRule: LineRuleType.EXACT }, run: { size: 2 } });

function children(blocks, ctx, maxW) {
  const out = [];
  for (const b of blocks) {
    if (b.kind === "p") out.push(paragraph(b, ctx));
    else if (b.kind === "img") out.push(image(b, maxW));
    else {
      // Word merges two tables that touch; keep a paragraph between them
      if (out[out.length - 1] instanceof Table) out.push(spacer());
      out.push(table(b, ctx, maxW));
    }
  }
  return out;
}

// Header and footer of the section. Hangul's "쪽 번호 매기기" becomes a line of its own.
function stories(src, ctx) {
  const { hf, first, pageNum } = src;
  const of = (kind, page) => hf.find((x) => x.kind === kind && x.page === page);
  const split = hf.some((x) => x.page !== "BOTH");
  const numberLine = (kind) => {
    if (!pageNum || pageNum.pos.includes("TOP") !== (kind === "header")) return [];
    const align = /LEFT/.test(pageNum.pos) ? "LEFT" : /RIGHT|OUTSIDE/.test(pageNum.pos) ? "RIGHT" : /INSIDE/.test(pageNum.pos) ? "LEFT" : "CENTER";
    const t = (text) => (pageNum.side ? [{ size: 10, text }] : []);
    return [{ kind: "p", mark: {}, pp: { align, left: 0, right: 0, intent: 0 }, runs: [...t(pageNum.side + " "), { size: 10, text: "", field: PAGE_FIELD.PAGE }, ...t(" " + pageNum.side)] }];
  };
  const make = (kind, page, isFirst) => {
    const hide = isFirst && (kind === "header" ? first.hideHeader : first.hideFooter);
    const story = hide ? null : of(kind, page) || of(kind, "BOTH");
    const blocks = [...(story?.blocks || []), ...(isFirst && first.hideNumber ? [] : numberLine(kind))];
    if (!blocks.length) return undefined;
    const body = children(blocks, { ...ctx, headings: [], hi: 0 }, ctx.bodyW);
    if (body.at(-1) instanceof Table) body.push(spacer());
    return new (kind === "header" ? Header : Footer)({ children: body });
  };
  const titlePage = first.hideHeader || first.hideFooter || first.hideNumber;
  const set = (kind) => ({ default: make(kind, "ODD"), even: split ? make(kind, "EVEN") : undefined, first: titlePage ? make(kind, "ODD", true) : undefined });
  return { headers: set("header"), footers: set("footer"), split, titlePage };
}

/**
 * @param {Uint8Array} hwpx
 * @param {{ title?: string, headings?: {text: string, level: number}[] }} [opts]
 *   headings: kordoc's heading blocks of the source, so the DOCX gets the same heading levels
 * @returns {Promise<{ data: Uint8Array, warnings: string[] }>}
 */
export async function hwpxToDocx(hwpx, opts = {}) {
  const src = readHwpx(hwpx);
  const { page, blocks } = src;
  const ctx = { headings: (opts.headings || []).map((h) => ({ text: squash(h.text), level: h.level })), hi: 0 };
  const [w, h] = page.landscape ? [Math.max(page.w, page.h), Math.min(page.w, page.h)] : [page.w, page.h];
  const tw = (x) => Math.round(x * TW);
  ctx.bodyW = tw(w - page.left - page.right);
  const { headers, footers, split, titlePage } = stories(src, ctx);
  // ponytail: one DOCX section, so a header that changes later in the document cannot follow
  const warnings = src.hf.some((x, i) => src.hf.findIndex((y) => y.kind === x.kind && y.page === x.page) < i)
    ? ["문서 중간에 바뀌는 머리말·꼬리말은 처음 것만 옮겼습니다."] : [];
  // Hangul may set a footer at the top of its area; Word measures from the footer's last line
  const foot = src.hf.find((x) => x.kind === "footer");
  const footH = foot?.vAlign === "TOP" ? foot.blocks.at(-1)?.seg?.bottom : 0;
  const footer = page.bottom + (footH ? Math.max(0, page.footer - footH) : 0);
  const doc = new Document({
    title: opts.title || undefined,
    creator: "docbridge",
    evenAndOddHeaderAndFooters: split,
    styles: { default: { document: { run: { font: { ascii: "함초롬바탕", hAnsi: "함초롬바탕", eastAsia: "함초롬바탕" }, size: 20 } } } },
    sections: [{
      headers, footers,
      properties: {
        titlePage,
        page: {
          pageNumbers: { start: src.first.number || undefined, formatType: NUM_FMT[src.pageFmt] },
          size: { width: tw(w), height: tw(h), orientation: page.landscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT },
          margin: { top: tw(page.top + page.header), bottom: tw(page.bottom + page.footer), left: tw(page.left), right: tw(page.right), header: tw(page.top), footer: tw(footer), gutter: tw(page.gutter) },
        },
      },
      children: ((body) => body.at(-1) instanceof Table ? [...body, spacer()] : body)(children(blocks, ctx, ctx.bodyW)),
    }],
  });
  return { data: new Uint8Array(await Packer.toArrayBuffer(doc)), warnings };
}
