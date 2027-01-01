// HWPX -> DOCX that keeps formatting. HWP 5 goes through kordoc's convertToHwpx
// first (it keeps formatting), so this one reader serves both.
//
// Reads header.xml (fonts, charPr, paraPr, borderFill, styles) and section*.xml
// directly. Carried over: runs (bold, italic, underline, strike, size, fonts,
// colour), paragraph alignment, indents, spacing, line spacing, page breaks,
// tables (column widths, row heights, merges, vertical alignment, borders,
// shading, nested tables), text boxes, lines and groups (docx-shape.js draws them),
// images, headers/footers (both/odd/even pages, page numbers), footnotes and endnotes,
// page size/orientation/margins.
// Hangul automatic numbering, outline numbers and bullets become plain text in front of the
// paragraph, the way kordoc reads them. Page number hiding, new page numbers and headers that
// change mid-document become Word sections (see toSections). Not yet: equations, multi-column layout.

import {
  Document, Packer, Paragraph, TextRun, Tab, Table, TableRow, TableCell, ImageRun, HeadingLevel,
  HorizontalPositionRelativeFrom, VerticalPositionRelativeFrom, WidthType, AlignmentType, BorderStyle, LineRuleType, VerticalAlign, ShadingType, PageOrientation,
  HeightRule, TabStopType, LeaderType, TableLayoutType, TableBorders, Header, Footer, PageNumber, FootnoteReferenceRun, EndnoteReferenceRun,
} from "docx";
import { unzipSync, zipSync, strFromU8, strToU8 } from "fflate";
import { parseXml, kids, kid, FMT, halfSpaceRest } from "./docx-to-hwpx.js";
import { ShapeRun } from "./docx-shape.js";

const TW = 1 / 5; // twips per HWPUNIT
const ALIGN = { LEFT: AlignmentType.LEFT, CENTER: AlignmentType.CENTER, RIGHT: AlignmentType.RIGHT, JUSTIFY: AlignmentType.JUSTIFIED, DISTRIBUTE: AlignmentType.DISTRIBUTE, DISTRIBUTE_SPACE: AlignmentType.DISTRIBUTE };
const HEADINGS = [null, HeadingLevel.HEADING_1, HeadingLevel.HEADING_2, HeadingLevel.HEADING_3, HeadingLevel.HEADING_4, HeadingLevel.HEADING_5, HeadingLevel.HEADING_6];
const BORDER = { NONE: BorderStyle.NONE, SOLID: BorderStyle.SINGLE, DASH: BorderStyle.DOTTED, DOT: BorderStyle.DASHED, DOUBLE_SLIM: BorderStyle.DOUBLE, SLIM_THICK: BorderStyle.DOUBLE, THICK_SLIM: BorderStyle.DOUBLE, SLIM_THICK_SLIM: BorderStyle.TRIPLE };
const TAB = { LEFT: TabStopType.LEFT, CENTER: TabStopType.CENTER, RIGHT: TabStopType.RIGHT, DECIMAL: TabStopType.DECIMAL };
// As Hangul draws them, whatever the name (borders too): DASH and CIRCLE are dots, DOT is short dashes. The rest are solid lines.
// Not Word's middle dot: Korean fonts draw it a full character wide
const LEADER = { NONE: undefined, DASH: LeaderType.DOT, CIRCLE: LeaderType.DOT, DOT: LeaderType.HYPHEN, DASH_DOT: LeaderType.HYPHEN, DASH_DOT_DOT: LeaderType.HYPHEN, LONG_DASH: LeaderType.HYPHEN };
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
      halfSpace: at(c, "useFontSpace") !== "1", // spaces half an em wide, whatever the font
      sup: !!kid(c, "hh:supscript"), sub: !!kid(c, "hh:subscript"),
      underline: !!u && at(u, "type") !== "NONE",
      strike: !!s && !["NONE", "3D", undefined].includes(at(s, "shape")), // Hangul writes "3D" for no line, and draws none
    });
  }
  const tabs = new Map(kids(kid(ref, "hh:tabProperties"), "hh:tabPr").map((t) => [at(t, "id"), {
    autoLeft: at(t, "autoTabLeft") === "1", autoRight: at(t, "autoTabRight") === "1",
    items: kids(t).flatMap((k) => (k.name === "hp:switch" ? kids(kid(k, "hp:case"), "hh:tabItem") : k.name === "hh:tabItem" ? [k] : []))
      .map((i) => ({ pos: n(i, "pos"), type: at(i, "type"), leader: at(i, "leader") })),
  }]));
  const paras = new Map();
  for (const p of kids(kid(ref, "hh:paraProperties"), "hh:paraPr")) {
    const br = kid(p, "hh:breakSetting");
    const m = pick(p, "hh:margin"), ls = pick(p, "hh:lineSpacing"), h = pick(p, "hh:heading");
    const mv = (t) => n(kid(m, "hc:" + t), "value");
    paras.set(at(p, "id"), {
      align: at(kid(p, "hh:align"), "horizontal"),
      // The names mislead: in files Hangul laid out, KEEP_WORD lines end inside words, BREAK_WORD lines at spaces
      anywhere: at(br, "breakNonLatinWord") === "KEEP_WORD",
      widow: at(br, "widowOrphan") === "1", keepNext: at(br, "keepWithNext") === "1", keepLines: at(br, "keepLines") === "1",
      intent: mv("intent"), left: mv("left"), right: mv("right"), prev: mv("prev"), next: mv("next"),
      tabs: tabs.get(at(p, "tabPrIDRef")),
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
    const pic = kid(kid(b, "hc:fillBrush"), "hc:imgBrush");
    // Word cells have no gradient: use the colour halfway
    const ends = kids(kid(kid(b, "hc:fillBrush"), "hc:gradation"), "hc:color").map((c) => hex(at(c, "value"))).filter(Boolean);
    const mid = ends.length > 1 ? [0, 2, 4].map((i) => Math.round((parseInt(ends[0].slice(i, i + 2), 16) + parseInt(ends.at(-1).slice(i, i + 2), 16)) / 2).toString(16).padStart(2, "0")).join("").toUpperCase() : undefined;
    fills.set(at(b, "id"), {
      borders: { top: side("top"), bottom: side("bottom"), left: side("left"), right: side("right") },
      fill: hex(face) && hex(face) !== "FFFFFF" ? hex(face) : mid,
      pic: pic && { id: at(kid(pic, "hc:img"), "binaryItemIDRef"), stretch: at(pic, "mode") === "TOTAL" },
    });
  }
  return { chars, paras, fills, numberings, bullets };
}

// ---------- section*.xml -> model ----------
// model: { kind:"p", pp, runs:[{text, ...charPr}], pageBreak } | { kind:"tbl", ... } | { kind:"img", pics:[...], ... }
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
  const fmt = (levels.get(lv)?.text ?? `^${lv}.`).replace(/\^([nN])/g, (_, x) => Array.from({ length: lv }, (_, i) => `^${i + 1}`).join(".") + (x === "N" ? "." : ""));
  return fmt.replace(/\^(10|[1-9])/g, (_, d) => {
    const h = levels.get(+d);
    const num = (h?.start ?? 1) + Math.max((c[+d] || 0) - 1, 0);
    return (FMT[NUM_FMT[h?.fmt]] || String)(Math.max(num, 1));
  }).replace(/\^/g, "").trim();
}

const SHAPES = new Set(["hp:rect", "hp:ellipse", "hp:polygon", "hp:arc", "hp:curve", "hp:line", "hp:connectLine", "hp:container"]);

// Private-use characters that only Hangul's fonts can draw: boxed digits (U+F02B1..), and circled
// numbers from 10 up made of two halves (U+F0289.. tens, U+F0292.. units)
export const plainGlyphs = (s) => s.replace(/[\u{F02B1}-\u{F02B9}]/gu, (c) => `[${c.codePointAt(0) - 0xf02b0}]`).replace(/([\u{F0289}-\u{F0291}])([\u{F0292}-\u{F029B}])/gu, (_, a, b) => {
  const v = (a.codePointAt(0) - 0xf0288) * 10 + b.codePointAt(0) - 0xf0292;
  return v <= 50 ? FMT.decimalEnclosedCircle(v) : `(${v})`;
});

// Where a shape's own box (orgSz) ends up: renderingInfo holds a translation, then scale and rotation
// for each enclosing group and the shape itself, all relative to the outermost object
function placed(el) {
  const mul = (a, b) => [a[0] * b[0] + a[1] * b[3], a[0] * b[1] + a[1] * b[4], a[0] * b[2] + a[1] * b[5] + a[2], a[3] * b[0] + a[4] * b[3], a[3] * b[1] + a[4] * b[4], a[3] * b[2] + a[4] * b[5] + a[5]];
  const ms = kids(kid(el, "hp:renderingInfo")).map((m) => ({ rot: m.name === "hc:rotMatrix", e: [1, 2, 3, 4, 5, 6].map((i) => n(m, "e" + i)) }));
  let m = [1, 0, 0, 0, 1, 0];
  for (let i = 0; i < ms.length; i++) { // each scale is applied before the rotation written after it
    if (!ms[i].rot && ms[i + 1]?.rot) { m = mul(mul(m, ms[i + 1].e), ms[i].e); i++; } else m = mul(m, ms[i].e);
  }
  const org = kid(el, "hp:orgSz"), ow = n(org, "width"), oh = n(org, "height");
  const w = ow * Math.hypot(m[0], m[3]), h = oh * Math.hypot(m[1], m[4]);
  const cx = m[0] * ow / 2 + m[1] * oh / 2 + m[2], cy = m[3] * ow / 2 + m[4] * oh / 2 + m[5];
  const deg = Math.round(Math.atan2(m[3], m[0]) * 1800 / Math.PI) / 10;
  return { x: cx - w / 2, y: cy - h / 2, w, h, rot: (deg + 360) % 360, flipV: m[0] * m[4] - m[1] * m[3] < 0, ow, oh };
}

const visible = (c) => hex(c) || undefined;
function shapeFill(el) {
  const brush = kid(el, "hc:fillBrush"), win = kid(brush, "hc:winBrush"), grad = kid(brush, "hc:gradation");
  if (visible(at(win, "faceColor"))) return { color: visible(at(win, "faceColor")), alpha: n(win, "alpha") };
  const stops = kids(grad, "hc:color").map((c) => visible(at(c, "value"))).filter(Boolean);
  return stops.length > 1 ? { stops, angle: n(grad, "angle"), alpha: n(grad, "alpha") } : undefined;
}

function shapeLine(el) {
  const l = kid(el, "hp:lineShape"), style = at(l, "style");
  if (!l || style === "NONE") return undefined;
  const arrow = (k) => { const v = at(l, k); return v && v !== "NORMAL"; };
  return { style, width: n(l, "width"), color: hex(at(l, "color")) || "000000", double: /DOUBLE|SLIM/.test(style), head: arrow("headStyle"), tail: arrow("tailStyle") };
}

// One shape, or null if Word cannot hold it as a shape
function readPart(el, ctx) {
  const p = placed(el);
  if (el.name === "hp:pic") {
    const file = ctx.bin(at(kid(el, "hc:img"), "binaryItemIDRef"));
    return file ? { ...p, pic: file, line: shapeLine(el) } : null;
  }
  const line = shapeLine(el);
  if (el.name === "hp:line" || el.name === "hp:connectLine") {
    const pt = (k) => kid(el, "hc:" + k) || kid(el, "hp:" + k), a = pt("startPt"), b = pt("endPt");
    return line ? { ...p, geom: "line", line, flipH: n(b, "x") < n(a, "x"), flipV: p.flipV !== n(b, "y") < n(a, "y") } : null;
  }
  const geom = { "hp:rect": n(el, "ratio") ? "roundRect" : "rect", "hp:ellipse": "ellipse", "hp:polygon": "polygon" }[el.name];
  if (!geom) return null;
  const pts = geom === "polygon" ? kids(el, "hc:pt").map((q) => [n(q, "x"), n(q, "y")]) : undefined;
  if (pts && pts.length < 2) return null;
  const dt = kid(el, "hp:drawText"), sub = kid(dt, "hp:subList"), tm = kid(dt, "hp:textMargin");
  const blocks = dt ? readParas(sub, { ...ctx, inBox: true }) : undefined, last = blocks?.at(-1);
  if (last?.kind === "p") { last.lastInCell = true; last.pp = { ...last.pp, next: 0 }; }
  // Word cuts off lines that reach into the margin, Hangul lets them; give up margins that do not move the text
  const inset = ["left", "right", "top", "bottom"].map((k) => (tm ? n(tm, k) : 283));
  if (at(sub, "vertAlign") !== "BOTTOM") {
    if (at(sub, "vertAlign") === "CENTER") inset[2] = Math.max(0, inset[2] - inset[3]);
    inset[3] = 0;
  }
  return {
    ...p, geom, points: pts, pointsW: p.ow, pointsH: p.oh, line, fill: shapeFill(el), vAlign: at(sub, "vertAlign"),
    inset, blocks,
  };
}

const hasNote = (blocks) => blocks.some((b) => (b.kind === "p" ? b.runs.some((r) => r.note) : b.kind === "tbl" && b.cells.some((c) => hasNote(c.blocks))));

// The whole object as a Word drawing, or null: Word allows no shape or note inside a text box
function readDrawing(el, ctx) {
  if (ctx.inBox) return null;
  const group = el.name === "hp:container", saved = structuredClone(ctx.counts);
  const members = (g) => kids(g).flatMap((k) => (k.name === "hp:container" ? members(k) : k.name === "hp:pic" || SHAPES.has(k.name) ? [k] : []));
  const parts = (group ? members(el) : [el]).map((k) => readPart(k, ctx));
  if (!parts.length || parts.some((p) => !p || (p.blocks && hasNote(p.blocks)))) {
    for (const k in ctx.counts) delete ctx.counts[k];
    Object.assign(ctx.counts, saved); // read again as body text
    if (el.name !== "hp:line" && el.name !== "hp:connectLine") ctx.flat.n++;
    return null;
  }
  const sz = kid(el, "hp:sz"), pos = kid(el, "hp:pos"), out = kid(el, "hp:outMargin");
  const w = n(sz, "width") || parts[0].w, h = n(sz, "height") || (group ? parts[0].h : 0);
  if (!group && !parts[0].rot) Object.assign(parts[0], { w, h });
  // Hangul places the space a turned object takes, Word the object before it is turned
  const lead = !group && parts[0].rot ? { horz: Math.round(parts[0].x), vert: Math.round(parts[0].y) } : { horz: 0, vert: 0 };
  const axis = (dir, none) => {
    const v = at(pos, dir + "Align"), align = v !== none && !(n(pos, dir + "Offset") | 0) ? { LEFT: "left", TOP: "top", CENTER: "center", RIGHT: "right", BOTTOM: "bottom" }[v] : undefined;
    return { rel: at(pos, dir + "RelTo"), align, off: (n(pos, dir + "Offset") | 0) + lead[dir] };
  };
  return {
    group, parts, w: group ? w : parts[0].w, h: group ? h : parts[0].h,
    float: at(pos, "treatAsChar") === "1" ? null : {
      wrap: at(el, "textWrap"), h: axis("horz", "LEFT"), v: axis("vert", "TOP"), z: n(el, "zOrder"),
      dist: ["left", "right", "top", "bottom"].map((k) => n(out, k)),
    },
  };
}

// Laid over or under the text: has to float in Word too
const overText = (el) => /^(IN_FRONT_OF|BEHIND)_TEXT$/.test(at(el, "textWrap")) && at(kid(el, "hp:pos"), "treatAsChar") === "0";

// Text and pictures inside a drawing object, for the body text. A group's members come out one after another.
function readShape(el, ctx) {
  const dt = kid(el, "hp:drawText");
  const out = dt ? readParas(kid(dt, "hp:subList"), ctx) : [];
  for (const k of kids(el)) {
    if (k.name === "hp:pic") { const img = readPic(k, ctx); if (img) out.push(img); }
    else if (SHAPES.has(k.name)) out.push(...readShape(k, ctx));
  }
  return out;
}

// An object with its caption above or below it
function captioned(el, blocks, ctx) {
  const cap = kid(el, "hp:caption"), text = cap ? readParas(kid(cap, "hp:subList"), ctx) : [];
  return at(cap, "side") === "TOP" ? [...text, ...blocks] : [...blocks, ...text];
}

// Floats lower than the line it is anchored to: the paragraph's text comes first
function isBelow(el) {
  const pos = kid(el, "hp:pos");
  return at(pos, "treatAsChar") === "0" && at(pos, "vertRelTo") === "PARA" && at(pos, "vertAlign") === "TOP" && (n(pos, "vertOffset") | 0) >= 500;
}

const PAGE_FIELD = { PAGE: PageNumber.CURRENT, TOTAL_PAGE: PageNumber.TOTAL_PAGES };

// The same for reading an HWPX file with kordoc, which takes the prompts for text (from HWP it leaves them out)
export function withoutPrompts(bytes) {
  const isSection = (name) => /^Contents\/section\d+\.xml$/.test(name);
  if (bytes[0] !== 0x50) return bytes; // not a ZIP file
  const has = Object.values(unzipSync(bytes, { filter: (f) => isSection(f.name) })).some((x) => strFromU8(x).includes('type="CLICK_HERE"'));
  if (!has) return bytes;
  const z = unzipSync(bytes), plain = (x) => squash(x.replace(/<[^>]*>/g, ""));
  for (const name of Object.keys(z).filter(isSection)) {
    z[name] = strToU8(strFromU8(z[name]).replace(/(<hp:fieldBegin [^>]*type="CLICK_HERE"[\s\S]*?<\/hp:fieldBegin>)([\s\S]*?)(?=<hp:fieldEnd )/g, (all, field, body) => {
      const prompt = /name="Direction"[^>]*>([^<]*)</.exec(field)?.[1];
      return prompt && plain(body) === squash(prompt) ? field + body.replace(/(<hp:t(?: [^>]*)?>)[\s\S]*?<\/hp:t>/g, "$1</hp:t>") : all;
    }));
  }
  return zipSync(z, { level: 0 });
}

// Headers, footers, notes and page numbers. Returns the runs that stay in the paragraph.
function readCtrl(ctrl, cp, ctx) {
  const out = [];
  for (const c of kids(ctrl)) {
    const sub = kid(c, "hp:subList");
    // An empty form field holds its prompt as text. Hangul shows it on screen but never prints it.
    if (c.name === "hp:fieldBegin" && at(c, "type") === "CLICK_HERE") {
      const prompt = kids(kid(c, "hp:parameters"), "hp:stringParam").find((x) => at(x, "name") === "Direction");
      ctx.prompt = prompt && squash(textOf(prompt));
    } else if (c.name === "hp:fieldEnd") ctx.prompt = "";
    if (c.name === "hp:header" || c.name === "hp:footer") {
      ctx.autoFmt = undefined;
      const blocks = readParas(sub, ctx);
      ctx.events.push({ on: "story", kind: c.name.slice(3), page: at(c, "applyPageType") || "BOTH", vAlign: at(sub, "vertAlign"), blocks, fmt: ctx.autoFmt });
    } else if (c.name === "hp:footNote" || c.name === "hp:endNote") {
      out.push({ ...cp, text: "", note: { end: c.name === "hp:endNote", blocks: readParas(sub, ctx) } });
    } else if (c.name === "hp:autoNum" && PAGE_FIELD[at(c, "numType")]) { // a note's own number is drawn by Word
      ctx.autoFmt ||= at(kid(c, "hp:autoNumFormat"), "type");
      out.push({ ...cp, text: "", field: PAGE_FIELD[at(c, "numType")] });
    } else if (c.name === "hp:pageNum") {
      const pos = at(c, "pos") || "";
      ctx.events.push({ on: "pageNum", pageNum: /^(OUTSIDE_|INSIDE_)?(TOP|BOTTOM)/.test(pos) ? { pos, side: at(c, "sideChar") || "", fmt: at(c, "formatType") } : null });
    } else if (c.name === "hp:pageHiding") {
      ctx.events.push({ on: "hide", header: at(c, "hideHeader") === "1", footer: at(c, "hideFooter") === "1", number: at(c, "hidePageNum") === "1" });
    } else if (c.name === "hp:newNum" && at(c, "numType") === "PAGE") ctx.events.push({ on: "newNum", num: n(c, "num") });
  }
  return out;
}

// Tables treated as letters that share a line. Word has no such tables.
// boxes: those among text go into a text box in the line. A box cannot break over pages, stand in another box or hold
//   notes and shapes: such tables stay on their own.
// row: those beside each other become the cells of a table without borders
function inLine(p, ctx) {
  const all = kids(p, "hp:run").flatMap((r) => kids(r)), line = n(kid(kid(p, "hp:linesegarray"), "hp:lineseg"), "horzsize") || Infinity;
  const width = (t) => n(kid(t, "hp:sz"), "width"), inside = (el) => kids(el).some((k) => NOT_IN_BOX.has(k.name) || inside(k));
  const list = all.filter((k) => k.name === "hp:tbl" && at(kid(k, "hp:pos"), "treatAsChar") === "1" && !kid(k, "hp:caption"));
  if (all.some((k) => k.name === "hp:t" && textOf(k).trim())) return { row: [], boxes: ctx.inBox ? [] : list.filter((t) => width(t) < line * 0.9 && n(kid(t, "hp:sz"), "height") < 20000 && !inside(t)) };
  const alone = !all.some((k) => k.name === "hp:pic" || k.name === "hp:lineBreak" || SHAPES.has(k.name) || (k.name === "hp:tbl" && !list.includes(k)));
  return { boxes: [], row: alone && list.length > 1 && list.reduce((sum, t) => sum + width(t), 0) <= line ? list : [] };
}

function tableRow(list, ctx) {
  const none = { top: 0, bottom: 0, left: 0, right: 0 }, size = (t, k) => n(kid(t, "hp:sz"), k);
  const cells = list.map((t, col) => ({ row: 0, col, colSpan: 1, rowSpan: 1, width: size(t, "width"), height: size(t, "height"), margin: none, vAlign: "BOTTOM", whole: true, blocks: [{ ...readTable(t, ctx), align: "LEFT" }] }));
  return { kind: "tbl", margin: none, rows: 1, cols: cells.length, widths: cells.map((c) => c.width), rowH: [Math.max(...cells.map((c) => c.height))], cells };
}
const NOT_IN_BOX = new Set(["hp:footNote", "hp:endNote", ...SHAPES]);

function tableBox(tbl, ctx) {
  const sz = kid(tbl, "hp:sz"), om = kid(tbl, "hp:outMargin");
  // at least 1 pt around it, or the box cuts off half of the borders; 2 pt more for the paragraph Word wants below
  const inset = ["left", "right", "top", "bottom"].map((k) => Math.max(100, n(om, k)));
  const w = n(sz, "width") + inset[0] + inset[1], h = n(sz, "height") + inset[2] + inset[3] + 200;
  return { float: null, w, h, parts: [{ x: 0, y: 0, w, h, geom: "rect", inset, vAlign: "TOP", blocks: [{ ...readTable(tbl, { ...ctx, inBox: true }), align: "LEFT" }] }] };
}

// Something to see besides text
const holds = (r) => r.note || r.field || r.shape || r.pic;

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
      if (force || cur.runs.some((r) => r.text.trim() || holds(r))) out.push(cur);
      cur = { kind: "p", pp, mark, seg, runs: [], pageBreak: false };
    };
    const start = out.length;
    let objects = 0, shape;
    const below = [];
    const place = (el, blocks) => {
      blocks = captioned(el, blocks, ctx);
      if (!blocks.length) return;
      objects++;
      // Space Hangul leaves around the object: the paragraph's own and the object's outer margin
      const pos = kid(el, "hp:pos"), om = kid(el, "hp:outMargin"), inline = at(pos, "treatAsChar") === "1", down = at(pos, "vertRelTo") === "PARA" ? Math.max(0, n(pos, "vertOffset") | 0) : 0;
      blocks[0].before = (pp.prev || 0) + n(om, "top") + (inline || isBelow(el) ? 0 : down);
      blocks.at(-1).after = (pp.next || 0) + n(om, "bottom") + (inline && segs.length ? Math.max(0, n(segs.at(-1), "spacing")) : 0);
      const blank = !cur.runs.some((r) => r.text.trim() || holds(r));
      // spaces typed to push an inline picture along
      if (inline && blank && blocks[0].kind === "img") blocks[0].pics[0].lead = cur.runs;
      // Pictures of one paragraph stand side by side
      const row = blank && blocks.length === 1 && [out.length > start && out.at(-1), below.at(-1)].find((b) => b && beside(b, blocks[0]));
      if (row) {
        flush();
        row.pics.push(...blocks[0].pics);
        if (!row.inline) row.pics.sort((a, b) => a.x - b.x);
      } else if (isBelow(el)) below.push(...blocks);
      else { flush(); out.push(...blocks); }
    };
    let marker = paraMarker(pp.head, ctx);
    const { boxes, row: abreast } = inLine(p, ctx);
    const hasText = kids(p, "hp:run").some((r) => kids(r, "hp:t").some((t) => textOf(t).trim()));
    for (const run of kids(p, "hp:run")) {
      const cp = ctx.head.chars.get(at(run, "charPrIDRef")) || {};
      for (const k of kids(run)) {
        if (k.name === "hp:t") {
          const t = plainGlyphs(textOf(k));
          if (ctx.prompt && squash(t) === ctx.prompt) continue;
          if (marker && t.trim()) { cur.runs.push({ ...cp, text: marker + " " }); marker = ""; }
          if (t) cur.runs.push({ ...cp, text: t });
        }
        else if (k.name === "hp:ctrl") cur.runs.push(...readCtrl(k, cp, ctx));
        else if (k.name === "hp:compose") cur.runs.push({ ...cp, text: plainGlyphs(at(k, "composeText") || "") });
        else if (boxes.includes(k)) cur.runs.push({ ...cp, text: "", shape: tableBox(k, ctx) });
        else if (abreast.includes(k)) { if (k === abreast[0]) place(k, [{ ...tableRow(abreast, ctx), align: pp.align }]); }
        else if (k.name === "hp:tbl") place(k, [{ ...readTable(k, ctx), align: pp.align }]);
        else if ((SHAPES.has(k.name) || (k.name === "hp:pic" && overText(k))) && (shape = readDrawing(k, ctx))) {
          cur.runs.push({ ...cp, text: "", shape });
          below.push(...captioned(k, [], ctx));
        }
        else if (k.name === "hp:pic" && hasText && at(kid(k, "hp:pos"), "treatAsChar") === "1" && !kid(k, "hp:caption")) {
          const img = readPic(k, ctx); // a letter of the text around it
          if (img) cur.runs.push({ ...cp, text: "", pic: img.pics[0] });
        }
        else if (k.name === "hp:pic") place(k, [readPic(k, ctx, pp.align)].filter(Boolean));
        else if (SHAPES.has(k.name)) place(k, readShape(k, ctx));
      }
    }
    // keep empty paragraphs (they are spacing in Hangul documents), drop the shell around objects
    if (cur.runs.length || !objects) flush(true);
    // The stored line height includes the table or picture that now stands on its own
    if (objects) for (const b of out.slice(start)) if (b.kind === "p" && b.seg === seg) {
      b.seg = undefined;
      b.thin = !b.runs.some((r) => r.text.trim() || r.note || r.field || r.pic);
      if (b.thin) b.runs = b.runs.filter(holds); // spaces left around the object: rhwp gives them a full line
      if (b.thin && !b.runs.length) out.splice(out.indexOf(b), 1); // even 1 pt each adds up and pushes the last line off the page
    }
    out.push(...below);
    // A paragraph that starts with a table or picture passes its page break on
    if (at(p, "pageBreak") === "1" && out[start] && !out.slice(start).some((b) => b.pageBreak)) out[start].pageBreak = true;
  }
  return out;
}

// Does this picture go on the line of the ones before it? Inline ones follow each other like letters;
// floating ones do when they overlap in height only (300: Hangul users let them touch)
function beside(row, img) {
  if (row.kind !== "img" || img.kind !== "img" || row.inline !== img.inline) return false;
  const [b] = img.pics;
  return row.inline || row.pics.every((a) => a.x !== undefined && b.x !== undefined
    && (a.x + a.w <= b.x + 300 || b.x + b.w <= a.x + 300) && a.y < b.y + b.h && b.y < a.y + a.h);
}

// Height of the lines the pictures take
function picsHeight({ pics }, w) {
  let sum = 0, line = 0, x = 0;
  for (const p of pics) {
    if (x && x + p.w > w) { sum += line; line = x = 0; }
    x += p.w; line = Math.max(line, p.h);
  }
  return sum + line;
}

// Rough height of a cell's contents, in a cell of width w
const filled = (blocks, w) => blocks.reduce((sum, b) => sum + (b.kind === "tbl" ? b.rowH.reduce((x, y) => x + y, 0) : b.kind === "img" ? picsHeight(b, w)
  : b.thin ? 0 : (b.pp.prev || 0) + (b.pp.next || 0) + (b.seg ? b.seg.lines * (b.seg.height + b.seg.gap) : Math.max(1, Math.ceil(textWidth(b) / w)) * (b.runs[0]?.size || 10) * 130)), 0);

// Rough width of a paragraph set on one line
const textWidth = (b) => b.runs.reduce((sum, r) => sum + [...(r.text || "")].reduce((w, ch) => w + (ch.charCodeAt(0) > 0x2000 ? 1 : 0.55), 0) * (r.size || 10) * ((r.ratio || 100) + (r.spacing || 0)), 0);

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
      cell.back = readBack(cell.fill?.pic, cell.width, cell.height, ctx);
      const last = cell.blocks.at(-1);
      if (last?.kind === "p") last.lastInCell = true;
      else if (last) last.after = 0;
      // The height Hangul gave the cell: its text and margins can be taller than the stored height
      const pad = own || kid(tbl, "hp:inMargin");
      // One line in Hangul, and with room to stay so in Word: a fixed row height cuts off a second
      // line. Files without stored line layout tell nothing about the lines.
      const room = (cell.width - n(pad, "left") - n(pad, "right")) * 0.95;
      cell.oneLine = cell.blocks.every((b) => b.kind === "p" && !b.runs.some((r) => r.shape || r.pic) && (b.seg ? b.seg.lines <= 1 && textWidth(b) + (b.pp.left || 0) + (b.pp.right || 0) < room : !b.runs.some((r) => r.text)));
      const bottom = Math.max(0, ...cell.blocks.map((b) => b.seg?.bottom || 0));
      if (cell.blocks.every((b) => b.kind === "p")) cell.height = Math.max(cell.height, bottom + n(pad, "top") + n(pad, "bottom"));
      if (at(tc, "header") === "1") cell.header = true;
      // Word keeps the gap below the last line; take it out of the margin
      if (last?.kind === "p" && last.seg?.lines > 1 && last.seg.gap > 0) {
        const m = cell.margin || margins(kid(tbl, "hp:inMargin"));
        if (m) cell.margin = { ...m, bottom: Math.max(0, Math.round(m.bottom - last.seg.gap * TW)) };
      }
    }
  }
  const rows = Math.max(n(tbl, "rowCnt"), ...cells.map((c) => c.row + c.rowSpan));
  const cols = Math.max(n(tbl, "colCnt"), ...cells.map((c) => c.col + c.colSpan));
  // Column widths: walk from the left edge, each cell placing one edge from the other. Cells that
  // span columns differently in every row still agree on where the edges are. Where a few cells
  // disagree, the width most cells have goes first.
  const spans = new Map();
  for (const c of cells) {
    const key = `${c.col},${c.colSpan},${c.width}`;
    if (!spans.has(key)) spans.set(key, { a: c.col, b: c.col + c.colSpan, width: c.width, count: 0 });
    spans.get(key).count++;
  }
  const common = [...spans.values()].filter((s) => s.width > 0).sort((x, y) => y.count - x.count);
  const edge = [0];
  for (let s; (s = common.find((s) => (edge[s.a] === undefined) !== (edge[s.b] === undefined))); ) {
    if (edge[s.b] === undefined) edge[s.b] = edge[s.a] + s.width;
    else edge[s.a] = edge[s.b] - s.width;
  }
  if (edge[cols] === undefined) edge[cols] = Math.max(...edge.filter((x) => x !== undefined)) + 5000 // no width given;
  // An edge no cell ends at lies evenly between its neighbours; none may go backwards
  for (let i = 1; i < cols; i++) {
    if (edge[i] === undefined) {
      let k = i;
      while (edge[k] === undefined) k++;
      edge[i] = edge[i - 1] + (edge[k] - edge[i - 1]) / (k - i + 1);
    }
  }
  const w = Array.from({ length: cols }, (_, i) => Math.max(20, edge[i + 1] - edge[i]));
  const rowH = new Array(rows).fill(0);
  for (const c of cells) if (c.rowSpan === 1) rowH[c.row] = Math.max(rowH[c.row], c.height);
  // Merged cells taller than their rows make the last of them grow
  for (const c of cells) {
    if (c.rowSpan === 1) continue;
    const have = rowH.slice(c.row, c.row + c.rowSpan).reduce((a, b) => a + b, 0);
    if (rowH[c.row + c.rowSpan - 1] && c.height > have) rowH[c.row + c.rowSpan - 1] += c.height - have;
  }
  return { kind: "tbl", repeatHeader: at(tbl, "repeatHeader") === "1", margin: margins(kid(tbl, "hp:inMargin")), rows, cols, widths: w, rowH, cells };
}

// cell padding in twips (Word's default 0.19 cm sides would wrap text earlier than Hangul)
function margins(m) {
  return m ? { top: Math.round(n(m, "top") * TW), bottom: Math.round(n(m, "bottom") * TW), left: Math.round(n(m, "left") * TW), right: Math.round(n(m, "right") * TW) } : undefined;
}

// Width and height in pixels, from the file itself
function pixels({ data: d, type }) {
  const v = new DataView(d.buffer, d.byteOffset, d.byteLength);
  if (type === "png" && d.length > 24) return [v.getUint32(16), v.getUint32(20)];
  if (type === "gif" && d.length > 10) return [v.getUint16(6, true), v.getUint16(8, true)];
  if (type === "bmp" && d.length > 26) return [v.getInt32(18, true), Math.abs(v.getInt32(22, true))];
  for (let i = 2; type === "jpg" && i + 9 < d.length && d[i] === 0xff; i += 2 + v.getUint16(i + 2)) {
    if (d[i + 1] >= 0xc0 && d[i + 1] <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(d[i + 1])) return [v.getUint16(i + 7), v.getUint16(i + 5)];
  }
  return null;
}

// Background picture of a cell: stretched over it, or centred at its own size
function readBack(pic, w, h, ctx) {
  const file = pic && ctx.bin(pic.id);
  if (!file || !w || !h) return undefined;
  const px = !pic.stretch && pixels(file);
  if (!px) return { ...file, w, h, x: 0, y: 0 };
  const fit = Math.min(1, w / (px[0] * 75), h / (px[1] * 75)), pw = px[0] * 75 * fit, ph = px[1] * 75 * fit;
  return { ...file, w: pw, h: ph, x: (w - pw) / 2, y: (h - ph) / 2 };
}

function readPic(pic, ctx, align) {
  const id = at(kid(pic, "hc:img"), "binaryItemIDRef");
  const file = ctx.bin(id);
  if (!file) return null;
  // hp:sz is the size on the page. curSz can be left from before the group it was in was scaled down, or 0
  const side = (a) => ["hp:sz", "hp:curSz", "hp:orgSz"].map((k) => n(kid(pic, k), a)).find(Boolean) || 0;
  const pos = kid(pic, "hp:pos"), floats = at(pos, "treatAsChar") === "0";
  const x = floats && at(pos, "horzAlign") === "LEFT" && /PARA|COLUMN/.test(at(pos, "horzRelTo")) ? n(pos, "horzOffset") | 0 : undefined;
  return { kind: "img", inline: !floats, align: floats ? at(pos, "horzAlign") : align, pics: [{ ...file, w: side("width"), h: side("height"), x, y: n(pos, "vertOffset") | 0, line: shapeLine(pic) }] };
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
    head, counts: {}, flat: { n: 0 }, outlineId: "1", events: [], autoFmt: undefined,
    bin: (id) => {
      const href = items.get(id) || Object.keys(z).find((k) => k.startsWith("BinData/" + id + "."));
      const data = href && (z[href] || z["Contents/" + href]);
      const type = MIME[(href || "").split(".").pop().toLowerCase()];
      return data && type ? { data, type } : null;
    },
  };
  const sections = Object.keys(z).filter((k) => /^Contents\/section\d+\.xml$/.test(k)).sort((a, b) => parseInt(a.slice(16)) - parseInt(b.slice(16)));
  const pages = [];
  for (const s of sections) {
    const sec = kid(parseXml(part(s)), "hs:sec");
    const find = (el, name) => (el.name === name ? el : kids(el).map((k) => find(k, name)).find(Boolean));
    const secPr = find(sec, "hp:secPr"), pagePr = find(sec, "hp:pagePr"), m = kid(pagePr, "hp:margin"), vis = kid(secPr, "hp:visibility");
    ctx.tabStep ||= n(secPr, "tabStopVal") || n(secPr, "tabStop") / 2;
    if (at(secPr, "outlineShapeIDRef")) ctx.outlineId = at(secPr, "outlineShapeIDRef");
    const page = pagePr ? {
      w: n(pagePr, "width"), h: n(pagePr, "height"), landscape: at(pagePr, "landscape") === "NARROWLY",
      top: n(m, "top"), bottom: n(m, "bottom"), left: n(m, "left"), right: n(m, "right"), header: n(m, "header"), footer: n(m, "footer"), gutter: n(m, "gutter"),
    } : pages.at(-1)?.page || { w: 59528, h: 84188, top: 5668, bottom: 4252, left: 8504, right: 8504, header: 4252, footer: 4252, gutter: 0 };
    ctx.events = [
      { on: "hide", header: at(vis, "hideFirstHeader") === "1", footer: at(vis, "hideFirstFooter") === "1", number: at(vis, "hideFirstPageNum") === "1" },
      { on: "newNum", num: n(kid(secPr, "hp:startNum"), "page") },
    ];
    pages.push(...readPages(sec, page, ctx));
  }
  // counted in the file: some of it is read twice
  const equations = Object.keys(z).filter((k) => /^Contents\/section\d+\.xml$/.test(k)).reduce((sum, k) => sum + strFromU8(z[k]).split(/<hp:equation[\s>]/).length - 1, 0);
  return { ...toSections(pages), tabStep: ctx.tabStep || 4000, flat: ctx.flat.n, columns: ctx.columns, equations };
}

// The paragraphs of a section, page by page as Hangul laid them out: a page starts at a page break
// or where the stored line positions go back up. clean: it starts with the start of a paragraph.
// Files without stored lines only have the page breaks.
function readPages(sec, page, ctx) {
  const pages = [];
  const [, h] = paper(page), bodyH = h - page.top - page.header - page.bottom - page.footer;
  const turn = (clean) => pages.push({ page, clean, first: !pages.length, blocks: [], events: [] });
  let last, cols = 1;
  for (const p of kids(sec, "hp:p")) {
    const blocks = readParas({ kids: [p] }, ctx);
    const lines = kids(kid(p, "hp:linesegarray"), "hp:lineseg").map((l) => ({ top: n(l, "vertpos"), bottom: n(l, "vertpos") + n(l, "vertsize") }));
    const col = kids(p, "hp:run").flatMap((r) => kids(r, "hp:ctrl")).map((c) => kid(c, "hp:colPr")).find(Boolean);
    if (col) { cols = n(col, "colCount"); ctx.columns = Math.max(ctx.columns || 1, cols); }
    if (!pages.length || at(p, "pageBreak") === "1") turn(true);
    // the next column goes back up too
    else if (cols < 2 && last && lines[0] && (lines[0].top < last.top || last.bottom > bodyH)) turn(lines[0].top <= (blocks[0]?.pp?.prev || 0));
    pages.at(-1).blocks.push(...blocks);
    pages.at(-1).events.push(...ctx.events);
    ctx.events = [];
    if (cols < 2) lines.forEach((l, i) => { if (i && l.top < lines[i - 1].top) turn(false); });
    if (lines.length) last = lines.at(-1);
  }
  return pages;
}

// Word hides or restarts the page number and changes headers only where a section starts, so start
// one at each page that needs it. A page that starts inside a paragraph cannot: what it changes
// comes into effect on the next page that can (late counts them).
function toSections(pages) {
  const sections = [];
  let hf = [], pageNum = null, dirty = false, num = 0, late = 0;
  for (const p of pages) {
    const hide = {};
    let here = false;
    for (const e of p.events) {
      if (e.on === "hide") for (const k of ["header", "footer", "number"]) hide[k] ||= e[k];
      else if (e.on === "newNum" && e.num) { num = e.num; here = true; }
      else if (e.on === "story") { hf = [...hf.filter((x) => x.kind !== e.kind || (e.page !== "BOTH" && x.page !== e.page)), e]; dirty = here = true; }
      else if (e.on === "pageNum" && JSON.stringify(e.pageNum) !== JSON.stringify(pageNum)) { pageNum = e.pageNum; dirty = here = true; }
    }
    for (const k of ["header", "footer"]) hide[k] &&= hf.some((x) => x.kind === k);
    hide.number &&= !!pageNum;
    const hides = hide.header || hide.footer || hide.number;
    if (p.first || (p.clean && (hides || dirty || num))) {
      if (p.blocks[0]) p.blocks[0].pageBreak = false; // the section break does it
      sections.push({ page: p.page, hide, hides, num, hf, pageNum, blocks: [] });
      dirty = false; num = 0;
    } else {
      if (hides || here) late++;
      if (num) num++;
    }
    sections.at(-1).blocks.push(...p.blocks);
  }
  return { sections, late };
}

// Width and height as printed: Hangul keeps the upright size for a landscape page
const paper = (p) => (p.landscape ? [Math.max(p.w, p.h), Math.min(p.w, p.h)] : [p.w, p.h]);

// ---------- model -> DOCX ----------
function markRun(m) {
  return m?.size ? { size: Math.round(m.size * 2), font: m.fontH || m.fontL ? { ascii: m.fontL || m.fontH, hAnsi: m.fontL || m.fontH, eastAsia: m.fontH || m.fontL } : undefined } : undefined;
}

function textRuns(r, ctx, maxW = Infinity) {
  if (r.pic) return [picture(r.pic, maxW).run];
  if (r.shape) {
    const parts = r.shape.parts.map((p) => {
      if (!p.blocks) return p;
      const body = children(p.blocks, ctx, Math.max(600, Math.round((p.w - p.inset[0] - p.inset[1]) * TW)));
      return { ...p, body: body.length && !(body.at(-1) instanceof Table) ? body : [...body, spacer()] };
    });
    return [new ShapeRun({ ...r.shape, parts })];
  }
  if (r.note) {
    const Ref = r.note.end ? EndnoteReferenceRun : FootnoteReferenceRun;
    return [new Ref({ children: children(r.note.blocks, { ...ctx, headings: [], hi: 0 }, ctx.bodyW) })];
  }
  const base = {
    superScript: r.sup || undefined, subScript: r.sub || undefined,
    bold: r.bold || undefined, italics: r.italic || undefined, strike: r.strike || undefined,
    underline: r.underline ? {} : undefined, color: r.color || "000000",
    size: r.size ? Math.round(r.size * 2) : undefined,
    scale: r.ratio && r.ratio !== 100 ? r.ratio : undefined,
    characterSpacing: r.spacing ? Math.round(((r.size || 10) * r.spacing) / 100 * 20) : undefined,
    font: r.fontH || r.fontL ? { ascii: r.fontL || r.fontH, hAnsi: r.fontL || r.fontH, eastAsia: r.fontH || r.fontL } : undefined,
  };
  if (r.field) return [new TextRun({ ...base, children: [r.field] })];
  // Hangul's spaces are wider than the font's, and lines would break elsewhere: they get the rest as letter spacing
  const wider = r.halfSpace ? Math.round(halfSpaceRest(r) * 20) : 0;
  const out = [];
  r.text.split("\n").forEach((line, i) => {
    (wider ? line.split(/( +)/).filter((s, k) => s || !k) : [line]).forEach((part, k) => {
      const children = [];
      part.split("\t").forEach((piece, j) => { if (j) children.push(new Tab()); if (piece) children.push(piece); });
      out.push(new TextRun({ ...base, characterSpacing: part[0] === " " && wider ? (base.characterSpacing || 0) + wider : base.characterSpacing, break: i && !k ? 1 : undefined, children }));
    });
  });
  return out;
}

const squash = (s) => (s || "").replace(/\\\$/g, "$").replace(/\s+/g, "");

// Tab stops, for paragraphs that hold a tab. Both programs measure from the left edge of the text
// area, not from the paragraph's indent. Hangul pulls a stop past the right edge back to it.
function tabStops(b, width) {
  const { tabs, left = 0, right = 0, intent = 0 } = b.pp;
  if (!tabs || !b.runs.some((r) => r.text?.includes("\t"))) return undefined;
  const edge = Math.round(width - right * TW), stops = new Map();
  for (const { pos, type, leader } of tabs.items) {
    const position = Math.round(pos * TW);
    stops.set(type === "LEFT" ? position : Math.min(position, edge), { type: TAB[type] || TabStopType.LEFT, leader: leader in LEADER ? LEADER[leader] : LeaderType.UNDERSCORE });
  }
  const auto = (position, type) => { if (!stops.has(position)) stops.set(position, { type }); };
  if (tabs.autoLeft && intent < 0) auto(Math.round((left - intent) * TW), TabStopType.LEFT);
  if (tabs.autoRight) auto(edge, TabStopType.RIGHT);
  return stops.size ? [...stops].sort((x, y) => x[0] - y[0]).map(([position, s]) => ({ position, ...s })) : undefined;
}

function paragraph(b, ctx, width) {
  const pp = b.pp;
  let level = pp.outline || 0;
  // Headings kordoc found in the source (by text, in order), so the DOCX reads back the same
  const text = squash(b.runs.map((r) => r.text).join(""));
  const hint = ctx.headings[ctx.hi];
  if (text && hint && hint.text === text) { level = hint.level; ctx.hi++; }
  const indent = {};
  // Word puts a tab stop at a hanging indent, Hangul only on request. A single line does not need the indent
  const single = pp.intent < 0 && !pp.tabs?.autoLeft && b.seg?.lines === 1 && b.runs.some((r) => r.text?.includes("\t"));
  if (single) indent.left = Math.round(pp.left * TW);
  else if (pp.intent < 0) { indent.left = Math.round((pp.left - pp.intent) * TW); indent.hanging = Math.round(-pp.intent * TW); }
  else { if (pp.left) indent.left = Math.round(pp.left * TW); if (pp.intent) indent.firstLine = Math.round(pp.intent * TW); }
  if (pp.right) indent.right = Math.round(pp.right * TW);
  if (b.thin) return new Paragraph({ alignment: ALIGN[pp.align], indent, ...THIN, pageBreakBefore: b.pageBreak || undefined, children: b.runs.flatMap((r) => textRuns(r, ctx)) });
  const spacing = { before: Math.round((pp.prev || 0) * TW), after: b.lastInCell ? 0 : Math.round((pp.next || 0) * TW) };
  // Hangul's percent spacing is a multiple of the largest font size on the line, the same pitch
  // whatever the font; Word's "auto" depends on font metrics, so use an exact pitch instead.
  const size = Math.max(...b.runs.map((r) => r.size || 0), b.runs.length ? 0 : b.mark.size || 0) || 10;
  // Hangul leaves out the gap below the last line of a cell; Word cannot, so a one-line
  // paragraph at the end of a cell gets just the line height (else rows grow and forms spill).
  const seg = b.seg?.height > 0 ? b.seg : null;
  const high = b.runs.filter((r) => r.pic || (r.shape && !r.shape.float));
  // lines without the picture or shape keep the pitch of the text, the one with it grows
  if (high.length && pp.lsType === "PERCENT") Object.assign(spacing, { line: Math.round(size * (pp.lsValue || 160) / 100 * 20), lineRule: LineRuleType.AT_LEAST });
  else if (high.length) { /* an exact line would cut it off */ }
  else if (seg && b.lastInCell && seg.lines === 1) Object.assign(spacing, { line: Math.round(seg.height * TW), lineRule: LineRuleType.EXACT });
  else if (seg && pp.lsType === "PERCENT") Object.assign(spacing, { line: Math.round((seg.height + seg.gap) * TW), lineRule: LineRuleType.EXACT });
  else if (pp.lsType === "PERCENT" && pp.lsValue) Object.assign(spacing, { line: Math.round(size * pp.lsValue / 100 * 20), lineRule: LineRuleType.EXACT });
  else if (pp.lsType === "FIXED" && pp.lsValue) Object.assign(spacing, { line: Math.round(pp.lsValue * TW), lineRule: LineRuleType.EXACT });
  else if (pp.lsType === "AT_LEAST" && pp.lsValue) Object.assign(spacing, { line: Math.round(pp.lsValue * TW), lineRule: LineRuleType.AT_LEAST });
  // Digits and quotation marks are wider in Word's fonts. Where the text all but fills the lines it has in Hangul,
  // the font's narrow spaces make up for that; wide ones would push it onto another line. In table cells they
  // made rows higher and full pages spill over, so cells keep the narrow ones
  const room = (width - ((pp.left || 0) + (pp.right || 0)) * TW) / TW;
  const need = textWidth(b) + high.reduce((sum, r) => sum + (r.pic || r.shape).w, 0), roomy = width === ctx.bodyW && need < ((seg?.lines ?? Math.ceil(need / room)) - 0.08) * room;
  return new Paragraph({
    alignment: ALIGN[pp.align], indent, spacing, tabStops: tabStops(b, width),
    heading: level ? HEADINGS[Math.min(6, level)] : undefined,
    pageBreakBefore: b.pageBreak || undefined,
    wordWrap: pp.anywhere || undefined, // writes w:wordWrap="0": Hangul text may break inside a word
    widowControl: pp.widow || undefined, keepNext: pp.keepNext || undefined, keepLines: pp.keepLines || undefined,
    run: markRun(b.mark),
    children: [...(b.back ? [b.back] : []), ...b.runs.flatMap((r) => textRuns(roomy ? r : { ...r, halfSpace: false }, ctx, width))],
  });
}

function table(t, ctx, maxW) {
  let widths = t.widths.map((x) => x * TW);
  const total = widths.reduce((a, b) => a + b, 0);
  if (maxW === ctx.bodyW) maxW += ctx.marginR / 2; // Hangul lets a table stick out into the margin a little
  if (total > maxW) widths = widths.map((x) => (x * maxW) / total);
  widths = widths.map(Math.round);
  const byRow = Array.from({ length: t.rows }, () => []);
  for (const c of t.cells) if (c.row < t.rows) byRow[c.row].push(c);
  // Rows whose cells Hangul laid out as one-line paragraphs keep Hangul's height exactly. With "at least", Word's slightly taller rows add up and full-page form tables
  // spill onto the next page. Rows with wrapped text, tables or pictures stay "at least" so
  // nothing gets clipped.
  const exact = byRow.map((cells) => cells.length > 0 && cells.every((c) => c.oneLine));
  // Word adds cell margins to the height it is given: the top one to an exact height, both and the
  // border to a minimum (measured). Hangul's height includes them.
  const height = (r) => {
    const side = (k) => Math.max(0, ...byRow[r].map((c) => (c.margin || t.margin)?.[k] || 0));
    return Math.max(20, Math.round(t.rowH[r] * TW) - side("top") - (exact[r] ? 0 : side("bottom") + 10));
  };
  // Word moves a row to the next page whole when its minimum height does not fit there. Leave the
  // height out where the contents fill the row anyway, so that it can break like in Hangul.
  const full = byRow.map((cells, r) => !exact[r] && cells.some((c) => c.rowSpan === 1 && filled(c.blocks, c.width) > t.rowH[r] * 0.85));
  const headers = t.repeatHeader ? byRow.findIndex((cells) => !cells.some((c) => c.header)) : 0;
  const rows = byRow.map((cells, r) => new TableRow({
    height: t.rowH[r] && !full[r] && t.rowH[r] * TW < ctx.bodyH ? { value: height(r), rule: exact[r] ? HeightRule.EXACT : HeightRule.ATLEAST } : undefined,
    tableHeader: r < headers || undefined,
    children: cells.sort((a, b) => a.col - b.col).map((c) => {
      const w = widths.slice(c.col, c.col + c.colSpan).reduce((a, b) => a + b, 0), pad = c.margin || t.margin;
      if (c.back) { // behind the text, measured from the cell
        const emu = (x) => Math.round(x * 127), px = (x) => Math.max(1, Math.round(x / 75));
        const back = new ImageRun({
          type: c.back.type, data: c.back.data, transformation: { width: px(c.back.w), height: px(c.back.h) },
          floating: {
            behindDocument: true, layoutInCell: true, allowOverlap: true,
            horizontalPosition: { relative: HorizontalPositionRelativeFrom.COLUMN, offset: emu(c.back.x - (c.margin || t.margin || { left: 0 }).left / TW) },
            verticalPosition: { relative: VerticalPositionRelativeFrom.PARAGRAPH, offset: emu(c.back.y) },
          },
        });
        // Word measures from the paragraph, so the picture needs one at the top of the cell
        const only = c.blocks.every((b) => b.kind === "p" && !b.runs.length) && c.blocks[0];
        if (only) { c.blocks = [{ ...only, back }]; c.vAlign = "TOP"; }
        else if (c.blocks[0]?.kind === "p") c.blocks[0].back = back;
      }
      const inner = children(c.blocks, ctx, c.whole ? w : Math.max(w - 200, 600), pad ? w - pad.left - pad.right : undefined);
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

// 75 HWPUNIT per px at 96 dpi; no wider than the column. w: in twips
function picture(p, maxW) {
  let w = p.w / 75 || 300, h = p.h / 75 || 200;
  if (w > maxW / 15) { h *= maxW / 15 / w; w = maxW / 15; }
  return { w: Math.round(w * 15), run: new ImageRun({
    type: p.type, data: p.data, transformation: { width: Math.round(w), height: Math.round(h) },
    outline: p.line && { type: "solidFill", solidFillType: "rgb", value: p.line.color, width: Math.max(3175, Math.round(p.line.width * 127)) },
  }) };
}

function image(b, ctx, maxW) {
  const runs = [], tabStops = [];
  let left = 0, end = 0; // of the first picture; of the picture before, in twips
  for (const p of b.pics) {
    const { w, run } = picture(p, maxW);
    const x = Math.max(0, Math.min(Math.round((p.x || 0) * TW), maxW - w));
    if (!runs.length) left = end = x;
    else if (x > end + 10) { tabStops.push({ type: TabStopType.LEFT, position: x }); runs.push(new TextRun({ children: [new Tab()] })); end = x; }
    runs.push(...(p.lead || []).flatMap((r) => textRuns(r, ctx)));
    runs.push(run);
    end += w;
  }
  return new Paragraph({ pageBreakBefore: b.pageBreak || undefined, spacing: { before: Math.round((b.before || 0) * TW), after: Math.round((b.after || 0) * TW) }, alignment: ALIGN[b.align], indent: left ? { left } : undefined, tabStops: tabStops.length ? tabStops : undefined, children: runs });
}

// Word needs a paragraph after a table at the end of a cell and between two tables;
// Hangul has none there, so make it 1 pt high instead of a full line.
const THIN = { spacing: { before: 0, after: 0, line: 20, lineRule: LineRuleType.EXACT }, run: { size: 2 } };
// The space goes below the 1pt line: Word drops it at the end of a page, as Hangul does
const spacer = (tw = 20, pageBreakBefore) => new Paragraph({ ...THIN, pageBreakBefore, spacing: { ...THIN.spacing, after: Math.max(0, tw - 20) } });

// lineW: width of the text lines, where maxW leaves room for objects
function children(blocks, ctx, maxW, lineW = maxW) {
  const out = [];
  let gap = 0; // below the last table
  for (const b of blocks) {
    const brk = b.kind === "tbl" && b.pageBreak;
    if (b.pageBreak) gap = 0; // the space stays on the page before
    const above = b.kind === "tbl" ? gap + Math.round((b.before || 0) * TW) : gap;
    // Word merges two tables that touch; keep a paragraph between them
    if (brk || above > 20 || (b.kind === "tbl" && out[out.length - 1] instanceof Table)) out.push(spacer(above, brk || undefined));
    gap = b.kind === "tbl" ? Math.round((b.after || 0) * TW) : 0;
    if (b.kind === "p") out.push(paragraph(b, ctx, lineW));
    else if (b.kind === "img") out.push(image(b, ctx, maxW));
    else out.push(table(b, ctx, maxW));
  }
  return out;
}

// Header and footer of a section. Hangul's "쪽 번호 매기기" becomes a line of its own.
// split: some section tells odd and even pages apart, which Word does for the whole document
function stories(src, ctx, split, later) {
  const { hf, hide, hides, pageNum } = src;
  const of = (kind, page) => hf.find((x) => x.kind === kind && x.page === page);
  const numberLine = (kind) => {
    if (!pageNum || pageNum.pos.includes("TOP") !== (kind === "header")) return [];
    const align = /LEFT/.test(pageNum.pos) ? "LEFT" : /RIGHT|OUTSIDE/.test(pageNum.pos) ? "RIGHT" : /INSIDE/.test(pageNum.pos) ? "LEFT" : "CENTER";
    const t = (text) => (pageNum.side ? [{ size: 10, text }] : []);
    return [{ kind: "p", mark: {}, pp: { align, left: 0, right: 0, intent: 0 }, runs: [...t(pageNum.side + " "), { size: 10, text: "", field: PAGE_FIELD.PAGE }, ...t(" " + pageNum.side)] }];
  };
  const make = (kind, page, isFirst) => {
    const story = isFirst && hide[kind] ? null : of(kind, page) || of(kind, "BOTH");
    const blocks = [...(story?.blocks || []), ...(isFirst && hide.number ? [] : numberLine(kind))];
    if (!blocks.length && !later) return undefined; // a later section would take over the one before
    const body = children(blocks, { ...ctx, headings: [], hi: 0 }, ctx.bodyW);
    if (!body.length || body.at(-1) instanceof Table) body.push(spacer());
    return new (kind === "header" ? Header : Footer)({ children: body });
  };
  const set = (kind) => ({ default: make(kind, "ODD"), even: split ? make(kind, "EVEN") : undefined, first: hides ? make(kind, "ODD", true) : undefined });
  return { headers: set("header"), footers: set("footer") };
}

/**
 * @param {Uint8Array} hwpx
 * @param {{ title?: string, headings?: {text: string, level: number}[] }} [opts]
 *   headings: kordoc's heading blocks of the source, so the DOCX gets the same heading levels
 * @returns {Promise<{ data: Uint8Array, warnings: string[] }>}
 */
export async function hwpxToDocx(hwpx, opts = {}) {
  const src = readHwpx(hwpx);
  const ctx = { headings: (opts.headings || []).map((h) => ({ text: squash(h.text), level: h.level })), hi: 0 };
  const tw = (x) => Math.round(x * TW);
  const warnings = src.late ? [`문단 중간에서 시작하는 쪽 ${src.late}곳은 쪽 번호·머리말 설정(숨김, 새 번호, 바뀐 내용)을 그 쪽에 바로 적용하지 못했습니다.`] : [];
  if (src.equations) warnings.unshift(`수식 ${src.equations}개는 아직 옮기지 못해 빠졌습니다. 받은 파일에 직접 넣어야 합니다.`);
  if (src.columns > 1) warnings.push(`${src.columns}단 배치는 아직 옮기지 못해 1단으로 바뀝니다. 글은 모두 남지만 쪽 나눔이 달라질 수 있습니다.`);
  if (src.flat) warnings.push(`도형 ${src.flat}개는 모양을 옮기지 못해 안의 글만 본문에 넣었습니다.`);
  // Hangul leaves the gap below a line and lets the one of the last line run off the page; Word puts most
  // of it above and needs all of it on the page. Move the body up by the usual gap so as many lines fit.
  const gaps = new Map();
  for (const { blocks } of src.sections) for (const b of blocks) if (b.kind === "p" && b.seg) gaps.set(b.seg.gap, (gaps.get(b.seg.gap) || 0) + b.seg.lines);
  const gap = Math.max(0, [...gaps].sort((a, b) => b[1] - a[1])[0]?.[0] || 0);
  const split = src.sections.some((s) => s.hf.some((x) => x.page !== "BOTH"));
  const section = (s, i) => {
    const { page } = s, [w, h] = paper(page);
    ctx.bodyW = tw(w - page.left - page.right);
    ctx.bodyH = tw(h - page.top - page.header - page.bottom - page.footer);
    ctx.marginR = tw(page.right);
    // Hangul may set a footer at the top of its area; Word measures from the footer's last line
    const foot = s.hf.find((x) => x.kind === "footer");
    const footH = foot?.vAlign === "TOP" ? foot.blocks.at(-1)?.seg?.bottom : 0;
    const footer = page.bottom + (footH ? Math.max(0, page.footer - footH) : 0);
    // A header that fills its area would push the body, moved up by the gap, down again. Hangul never lets it;
    // in Word a negative margin says so
    const up = Math.min(gap * 0.85, page.header), tall = Math.max(0, ...s.hf.filter((x) => x.kind === "header").map((x) => filled(x.blocks, w - page.left - page.right)));
    const top = (page.top + page.header - up) * (tall <= page.header && tall > page.header - up ? -1 : 1);
    const body = children(s.blocks, ctx, ctx.bodyW);
    if (body.at(-1) instanceof Table) body.push(spacer());
    return {
      ...stories(s, ctx, split, i > 0),
      properties: {
        titlePage: !!s.hides,
        page: {
          pageNumbers: { start: s.num || undefined, formatType: NUM_FMT[s.pageNum?.fmt || s.hf.find((x) => x.fmt)?.fmt] },
          // the library swaps the sides of a landscape page itself
          size: { width: tw(page.landscape ? h : w), height: tw(page.landscape ? w : h), orientation: page.landscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT },
          margin: { top: tw(top), bottom: tw(page.bottom + Math.max(0, page.footer - gap * 0.15)), left: tw(page.left), right: tw(page.right), header: tw(page.top), footer: tw(footer), gutter: tw(page.gutter) },
        },
      },
      children: body,
    };
  };
  const doc = new Document({
    title: opts.title || undefined,
    creator: "docbridge",
    evenAndOddHeaderAndFooters: split,
    defaultTabStop: tw(src.tabStep), // Word has it once for the document
    styles: { default: { document: { paragraph: { widowControl: false, autoSpaceLatinAndEastAsianText: false, autoSpaceEastAsianText: false }, run: { font: { ascii: "함초롬바탕", hAnsi: "함초롬바탕", eastAsia: "함초롬바탕" }, size: 20 } } } },
    sections: src.sections.map(section),
  });
  return { data: new Uint8Array(await Packer.toArrayBuffer(doc)), warnings };
}
