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
// alignment, nested tables) and page size/orientation/margins.
// Not yet: images and text boxes (counted, reported as a warning), cell shading,
// borders other than a single solid line, headers/footers, footnotes.

import { unzipSync, zipSync, strFromU8, strToU8 } from "fflate";
import { markdownToHwpx } from "kordoc";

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
    strike: on(kid(rPr, "w:strike")) ?? on(kid(rPr, "w:dstrike")),
    size: num(kid(rPr, "w:sz"), "w:val") && num(kid(rPr, "w:sz"), "w:val") / 2, // pt
    fontH: f && (f.attrs["w:eastAsia"] || theme[f.attrs["w:eastAsiaTheme"]] || f.attrs["w:ascii"] || theme[f.attrs["w:asciiTheme"]]),
    fontL: f && (f.attrs["w:ascii"] || theme[f.attrs["w:asciiTheme"]] || f.attrs["w:hAnsi"] || theme[f.attrs["w:hAnsiTheme"]]),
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
    first: hanging != null ? -hanging : num(ind, "w:firstLine"),
    before: num(sp, "w:before"),
    after: num(sp, "w:after"),
    line: num(sp, "w:line"),
    lineRule: sp?.attrs["w:lineRule"],
    outline: num(kid(pPr, "w:outlineLvl"), "w:val"),
    numId: val(kid(np, "w:numId")),
    ilvl: num(kid(np, "w:ilvl"), "w:val"),
    pageBreak: on(kid(pPr, "w:pageBreakBefore")),
  });
}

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
  scan(parseXml(xml));
  return t;
}

function readStyles(xml, theme) {
  const styles = new Map();
  const out = { styles, defaults: { p: {}, r: {} }, defaultP: undefined };
  if (!xml) return out;
  const root = kid(parseXml(xml), "w:styles");
  const dd = kid(root, "w:docDefaults");
  out.defaults.r = runProps(kid(kid(dd, "w:rPrDefault"), "w:rPr"), theme);
  out.defaults.p = paraProps(kid(kid(dd, "w:pPrDefault"), "w:pPr"));
  for (const s of kids(root, "w:style")) {
    const id = s.attrs["w:styleId"];
    styles.set(id, {
      type: s.attrs["w:type"], name: val(kid(s, "w:name")) || id, basedOn: val(kid(s, "w:basedOn")),
      p: paraProps(kid(s, "w:pPr")), r: runProps(kid(s, "w:rPr"), theme),
    });
    if (s.attrs["w:default"] === "1" && s.attrs["w:type"] === "paragraph") out.defaultP = id;
  }
  return out;
}

// Merge a style with everything it is based on (base first)
function resolveStyle(styles, id, seen = new Set()) {
  const s = styles.get(id);
  if (!s || seen.has(id)) return { p: {}, r: {}, names: [] };
  seen.add(id);
  const base = resolveStyle(styles, s.basedOn, seen);
  return { p: { ...base.p, ...s.p }, r: { ...base.r, ...s.r }, names: [...base.names, s.name, id] };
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

const SKIP_IN_RUN = new Set(["w:drawing", "w:pict", "w:object", "mc:AlternateContent"]);

function collectRuns(el, ctx, baseR, out, para) {
  for (const k of kids(el)) {
    switch (k.name) {
      case "w:r": {
        const direct = runProps(kid(k, "w:rPr"), ctx.theme);
        const rs = direct.rStyle ? resolveStyle(ctx.styles.styles, direct.rStyle).r : {};
        const props = { ...baseR, ...rs, ...direct };
        delete props.rStyle;
        for (const c of kids(k)) {
          if (c.name === "w:t") push(out, props, c.kids.filter((x) => typeof x === "string").join(""));
          else if (c.name === "w:tab" || c.name === "w:ptab") push(out, props, "\t");
          else if (c.name === "w:br" || c.name === "w:cr") {
            if (c.attrs["w:type"] === "page" && !out.some((r) => r.text)) para.pageBreak = true;
            else if (c.attrs["w:type"] !== "page") push(out, props, "\n");
          } else if (c.name === "w:noBreakHyphen") push(out, props, "-");
          else if (SKIP_IN_RUN.has(c.name)) ctx.images++;
        }
        break;
      }
      case "w:hyperlink": case "w:ins": case "w:smartTag": case "w:fldSimple": case "w:customXml": case "w:moveTo":
        collectRuns(k, ctx, baseR, out, para); break;
      case "w:sdt": collectRuns(kid(k, "w:sdtContent"), ctx, baseR, out, para); break;
      case "mc:AlternateContent": ctx.images++; break;
    }
  }
}
const same = (a, b) => ["bold", "italic", "underline", "strike", "size", "fontH", "fontL", "color"].every((k) => a[k] === b[k]);
function push(out, props, text) {
  if (!text) return;
  const last = out[out.length - 1];
  if (last && same(last.props, props)) last.text += text;
  else out.push({ props, text });
}

function readPara(p, ctx) {
  const pPr = kid(p, "w:pPr");
  const st = resolveStyle(ctx.styles.styles, val(kid(pPr, "w:pStyle")) || ctx.styles.defaultP);
  const direct = paraProps(pPr);
  let pp = { ...ctx.styles.defaults.p, ...st.p, ...direct };
  let marker = null;
  if (pp.numId && pp.numId !== "0") {
    marker = listMarker(ctx, pp.numId, pp.ilvl ?? 0);
    if (marker) pp = { ...ctx.styles.defaults.p, ...st.p, ...marker.p, ...direct };
  }
  const baseR = { ...ctx.styles.defaults.r, ...st.r };
  const para = { kind: "p", pp, runs: [], heading: headingLevel(st.names, pp.outline), pageBreak: !!pp.pageBreak };
  collectRuns(p, ctx, baseR, para.runs, para);
  if (marker?.text) para.runs.unshift({ props: para.runs[0]?.props || baseR, text: marker.text, marker: true });
  para.empty = { props: baseR };
  return para;
}

function readTable(tbl, ctx) {
  const grid = kids(kid(tbl, "w:tblGrid"), "w:gridCol").map((g) => num(g, "w:w") || 0);
  const rows = [];
  for (const tr of kids(tbl, "w:tr")) {
    const trPr = kid(tr, "w:trPr");
    const row = { height: num(kid(trPr, "w:trHeight"), "w:val"), header: !!on(kid(trPr, "w:tblHeader")), cells: [] };
    let col = num(kid(trPr, "w:gridBefore"), "w:val") || 0;
    for (const tc of kids(tr, "w:tc")) {
      const tcPr = kid(tc, "w:tcPr");
      const span = num(kid(tcPr, "w:gridSpan"), "w:val") || 1;
      const vm = kid(tcPr, "w:vMerge");
      row.cells.push({
        col, colSpan: span, rowSpan: 1, width: num(kid(tcPr, "w:tcW"), "w:w"),
        merge: vm ? (val(vm) === "restart" ? "restart" : "cont") : null,
        vAlign: { center: "CENTER", bottom: "BOTTOM" }[val(kid(tcPr, "w:vAlign"))] || "TOP",
        blocks: readBody(tc, ctx),
      });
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
        if (a) { a.rowSpan = r - u + 1; return false; }
      }
      return true;
    });
  });
  const cols = Math.max(grid.length, ...rows.map((r) => r.cells.reduce((m, c) => Math.max(m, c.col + c.colSpan), 0)));
  return { kind: "tbl", grid, cols, rows };
}

function readBody(el, ctx) {
  const out = [];
  for (const k of kids(el)) {
    if (k.name === "w:p") out.push(readPara(k, ctx));
    else if (k.name === "w:tbl") out.push(readTable(k, ctx));
    else if (k.name === "w:sdt") out.push(...readBody(kid(k, "w:sdtContent"), ctx));
    else if (k.name === "w:customXml") out.push(...readBody(k, ctx));
  }
  return out;
}

export function readDocx(bytes) {
  const z = unzipSync(bytes);
  const part = (n) => (z[n] ? strFromU8(z[n]) : null);
  const theme = readTheme(part("word/theme/theme1.xml"));
  const ctx = {
    theme, styles: readStyles(part("word/styles.xml"), theme), numbering: readNumbering(part("word/numbering.xml")),
    counters: {}, images: 0,
  };
  const body = kid(kid(parseXml(part("word/document.xml")), "w:document"), "w:body");
  if (!body) throw new Error("DOCX 본문(word/document.xml)을 찾을 수 없습니다");
  const sect = kid(body, "w:sectPr");
  const sz = kid(sect, "w:pgSz"), mar = kid(sect, "w:pgMar");
  const page = {
    w: num(sz, "w:w") ?? 11906, h: num(sz, "w:h") ?? 16838, landscape: sz?.attrs["w:orient"] === "landscape",
    top: num(mar, "w:top") ?? 1440, bottom: num(mar, "w:bottom") ?? 1440, left: num(mar, "w:left") ?? 1440, right: num(mar, "w:right") ?? 1440,
    header: num(mar, "w:header") ?? 720, footer: num(mar, "w:footer") ?? 720, gutter: num(mar, "w:gutter") ?? 0,
  };
  return { page, blocks: readBody(body, ctx), images: ctx.images };
}

// ---------- HWPX writing ----------
const HU = 5; // HWPUNIT per twip (1 pt = 20 twips = 100 HWPUNIT)
const esc = (s) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const LANGS = ["HANGUL", "LATIN", "HANJA", "JAPANESE", "OTHER", "SYMBOL", "USER"];
const ALL7 = (v) => `hangul="${v}" latin="${v}" hanja="${v}" japanese="${v}" other="${v}" symbol="${v}" user="${v}"`;

class Header {
  constructor(xml) {
    this.xml = xml;
    this.fonts = [...xml.matchAll(/<hh:fontface lang="HANGUL"[\s\S]*?<\/hh:fontface>/g)][0][0]
      .match(/face="[^"]*"/g).map((f) => f.slice(6, -1));
    this.baseFonts = this.fonts.length;
    this.chars = new Map(); this.charNext = this.count("charProperties");
    this.paras = new Map(); this.paraNext = this.count("paraProperties");
  }
  count(tag) { return +new RegExp(`<hh:${tag} itemCnt="(\\d+)"`).exec(this.xml)[1]; }
  font(name) {
    if (!name) return 0;
    let i = this.fonts.indexOf(name);
    if (i < 0) { i = this.fonts.length; this.fonts.push(name); }
    return i;
  }
  char(r) {
    const h = this.font(r.fontH || r.fontL), l = this.font(r.fontL || r.fontH);
    const size = Math.round((r.size || 10) * 100);
    const key = [h, l, size, r.color, !!r.bold, !!r.italic, !!r.underline, !!r.strike].join("|");
    if (!this.chars.has(key)) {
      const id = this.charNext++;
      this.chars.set(key, `<hh:charPr id="${id}" height="${size}" textColor="${r.color || "#000000"}" shadeColor="none" useFontSpace="0" useKerning="0" symMark="NONE" borderFillIDRef="1">`
        + `<hh:fontRef hangul="${h}" latin="${l}" hanja="${h}" japanese="${h}" other="${l}" symbol="${l}" user="${l}"/>`
        + `<hh:ratio ${ALL7(100)}/><hh:spacing ${ALL7(0)}/><hh:relSz ${ALL7(100)}/><hh:offset ${ALL7(0)}/>`
        + (r.italic ? "<hh:italic/>" : "") + (r.bold ? "<hh:bold/>" : "")
        + (r.underline ? '<hh:underline type="BOTTOM" shape="SOLID" color="#000000"/>' : "")
        + (r.strike ? '<hh:strikeout shape="SOLID" color="#000000"/>' : "")
        + "</hh:charPr>");
    }
    return /id="(\d+)"/.exec(this.chars.get(key))[1];
  }
  para(pp, heading) {
    const left = (pp.left || 0) * HU, right = (pp.right || 0) * HU, first = (pp.first || 0) * HU;
    // HWPX indents a hanging first line by moving the left edge; Word keeps the left edge
    const m = { intent: first, left: first < 0 ? left + first : left, right, prev: (pp.before || 0) * HU, next: (pp.after || 0) * HU };
    // ponytail: Word "single" (240) is mapped to Hangul's default 160 %, linear in between;
    // measure against Hangul renders if line heights look off.
    let ls = { type: "PERCENT", value: 160 };
    if (pp.line && (!pp.lineRule || pp.lineRule === "auto")) ls = { type: "PERCENT", value: Math.round((pp.line / 240) * 160) };
    else if (pp.line && pp.lineRule === "exact") ls = { type: "FIXED", value: pp.line * HU };
    else if (pp.line && pp.lineRule === "atLeast") ls = { type: "AT_LEAST", value: pp.line * HU };
    const align = pp.align || "LEFT";
    const key = [align, heading, m.intent, m.left, m.right, m.prev, m.next, ls.type, ls.value].join("|");
    if (!this.paras.has(key)) {
      const id = this.paraNext++;
      const hm = (t, v) => `<hc:${t} value="${Math.round(v)}" unit="HWPUNIT"/>`;
      this.paras.set(key, `<hh:paraPr id="${id}" tabPrIDRef="0" condense="0" fontLineHeight="0" snapToGrid="0" suppressLineNumbers="0" checked="0" textDir="AUTO">`
        + `<hh:align horizontal="${align}" vertical="BASELINE"/>`
        + (heading ? `<hh:heading type="OUTLINE" idRef="0" level="${heading - 1}"/>` : '<hh:heading type="NONE" idRef="0" level="0"/>')
        + '<hh:breakSetting breakLatinWord="KEEP_WORD" breakNonLatinWord="BREAK_WORD" widowOrphan="0" keepWithNext="0" keepLines="0" pageBreakBefore="0" lineWrap="BREAK"/>'
        + '<hh:autoSpacing eAsianEng="0" eAsianNum="0"/>'
        + `<hh:margin>${hm("intent", m.intent)}${hm("left", m.left)}${hm("right", m.right)}${hm("prev", m.prev)}${hm("next", m.next)}</hh:margin>`
        + `<hh:lineSpacing type="${ls.type}" value="${Math.round(ls.value)}" unit="HWPUNIT"/>`
        + '<hh:border borderFillIDRef="1" offsetLeft="0" offsetRight="0" offsetTop="0" offsetBottom="0" connect="0" ignoreMargin="0"/>'
        + "</hh:paraPr>");
    }
    return /id="(\d+)"/.exec(this.paras.get(key))[1];
  }
  toString() {
    let x = this.xml;
    const add = (tag, items, next) => {
      x = x.replace(new RegExp(`<hh:${tag} itemCnt="\\d+">`), `<hh:${tag} itemCnt="${next}">`)
        .replace(`</hh:${tag}>`, [...items.values()].join("") + `</hh:${tag}>`);
    };
    add("charProperties", this.chars, this.charNext);
    add("paraProperties", this.paras, this.paraNext);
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

function writeRuns(para, head) {
  const runs = para.runs.length ? para.runs : [{ props: para.empty.props, text: "" }];
  return runs.map((r) => {
    const t = esc(r.text).replace(/\t/g, "<hp:tab/>").replace(/\n/g, "<hp:lineBreak/>");
    return `<hp:run charPrIDRef="${head.char(r.props)}"><hp:t>${t}</hp:t></hp:run>`;
  }).join("");
}

function writeBlocks(blocks, head, w, first = "") {
  let out = "";
  for (const b of blocks) {
    if (b.kind === "p") {
      const runs = writeRuns(b, head);
      out += `<hp:p paraPrIDRef="${head.para(b.pp, b.heading)}" styleIDRef="0"${b.pageBreak ? ' pageBreak="1"' : ""}>`
        + (first ? runs.replace(/^<hp:run charPrIDRef="(\d+)">/, `<hp:run charPrIDRef="$1">${first}`) : runs) + "</hp:p>";
    } else {
      out += `<hp:p paraPrIDRef="${head.para({}, 0)}" styleIDRef="0"><hp:run charPrIDRef="${head.char({})}">${first}${writeTable(b, head, w)}</hp:run></hp:p>`;
    }
    first = "";
  }
  return out;
}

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
  const rowH = t.rows.map((r) => Math.max((r.height || 0) * HU, 1000));
  const height = rowH.reduce((a, b) => a + b, 0);
  const rows = t.rows.map((row, r) => "<hp:tr>" + row.cells.map((c) => {
    const cw = span(c);
    const body = writeBlocks(c.blocks.length ? c.blocks : [{ kind: "p", pp: {}, runs: [], empty: { props: {} } }], head, Math.max(cw - 282, 1000));
    return `<hp:tc name="" header="${row.header ? 1 : 0}" hasMargin="0" protect="0" editable="1" dirty="0" borderFillIDRef="2">`
      + `<hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="${c.vAlign}" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">${body}</hp:subList>`
      + `<hp:cellAddr colAddr="${c.col}" rowAddr="${r}"/><hp:cellSpan colSpan="${c.colSpan}" rowSpan="${c.rowSpan}"/>`
      + `<hp:cellSz width="${cw}" height="${rowH.slice(r, r + c.rowSpan).reduce((a, b) => a + b, 0)}"/>`
      + '<hp:cellMargin left="141" right="141" top="141" bottom="141"/></hp:tc>';
  }).join("") + "</hp:tr>").join("");
  return `<hp:tbl id="${++tableId}" zOrder="0" numberingType="TABLE" textWrap="TOP_AND_BOTTOM" textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" pageBreak="CELL" repeatHeader="${t.rows[0]?.header ? 1 : 0}" rowCnt="${t.rows.length}" colCnt="${t.cols}" cellSpacing="0" borderFillIDRef="2" noShading="0">`
    + `<hp:sz width="${width}" widthRelTo="ABSOLUTE" height="${height}" heightRelTo="ABSOLUTE" protect="0"/>`
    + '<hp:pos treatAsChar="0" affectLSpacing="0" flowWithText="1" allowOverlap="0" holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="COLUMN" vertAlign="TOP" horzAlign="LEFT" vertOffset="0" horzOffset="0"/>'
    + '<hp:outMargin left="0" right="0" top="0" bottom="0"/><hp:inMargin left="510" right="510" top="141" bottom="141"/>'
    + rows + "</hp:tbl>";
}

function plainText(blocks) {
  return blocks.map((b) => (b.kind === "p" ? b.runs.map((r) => r.text).join("")
    : b.rows.map((r) => r.cells.map((c) => plainText(c.blocks)).join("\t")).join("\n"))).join("\n");
}

export async function docxToHwpx(bytes) {
  const doc = readDocx(bytes);
  const z = unzipSync(new Uint8Array(await markdownToHwpx("x")));
  const head = new Header(strFromU8(z["Contents/header.xml"]));
  const sec = strFromU8(z["Contents/section0.xml"]);

  const p = doc.page;
  const [pw, ph] = p.landscape ? [Math.min(p.w, p.h), Math.max(p.w, p.h)] : [p.w, p.h];
  const secPr = /<hp:secPr[\s\S]*?<\/hp:secPr>(?:<hp:ctrl>[\s\S]*?<\/hp:ctrl>)?/.exec(sec)[0]
    .replace(/<hp:pagePr [^>]*>/, `<hp:pagePr landscape="${p.landscape ? "NARROWLY" : "WIDELY"}" width="${pw * HU}" height="${ph * HU}" gutterType="LEFT_ONLY">`)
    .replace(/<hp:margin [^>]*\/>/, `<hp:margin header="${p.header * HU}" footer="${p.footer * HU}" gutter="${p.gutter * HU}" left="${p.left * HU}" right="${p.right * HU}" top="${p.top * HU}" bottom="${p.bottom * HU}"/>`);
  const blocks = doc.blocks.length ? doc.blocks : [{ kind: "p", pp: {}, runs: [], empty: { props: {} } }];
  const bodyW = (p.w - p.left - p.right) * HU;
  const body = writeBlocks(blocks, head, bodyW, secPr);
  const section = sec.replace(/(<hs:sec[^>]*>)[\s\S]*(<\/hs:sec>)/, (_, a, b) => `${a}${body}${b}`);

  z["Contents/header.xml"] = strToU8(head.toString());
  z["Contents/section0.xml"] = strToU8(section);
  if (z["Preview/PrvText.txt"]) z["Preview/PrvText.txt"] = strToU8(plainText(doc.blocks).slice(0, 1024));
  const files = {};
  for (const [name, data] of Object.entries(z)) if (!name.endsWith("/")) files[name] = name === "mimetype" ? [data, { level: 0 }] : data;
  const warnings = doc.images ? [`그림·글상자 ${doc.images}개는 아직 HWPX로 옮기지 않습니다.`] : [];
  return { data: zipSync(files), warnings };
}

// ---------- run-level formatting for kordoc's DOCX blocks ----------
// kordoc's DOCX reader marks a whole paragraph bold if any run is bold. Re-read
// the runs here and fix the blocks in place: uniform formatting goes to
// block.style, mixed formatting to block.spans (as kordoc's HWPX reader does,
// so the compare view lines the two up). Blocks are matched by text, in order.
const FLAGS = ["bold", "italic", "underline", "strike"];
const squash = (s) => (s || "").replace(/\\\$/g, "$").replace(/\s+/g, "");

export function applyDocxRuns(bytes, blocks) {
  const paras = readDocx(bytes).blocks.filter((b) => b.kind === "p");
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
