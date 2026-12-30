// Drawing objects of the HWPX model -> DrawingML runs for the docx library, which itself only writes
// plain rectangles. The XML is built by hand; pictures and paragraphs still go through the library.
import { XmlComponent, ImageRun } from "docx";

const EMU = 127; // per HWPUNIT
const emu = (x) => Math.round(x * EMU);
const el = (name, attrs, ...kids) => ({ [name]: [{ _attr: attrs }, ...kids.flat().filter(Boolean)] });
const NS = "http://schemas.openxmlformats.org/drawingml/2006/", WP = "http://schemas.microsoft.com/office/word/2010/";
// The names do not say what Hangul draws: DASH is dots, DOT short dashes (as with borders)
const DASH = { DASH: "sysDot", DOT: "dash", DASH_DOT: "dashDot", DASH_DOT_DOT: "lgDashDotDot", LONG_DASH: "lgDash", CIRCLE: "sysDot" };
const WRAP = { TOP_AND_BOTTOM: "wp:wrapTopAndBottom", SQUARE: "wp:wrapSquare", TIGHT: "wp:wrapSquare", THROUGH: "wp:wrapSquare" };
const H_REL = { PAPER: "page", PAGE: "margin" }, V_REL = { PAPER: "page", PAGE: "margin" };

// alpha: 0 opaque .. 255 clear
const color = (c, alpha) => el("a:srgbClr", { val: c }, alpha ? el("a:alpha", { val: Math.round((1 - alpha / 255) * 100000) }) : null);

function fillOf(f) {
  if (!f) return el("a:noFill", {});
  if (f.color) return el("a:solidFill", {}, color(f.color, f.alpha));
  return el("a:gradFill", { rotWithShape: 1 },
    el("a:gsLst", {}, f.stops.map((c, i) => el("a:gs", { pos: Math.round((i / (f.stops.length - 1)) * 100000) }, color(c, f.alpha)))),
    // Hangul: 0 runs from top to bottom, 90 from left to right
    el("a:lin", { ang: (((90 - f.angle) % 360 + 360) % 360) * 60000, scaled: 0 }));
}

function lineOf(l) {
  if (!l) return el("a:ln", {}, el("a:noFill", {}));
  return el("a:ln", { w: Math.max(emu(l.width), 3175), ...(l.double ? { cmpd: "dbl" } : {}) }, el("a:solidFill", {}, color(l.color)),
    DASH[l.style] ? el("a:prstDash", { val: DASH[l.style] }) : null,
    l.head ? el("a:headEnd", { type: "triangle" }) : null, l.tail ? el("a:tailEnd", { type: "triangle" }) : null);
}

function geometry(s) {
  if (!s.points) return el("a:prstGeom", { prst: s.geom }, el("a:avLst", {}));
  const open = String(s.points[0]) !== String(s.points.at(-1)); // a line with corners
  const pt = ([x, y]) => el("a:pt", { x: emu(x), y: emu(y) });
  return el("a:custGeom", {}, ...["avLst", "gdLst", "ahLst", "cxnLst"].map((k) => el("a:" + k, {})), el("a:rect", { l: 0, t: 0, r: "r", b: "b" }),
    el("a:pathLst", {}, el("a:path", { w: emu(s.pointsW), h: emu(s.pointsH), ...(open ? { fill: "none" } : {}) }, el("a:moveTo", {}, pt(s.points[0])), s.points.slice(1).map((p) => el("a:lnTo", {}, pt(p))), open ? null : el("a:close", {}))));
}

const xfrm = (s, name = "a:xfrm") => el(name, { ...(s.rot ? { rot: Math.round(s.rot * 60000) } : {}), ...(s.flipH ? { flipH: 1 } : {}), ...(s.flipV ? { flipV: 1 } : {}) },
  el("a:off", { x: emu(s.x), y: emu(s.y) }), el("a:ext", { cx: emu(s.w), cy: emu(s.h) }));

let ids = 5000;

function picture(s, context) {
  const run = new ImageRun({ type: s.pic.type, data: s.pic.data, transformation: { width: Math.max(1, Math.round(s.w / 75)), height: Math.max(1, Math.round(s.h / 75)) } }).prepForXml(context);
  const pic = (function find(o) {
    if (Array.isArray(o)) { for (const x of o) { const r = find(x); if (r) return r; } return null; }
    if (!o || typeof o !== "object") return null;
    return o["pic:pic"] ? o : find(Object.values(o));
  })(run);
  const props = pic["pic:pic"].find((x) => x["pic:spPr"])["pic:spPr"];
  props[props.findIndex((x) => x["a:xfrm"])] = xfrm(s);
  if (s.line) props.push(lineOf(s.line));
  return pic;
}

function leaf(s, context, grouped) {
  if (s.pic) return picture(s, context);
  const [l, r, t, b] = (s.inset || [0, 0, 0, 0]).map(emu);
  return el("wps:wsp", {},
    grouped ? el("wps:cNvPr", { id: ++ids, name: "도형 " + ids }) : null,
    s.body ? el("wps:cNvSpPr", { txBox: 1 }) : el("wps:cNvSpPr", {}),
    el("wps:spPr", {}, xfrm(s), geometry(s), fillOf(s.fill), lineOf(s.line)),
    s.body ? el("wps:txbx", {}, el("w:txbxContent", {}, s.body.map((x) => x.prepForXml(context)))) : null,
    el("wps:bodyPr", { rot: 0, vert: "horz", wrap: "square", lIns: l, tIns: t, rIns: r, bIns: b, anchor: { CENTER: "ctr", BOTTOM: "b" }[s.vAlign] || "t" }, el("a:noAutofit", {})));
}

function graphic(d, context) {
  const one = !d.group && d.parts[0];
  const uri = !one ? WP + "wordprocessingGroup" : one.pic ? NS + "picture" : WP + "wordprocessingShape";
  const size = { x: 0, y: 0, w: d.w, h: d.h };
  const body = one ? leaf({ ...one, x: 0, y: 0 }, context) : el("wpg:wgp", {}, el("wpg:cNvGrpSpPr", {}),
    el("wpg:grpSpPr", {}, el("a:xfrm", {}, el("a:off", { x: 0, y: 0 }), el("a:ext", { cx: emu(size.w), cy: emu(size.h) }), el("a:chOff", { x: 0, y: 0 }), el("a:chExt", { cx: emu(size.w), cy: emu(size.h) }))),
    d.parts.map((p) => leaf(p, context, true)));
  return el("a:graphic", { "xmlns:a": NS + "main" }, el("a:graphicData", { uri }, body));
}

/**
 * A run that holds one drawing.
 * d: { w, h, group, parts: [{ x, y, w, h, rot, flipH, flipV, geom | points | pic, fill, line, inset, vAlign, body }],
 *      float: null (in the line) | { wrap, h: { rel, align, off }, v: { rel, align, off }, dist: [l, r, t, b], z } }
 */
export class ShapeRun extends XmlComponent {
  constructor(d) { super("w:r"); this.drawing = d; }
  prepForXml(context) {
    const d = this.drawing, f = d.float;
    const [l, r, t, b] = (f?.dist || [0, 0, 0, 0]).map(emu);
    const dist = { distT: t, distB: b, distL: l, distR: r };
    const extent = el("wp:extent", { cx: emu(d.w), cy: emu(d.h) });
    const doc = [el("wp:docPr", { id: ++ids, name: "도형 " + ids }), el("wp:cNvGraphicFramePr", {}), graphic(d, context)];
    const effect = el("wp:effectExtent", { l: 0, t: 0, r: 0, b: 0 });
    if (!f) return el("w:r", {}, el("w:drawing", {}, el("wp:inline", dist, extent, effect, ...doc)));
    const pos = (p) => (p.align ? { "wp:align": [p.align] } : { "wp:posOffset": [emu(p.off)] });
    return el("w:r", {}, el("w:drawing", {}, el("wp:anchor",
      { ...dist, simplePos: 0, relativeHeight: Math.max(0, f.z) + 1, behindDoc: f.wrap === "BEHIND_TEXT" ? 1 : 0, locked: 0, layoutInCell: 1, allowOverlap: 1 },
      el("wp:simplePos", { x: 0, y: 0 }),
      el("wp:positionH", { relativeFrom: H_REL[f.h.rel] || "column" }, pos(f.h)),
      el("wp:positionV", { relativeFrom: V_REL[f.v.rel] || "paragraph" }, pos(f.v)),
      extent, effect,
      WRAP[f.wrap] ? el(WRAP[f.wrap], WRAP[f.wrap] === "wp:wrapSquare" ? { wrapText: "bothSides" } : {}) : el("wp:wrapNone", {}),
      ...doc)));
  }
}
