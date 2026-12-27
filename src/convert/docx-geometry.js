// Outlines of DrawingML shapes as points, for the polygons of HWPX. Units are those of w and h.

const CURVE = 24; // straight pieces per curve
const bezier = (p, at = [0, 1]) => Array.from({ length: CURVE }, (_, i) => {
  const t = at[0] + ((at[1] - at[0]) * (i + 1)) / CURVE, n = p.length - 1, c = n === 3 ? [1, 3, 3, 1] : [1, 2, 1];
  return [0, 1].map((k) => p.reduce((sum, q, j) => sum + c[j] * (1 - t) ** (n - j) * t ** j * q[k], 0));
});
export const ellipsePoints = (w, h) => Array.from({ length: 48 }, (_, i) => [w / 2 * (1 + Math.cos(i * Math.PI / 24)), h / 2 * (1 + Math.sin(i * Math.PI / 24))]);

// Points around the middle by angle, as in regular stars and polygons; rx and ry are radii per point
const around = (n, cx, cy, rx, ry) => Array.from({ length: n }, (_, i) => { const a = -Math.PI / 2 + (2 * Math.PI * i) / n; return [cx + rx(i) * Math.cos(a), cy + ry(i) * Math.sin(a)]; });
const arrow = (w, h, a) => { const x = w - Math.min(w, h) * a(2, 0.5), y = h * (1 - a(1, 0.5)) / 2; return [[0, y], [x, y], [x, 0], [w, h / 2], [x, h], [x, h - y], [0, h - y]]; };
const arrow2 = (w, h, a) => { const x = Math.min(w, h) * a(2, 0.5), y = h * (1 - a(1, 0.5)) / 2; return [[0, h / 2], [x, 0], [x, y], [w - x, y], [w - x, 0], [w, h / 2], [w - x, h], [w - x, h - y], [x, h - y], [x, h]]; };
const turned = (f) => (w, h, a) => f(h, w, a).map(([x, y]) => [y, x]);
const mirrorX = (f) => (w, h, a) => f(w, h, a).map(([x, y]) => [w - x, y]);

const CLOSED = { // a(i, d): the i-th adjustment as a share, or its default
  triangle: (w, h, a) => [[w * a(1, 0.5), 0], [w, h], [0, h]],
  rtTriangle: (w, h) => [[0, 0], [w, h], [0, h]],
  diamond: (w, h) => [[w / 2, 0], [w, h / 2], [w / 2, h], [0, h / 2]],
  parallelogram: (w, h, a) => { const x = Math.min(w, h) * a(1, 0.25); return [[x, 0], [w, 0], [w - x, h], [0, h]]; },
  trapezoid: (w, h, a) => { const x = Math.min(w, h) * a(1, 0.25); return [[x, 0], [w - x, 0], [w, h], [0, h]]; },
  homePlate: (w, h, a) => { const x = w - Math.min(w, h) * a(1, 0.5); return [[0, 0], [x, 0], [w, h / 2], [x, h], [0, h]]; },
  chevron: (w, h, a) => { const x = Math.min(w, h) * a(1, 0.5); return [[0, 0], [w - x, 0], [w, h / 2], [w - x, h], [0, h], [x, h / 2]]; },
  hexagon: (w, h, a) => { const x = Math.min(w, h) * a(1, 0.25); return [[x, 0], [w - x, 0], [w, h / 2], [w - x, h], [x, h], [0, h / 2]]; },
  octagon: (w, h, a) => { const x = Math.min(w, h) * a(1, 0.29289); return [[x, 0], [w - x, 0], [w, x], [w, h - x], [w - x, h], [x, h], [0, h - x], [0, x]]; },
  plus: (w, h, a) => { const x = Math.min(w, h) * a(1, 0.25); return [[x, 0], [w - x, 0], [w - x, x], [w, x], [w, h - x], [w - x, h - x], [w - x, h], [x, h], [x, h - x], [0, h - x], [0, x], [x, x]]; },
  pentagon: (w, h) => around(5, w / 2, h * 0.552785, () => w * 0.52573, () => h * 0.552785),
  star4: (w, h, a) => { const r = (i) => (i % 2 ? a(1, 0.125) : 0.5); return around(8, w / 2, h / 2, (i) => w * r(i), (i) => h * r(i)); },
  star5: (w, h, a) => { const r = (i) => (i % 2 ? a(1, 0.19098) * 2 : 1); return around(10, w / 2, h * 0.552785, (i) => w * 0.52573 * r(i), (i) => h * 0.552785 * r(i)); },
  rightArrow: arrow, leftArrow: mirrorX(arrow), downArrow: turned(arrow), upArrow: turned(mirrorX(arrow)), leftRightArrow: arrow2, upDownArrow: turned(arrow2),
};
Object.assign(CLOSED, { flowChartDecision: CLOSED.diamond, flowChartPreparation: (w, h) => CLOSED.hexagon(w, h, () => w / 5 / Math.min(w, h)), flowChartInputOutput: (w, h) => [[w / 5, 0], [w, 0], [w * 0.8, h], [0, h]], flowChartMerge: (w, h) => [[0, 0], [w, 0], [w / 2, h]], flowChartExtract: (w, h) => [[w / 2, 0], [w, h], [0, h]] });
const straight = (w, h) => [[0, 0], [w, h]];
const OPEN = {
  line: straight, straightConnector1: straight,
  bentConnector2: (w, h) => [[0, 0], [w, 0], [w, h]],
  bentConnector3: (w, h, a) => { const x = w * a(1, 0.5); return [[0, 0], [x, 0], [x, h], [w, h]]; },
  curvedConnector2: (w, h) => [[0, 0], ...bezier([[0, 0], [w / 2, 0], [w, h / 2], [w, h]])],
  curvedConnector3: (w, h, a) => { const x = w * a(1, 0.5); return [[0, 0], ...bezier([[0, 0], [x / 2, 0], [x, h / 4], [x, h / 2]]), ...bezier([[x, h / 2], [x, h * 0.75], [(w + x) / 2, h], [w, h]])]; },
};

/** a:prstGeom -> [{ pts, closed }], or null for a shape without an outline here. adj: { adj1: "val 50000", … } */
export function presetPaths(name, w, h, adj) {
  const f = CLOSED[name] || OPEN[name];
  const a = (i, d) => { const v = /^val (-?\d+)$/.exec(adj[`adj${i}`] ?? (i === 1 ? adj.adj : "") ?? ""); return v ? v[1] / 100000 : d; };
  return f ? [{ pts: f(w, h, a), closed: name in CLOSED, filled: name in CLOSED }] : null;
}

/** a:pathLst -> [{ pts, closed, filled }], one per stretch between moves; null if it needs formulas */
export function customPaths(paths, w, h) {
  const out = [];
  for (const path of paths) {
    const kx = +path.attrs.w ? w / path.attrs.w : 1, ky = +path.attrs.h ? h / path.attrs.h : 1; // without a size: in EMU, like w and h
    const at = (p) => [p.attrs.x * kx, p.attrs.y * ky];
    let cur = null;
    for (const cmd of path.kids.filter((k) => k.name)) {
      const ps = cmd.kids.filter((k) => k.name === "a:pt").map(at);
      if (ps.flat().some(Number.isNaN)) return null;
      const last = cur?.pts.at(-1);
      if (cmd.name === "a:moveTo") out.push(cur = { pts: [ps[0]], closed: false, filled: path.attrs.fill !== "none" });
      else if (!cur) return null;
      else if (cmd.name === "a:lnTo") cur.pts.push(ps[0]);
      else if (cmd.name === "a:cubicBezTo" || cmd.name === "a:quadBezTo") cur.pts.push(...bezier([last, ...ps]));
      else if (cmd.name === "a:close") { cur.closed = true; cur = { ...cur, pts: [cur.pts[0]], closed: false }; }
      else if (cmd.name === "a:arcTo") {
        const [rx, ry, st, sw] = ["wR", "hR", "stAng", "swAng"].map((k) => +cmd.attrs[k]), rad = Math.PI / 10800000;
        if ([rx, ry, st, sw].some(Number.isNaN)) return null;
        const cx = last[0] - rx * kx * Math.cos(st * rad), cy = last[1] - ry * ky * Math.sin(st * rad);
        for (let i = 1; i <= CURVE; i++) { const t = (st + (sw * i) / CURVE) * rad; cur.pts.push([cx + rx * kx * Math.cos(t), cy + ry * ky * Math.sin(t)]); }
      } else return null;
    }
  }
  return out.filter((p) => p.pts.length > 1);
}
