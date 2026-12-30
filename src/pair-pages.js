// Which pages of two documents belong together, by their text: [[0, 0], [null, 1], [1, 2], …], in order and with
// every page once. null: a page the other document does not have. Pages that share nothing still pair up
// when they stand in the same place (a page of pictures, or one written anew).
export function pairPages(a, b) {
  const grams = (t) => { const s = t.replace(/\s+/g, ""), out = new Set(); for (let i = 0; i + 3 <= s.length; i++) out.add(s.slice(i, i + 3)); return out; };
  const A = a.map(grams), B = b.map(grams), at = new Map(); // three letters -> pages of a that have them
  A.forEach((g, i) => { for (const x of g) at.has(x) ? at.get(x).push(i) : at.set(x, [i]); });
  const like = B.map((g, j) => {
    const both = new Array(a.length).fill(0);
    for (const x of g) for (const i of at.get(x) || []) both[i]++;
    return both.map((n, i) => 0.01 + (2 * n) / (A[i].size + B[j].size || 1));
  });
  // best[i][j]: the most that pages i.. and j.. can have in common
  const best = Array.from({ length: a.length + 1 }, () => new Array(b.length + 1).fill(0));
  for (let i = a.length - 1; i >= 0; i--) for (let j = b.length - 1; j >= 0; j--) best[i][j] = Math.max(like[j][i] + best[i + 1][j + 1], best[i + 1][j], best[i][j + 1]);
  const out = [];
  let i = 0, j = 0;
  while (i < a.length && j < b.length) {
    if (best[i][j] === like[j][i] + best[i + 1][j + 1]) out.push([i++, j++]);
    else if (best[i][j] === best[i + 1][j]) out.push([i++, null]);
    else out.push([null, j++]);
  }
  while (i < a.length) out.push([i++, null]);
  while (j < b.length) out.push([null, j++]);
  return out;
}
