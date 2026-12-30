// kordoc IRBlock[] -> DOM, for the preview panes.
// This is a structural preview (text, tables, lists, images), not a page-exact
// rendering; see CLAUDE.md "Next steps" for the rhwp-based layout view.

// kordoc names the pictures of headers and footers in the text; they are shown at the end of the document
const esc = (s) => String(s ?? "").replace(/\\\$/g, "$").replace(/!\[image\]\([^()]*\) ?/g, "")
  .replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));

function inline(b) {
  const spans = b.spans && b.spans.length ? b.spans : [{ text: b.text || "", ...(b.style || {}) }];
  let html = spans.map((sp) => {
    let t = esc(sp.text).replace(/\n/g, "<br>");
    if (sp.code) t = `<code>${t}</code>`;
    if (sp.bold) t = `<strong>${t}</strong>`;
    if (sp.italic) t = `<em>${t}</em>`;
    if (sp.underline) t = `<u>${t}</u>`;
    if (sp.strike) t = `<s>${t}</s>`;
    return t;
  }).join("");
  if (b.href) html = `<a href="${esc(b.href)}" target="_blank" rel="noopener">${html}</a>`;
  if (b.footnoteText) html += `<sup class="fn" title="${esc(b.footnoteText)}">주</sup>`;
  return html;
}

function table(t, urls, at) {
  const cols = Math.max(1, t.cols);
  const covered = Array.from({ length: t.rows }, () => new Array(cols).fill(false));
  let html = "";
  if (t.caption && !t.captionBelow) html += `<caption>${esc(t.caption)}</caption>`;
  for (let r = 0; r < t.rows; r++) {
    html += "<tr>";
    for (let c = 0; c < cols; c++) {
      if (covered[r][c]) continue;
      const cell = t.cells[r]?.[c];
      if (!cell) continue;
      const cs = Math.max(1, Math.min(cell.colSpan || 1, cols - c));
      const rs = Math.max(1, Math.min(cell.rowSpan || 1, t.rows - r));
      for (let rr = r; rr < r + rs; rr++) for (let cc = c; cc < c + cs; cc++) {
        if (rr !== r || cc !== c) covered[rr][cc] = true;
      }
      const tag = cell.isHeader || (r === 0 && t.hasHeader) ? "th" : "td";
      const body = cell.blocks?.length ? blocksHtml(cell.blocks, urls, `${at}.${r}.${c}`) : esc(cell.text).replace(/\n/g, "<br>");
      html += `<${tag} data-i="${at}.${r}.${c}"${cs > 1 ? ` colspan="${cs}"` : ""}${rs > 1 ? ` rowspan="${rs}"` : ""}>${body}</${tag}>`;
    }
    html += "</tr>";
  }
  const cap = t.caption && t.captionBelow ? `<div class="caption">${esc(t.caption)}</div>` : "";
  return `<table>${html}</table>${cap}`;
}

const LEADING_NUMBER = /^\s*(\d+|[가-하]|[①-⑳]|[a-zA-Z])[.)]\s/;

function list(b, urls) {
  const tag = b.listType === "ordered" ? "ol" : "ul";
  if (!b.listMarker && tag === "ol" && LEADING_NUMBER.test(b.text || "")) {
    // number is already part of the text
    const kids = (b.children || []).map((c) => c.type === "list" ? list(c, urls) : `<p>${inline(c)}</p>`).join("");
    return `<ol class="custom"><li>${inline(b)}${kids}</li></ol>`;
  }
  const marker = b.listMarker ? `<span class="marker">${esc(b.listMarker)}</span> ` : "";
  const kids = (b.children || []).map((c) => c.type === "list" ? list(c, urls) : `<p>${inline(c)}</p>`).join("");
  return `<${tag}${b.listMarker ? ' class="custom"' : ""}><li>${marker}${inline(b)}${kids}</li></${tag}>`;
}

function image(b, urls) {
  const img = b.imageData;
  if (!img) return `<p class="muted">[그림]</p>`;
  if (!/^image\/(png|jpeg|gif|bmp|webp)$/.test(img.mimeType)) return `<p class="muted">[그림: ${esc(img.mimeType)} 미리보기 없음]</p>`;
  const url = URL.createObjectURL(new Blob([img.data], { type: img.mimeType }));
  urls.push(url);
  return `<figure><img src="${url}" alt="${esc(b.alt || "")}"></figure>`;
}

function blockHtml(b, urls, at) {
  switch (b.type) {
    case "heading": { const l = Math.min(Math.max(b.level || 1, 1), 6); return `<h${l}>${inline(b)}</h${l}>`; }
    case "table": return b.table ? table(b.table, urls, at) : "";
    case "list": return list(b, urls);
    case "image": return image(b, urls);
    case "separator": return "<hr>";
    default: return b.quote ? `<blockquote>${inline(b)}</blockquote>` : `<p>${inline(b) || "&nbsp;"}</p>`;
  }
}

/** Top-level blocks and table cells carry their place in data-i (see compare.js) so the diff view can mark them. */
export function blocksHtml(blocks, urls = [], at) {
  return blocks.map((b, i) => at === undefined
    ? `<div class="blk" data-i="${i}">${blockHtml(b, urls, i)}</div>`
    : blockHtml(b, urls, `${at}.${i}`)).join("");
}
