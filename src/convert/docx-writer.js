// kordoc IRBlock[] -> DOCX (ArrayBuffer), using the `docx` library.
//
// kordoc has no DOCX writer, so this is our own. It carries over what the IR
// keeps: headings, paragraphs with bold/italic/underline/strike runs, lists,
// tables with merged cells and nested blocks, and images.
// What the IR does not keep (fonts per run, paragraph spacing, page setup of the
// source) cannot come back here; see CLAUDE.md "Known gaps".

import {
  Document, Packer, Paragraph, TextRun, HeadingLevel, Table, TableRow, TableCell,
  WidthType, ImageRun, AlignmentType, BorderStyle, ExternalHyperlink, LevelFormat,
} from "docx";

const MM = 56.7; // twips per millimetre

// Page setup close to Hangul's default A4 layout
const PAGE = {
  size: { width: Math.round(210 * MM), height: Math.round(297 * MM) },
  margin: {
    top: Math.round(20 * MM), bottom: Math.round(15 * MM),
    left: Math.round(30 * MM), right: Math.round(30 * MM),
    header: Math.round(15 * MM), footer: Math.round(15 * MM),
  },
};
const CONTENT_WIDTH = PAGE.size.width - PAGE.margin.left - PAGE.margin.right;

const HEADINGS = [null, HeadingLevel.HEADING_1, HeadingLevel.HEADING_2, HeadingLevel.HEADING_3,
  HeadingLevel.HEADING_4, HeadingLevel.HEADING_5, HeadingLevel.HEADING_6];

const BORDER = { style: BorderStyle.SINGLE, size: 4, color: "000000" };
const CELL_BORDERS = { top: BORDER, bottom: BORDER, left: BORDER, right: BORDER };

// kordoc escapes a literal "$" as "\$" (see IRBlock.text docs)
const clean = (s) => (s || "").replace(/\\\$/g, "$");

// kordoc reports HWP 5 font sizes in 0.1 pt and HWPX/DOCX in pt; the caller
// passes fontScale (0.1 for HWP) so everything here is in points.
let fontScale = 1;
const DEFAULT_PT = 10;
function halfPoints(size) {
  if (!size) return undefined;
  const pt = size * fontScale;
  if (pt < 4 || pt > 72 || Math.abs(pt - DEFAULT_PT) < 0.01) return undefined;
  return Math.round(pt * 2);
}

// Ordered list items from kordoc often carry their number in the text ("1. ...")
const LEADING_NUMBER = /^\s*(\d+|[가-하]|[①-⑳]|[a-zA-Z])[.)]\s/;

function runsFor(block) {
  const base = block.style || {};
  const spans = block.spans && block.spans.length ? block.spans : [{ text: block.text || "" }];
  const runs = [];
  for (const sp of spans) {
    const lines = clean(sp.text).split("\n");
    lines.forEach((line, i) => {
      runs.push(new TextRun({
        text: line,
        break: i > 0 ? 1 : undefined,
        bold: sp.bold ?? base.bold,
        italics: sp.italic ?? base.italic,
        strike: sp.strike ?? base.strike,
        underline: (sp.underline ?? base.underline) ? {} : undefined,
        size: halfPoints(base.fontSize),
      }));
    });
  }
  if (block.footnoteText) runs.push(new TextRun({ text: ` (주: ${clean(block.footnoteText)})`, size: 16 }));
  return runs;
}

async function imageSize(bytes, mime) {
  try {
    const bmp = await createImageBitmap(new Blob([bytes], { type: mime }));
    const s = { w: bmp.width, h: bmp.height };
    bmp.close?.();
    return s;
  } catch {
    return null;
  }
}

const IMAGE_TYPES = { "image/png": "png", "image/jpeg": "jpg", "image/gif": "gif", "image/bmp": "bmp" };

async function imageParagraph(block, maxWidthTwips) {
  const img = block.imageData;
  const type = img && IMAGE_TYPES[img.mimeType];
  if (!type) {
    return new Paragraph({ children: [new TextRun({ text: `[그림: ${img?.mimeType || "알 수 없는 형식"}은 옮기지 못했습니다]`, italics: true })] });
  }
  const size = (await imageSize(img.data, img.mimeType)) || { w: 400, h: 300 };
  const maxPx = Math.floor(maxWidthTwips / 15); // 15 twips per px at 96 dpi
  const scale = Math.min(1, maxPx / size.w);
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    children: [new ImageRun({
      type, data: img.data,
      transformation: { width: Math.round(size.w * scale), height: Math.round(size.h * scale) },
      altText: block.alt ? { name: "image", description: block.alt, title: block.alt } : undefined,
    })],
  });
}

function listParagraphs(block, depth, out) {
  const ordered = block.listType === "ordered";
  const ownNumber = !block.listMarker && ordered && LEADING_NUMBER.test(block.text || "");
  out.push(new Paragraph({
    children: block.listMarker
      ? [new TextRun({ text: block.listMarker + " " }), ...runsFor(block)]
      : runsFor(block),
    ...(block.listMarker || ownNumber ? { indent: { left: 400 * (depth + 1) } }
      : ordered ? { numbering: { reference: "ordered", level: Math.min(depth, 8) } }
      : { bullet: { level: Math.min(depth, 8) } }),
  }));
  for (const child of block.children || []) {
    if (child.type === "list") listParagraphs(child, depth + 1, out);
    else out.push(new Paragraph({ children: runsFor(child), indent: { left: 400 * (depth + 2) } }));
  }
}

async function tableFor(t, widthTwips) {
  const cols = Math.max(1, t.cols);
  const colW = Math.floor(widthTwips / cols);
  // kordoc gives a full rows x cols grid; cells covered by a span are placeholders
  const covered = Array.from({ length: t.rows }, () => new Array(cols).fill(false));
  const rows = [];
  for (let r = 0; r < t.rows; r++) {
    const cells = [];
    for (let c = 0; c < cols; c++) {
      if (covered[r][c]) continue;
      const cell = t.cells[r]?.[c];
      if (!cell) continue;
      const cs = Math.max(1, Math.min(cell.colSpan || 1, cols - c));
      const rs = Math.max(1, Math.min(cell.rowSpan || 1, t.rows - r));
      for (let rr = r; rr < r + rs; rr++) for (let cc = c; cc < c + cs; cc++) {
        if (rr !== r || cc !== c) covered[rr][cc] = true;
      }
      const inner = cell.blocks && cell.blocks.length
        ? await blocksToChildren(cell.blocks, colW * cs - 400) // leave room for cell margins
        : clean(cell.text).split("\n").map((line) => new Paragraph({ children: [new TextRun({ text: line, bold: cell.isHeader || undefined })] }));
      cells.push(new TableCell({
        children: inner.length ? inner : [new Paragraph("")],
        columnSpan: cs > 1 ? cs : undefined,
        rowSpan: rs > 1 ? rs : undefined,
        width: { size: colW * cs, type: WidthType.DXA },
        borders: CELL_BORDERS,
      }));
    }
    rows.push(new TableRow({ children: cells.length ? cells : [new TableCell({ children: [new Paragraph("")] })], tableHeader: r === 0 && t.hasHeader }));
  }
  return new Table({
    rows,
    width: { size: colW * cols, type: WidthType.DXA },
    columnWidths: new Array(cols).fill(colW),
  });
}

async function blocksToChildren(blocks, widthTwips = CONTENT_WIDTH) {
  const out = [];
  for (const b of blocks) {
    switch (b.type) {
      case "heading":
        out.push(new Paragraph({ heading: HEADINGS[Math.min(Math.max(b.level || 1, 1), 6)], children: runsFor(b) }));
        break;
      case "list":
        listParagraphs(b, 0, out);
        break;
      case "table":
        if (b.table?.caption && !b.table.captionBelow) out.push(new Paragraph({ children: [new TextRun({ text: clean(b.table.caption), bold: true })] }));
        if (b.table) out.push(await tableFor(b.table, widthTwips));
        if (b.table?.caption && b.table.captionBelow) out.push(new Paragraph({ children: [new TextRun({ text: clean(b.table.caption), bold: true })] }));
        out.push(new Paragraph("")); // Word needs a paragraph between adjacent tables
        break;
      case "image":
        out.push(await imageParagraph(b, widthTwips));
        break;
      case "separator":
        out.push(new Paragraph({ border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: "999999", space: 1 } }, children: [] }));
        break;
      default: {
        const children = runsFor(b);
        out.push(new Paragraph({
          children: b.href ? [new ExternalHyperlink({ link: b.href, children })] : children,
          indent: b.quote ? { left: 600 } : undefined,
        }));
      }
    }
  }
  return out;
}

/**
 * @param {import("kordoc").IRBlock[]} blocks
 * @param {{ title?: string, sourceType?: string }} [meta]
 * @returns {Promise<ArrayBuffer>}
 */
export async function blocksToDocx(blocks, meta = {}) {
  fontScale = meta.sourceType === "hwp" ? 0.1 : 1;
  const doc = new Document({
    title: meta.title || undefined,
    creator: "docbridge",
    styles: {
      default: {
        document: { run: { font: { ascii: "Malgun Gothic", hAnsi: "Malgun Gothic", eastAsia: "맑은 고딕" }, size: 20 } },
      },
    },
    numbering: {
      config: [{
        reference: "ordered",
        levels: Array.from({ length: 9 }, (_, i) => ({
          level: i, format: LevelFormat.DECIMAL, text: `%${i + 1}.`, alignment: AlignmentType.START,
          style: { paragraph: { indent: { left: 400 * (i + 1), hanging: 300 } } },
        })),
      }],
    },
    sections: [{ properties: { page: PAGE }, children: await blocksToChildren(blocks) }],
  });
  return Packer.toArrayBuffer(doc);
}
