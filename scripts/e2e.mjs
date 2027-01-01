// End-to-end check: serves dist/, drives the real UI in headless Chrome,
// opens every sample, visits every tab, runs the compare view and downloads
// each converted file, then validates those files with kordoc in Node.
//
//   npm run build && npm test
//   CHROME_PATH=/path/to/chrome npm test     (if Chrome is not found)
//   SHOTS=1 npm test                         (also save screenshots to test-output/)
//   SHARD=0/4 npm test                       (a quarter of the samples; run 0/4 to 3/4 side by side for all checks)

import http from "node:http";
import { readFile, mkdir, readdir, rm, writeFile } from "node:fs/promises";
import { existsSync } from "node:fs";
import path from "node:path";
import zlib from "node:zlib";
import * as shim from "../shims/zlib.js";
import { fileURLToPath } from "node:url";
import puppeteer from "puppeteer-core";
import { parse, validateHwpx } from "kordoc";
import { unzipSync, zipSync, strFromU8, strToU8 } from "fflate";
import { compareBlocks } from "../src/compare.js";
import { locate } from "../src/locate.js";
import { pairPages } from "../src/pair-pages.js";
import { hwpxToDocx } from "../src/convert/hwpx-to-docx.js";
import { applyDocxRuns, docxToHwpx } from "../src/convert/docx-to-hwpx.js";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const dist = path.join(root, "dist");
const [shard, shards] = (process.env.SHARD || "0/1").split("/").map(Number);
const out = path.join(root, "test-output", shards > 1 ? `shard-${shard}` : "");
const shots = !!process.env.SHOTS;

const CHROME = process.env.CHROME_PATH || [
  "/usr/bin/google-chrome", "/usr/bin/chromium", "/usr/bin/chromium-browser",
  "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
  "C:/Program Files/Google/Chrome/Application/chrome.exe",
].find(existsSync);
if (!CHROME) { console.error("Chrome not found. Set CHROME_PATH."); process.exit(2); }
if (!existsSync(path.join(dist, "index.html"))) { console.error("dist/ is missing. Run npm run build first."); process.exit(2); }

const TYPES = { ".html": "text/html", ".js": "text/javascript", ".css": "text/css", ".wasm": "application/wasm" };
const served = [];
let noWasm = false;
const server = http.createServer(async (req, res) => {
  served.push(req.url);
  if (req.url.endsWith(".wasm") && noWasm) { res.writeHead(503).end(); return; }
  if (req.url.endsWith(".wasm") && served.filter((u) => u === req.url).length === 1) { res.writeHead(503).end(); return; } // the first download fails
  const p = path.join(dist, decodeURIComponent(new URL(req.url, "http://x").pathname).replace(/\/$/, "/index.html"));
  if (!p.startsWith(dist)) { res.writeHead(403).end(); return; }
  let body;
  try { body = await readFile(p); } catch { res.writeHead(404).end(); return; }
  res.writeHead(200, { "content-type": TYPES[path.extname(p)] || "application/octet-stream" }).end(body);
});
await new Promise((r) => server.listen(0, "127.0.0.1", r));
const url = `http://127.0.0.1:${server.address().port}/`;

await rm(out, { recursive: true, force: true });
await mkdir(out, { recursive: true });

const browser = await puppeteer.launch({ executablePath: CHROME, headless: true, args: ["--no-sandbox"] });
const page = await browser.newPage();
await page.setViewport({ width: 1360, height: 900 });
let first = true;
const errors = [];
page.on("pageerror", (e) => errors.push(String(e)));
const cdp = await page.createCDPSession();

let failures = 0;
const check = (ok, msg) => { console.log(`${ok ? "  ok  " : "  FAIL"} ${msg}`); if (!ok) failures++; };

// Text of a DOCX part without the breaks between runs: words and widened spaces are runs of their own
const whole = (xml) => xml.replace(/<\/w:t><\/w:r><w:r>(?:<w:rPr>(?:(?!<\/w:rPr>).)*<\/w:rPr>)?<w:t[^>]*>/g, "");

// Columns are not carried over yet: say so, in both directions, and only then
{
  const docx = async (cols) => docxToHwpx(zipSync({ "word/document.xml": strToU8(`<w:document><w:body><w:p><w:r><w:t>왼쪽 단</w:t></w:r></w:p><w:sectPr>${cols}</w:sectPr></w:body></w:document>`) }));
  const said = (r) => r.warnings.filter((w) => w.includes("단 배치")).map((w) => w.slice(0, 2)).join();
  const one = await docx('<w:cols w:space="425"/>'), two = await docx('<w:cols w:num="2" w:space="425"/>'), wide = await docx('<w:cols w:equalWidth="0"><w:col w:w="2000"/><w:col w:w="3000"/><w:col w:w="2000"/></w:cols>');
  const z = unzipSync(one.data), name = "Contents/section0.xml";
  z[name] = strToU8(strFromU8(z[name]).replace('colCount="1"', 'colCount="2"'));
  const got = [one, two, wide, await hwpxToDocx(one.data), await hwpxToDocx(zipSync(z))].map(said).join("|");
  check(got === "|2단|3단||2단", `columns are warned about: ${got}`);
}

// Equations are lost: say how many, once for a text box that is in the file twice
{
  const math = "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>", docx = (body) => docxToHwpx(zipSync({ "word/document.xml": strToU8(`<w:document><w:body>${body}<w:p><w:r><w:t>글</w:t></w:r></w:p></w:body></w:document>`) }));
  const none = await docx(""), some = await docx(`<w:p>${math}</w:p><w:p><m:oMathPara>${math}</m:oMathPara></w:p><mc:Fallback>${math}</mc:Fallback>`);
  const z = unzipSync(none.data), name = "Contents/section0.xml";
  z[name] = strToU8(strFromU8(z[name]).replace("<hp:t>글</hp:t>", '<hp:equation id="1"><hp:script>x</hp:script></hp:equation><hp:t>글</hp:t>'));
  const got = [none, some, await hwpxToDocx(none.data), await hwpxToDocx(zipSync(z))].map((r) => r.warnings.filter((w) => w.startsWith("수식")).map((w) => w.slice(0, 5)).join()).join("|");
  check(got === "|수식 2개||수식 1개", `equations are warned about: ${got}`);
}

// Pictures are found on the pages by their file: the order differs (a cell background comes last from kordoc), one in a
// header is on every page, and of a file used more often than drawn each takes the nearest to the text before it
{
  const pic = (filename) => ({ type: "image", imageData: { filename, data: new Uint8Array(1) } }), p = (text) => ({ type: "paragraph", text });
  const run = (text, paraIdx, y) => ({ text, x: 0, y, w: 9, h: 9, secIdx: 0, paraIdx, charStart: 0 }), img = (file, y) => ({ file, x: 0, y, w: 5, h: 5 });
  const blocks = [p("첫 글"), pic("BIN000C.bmp"), p("둘째 글"), pic("image3"), p("셋째 글"), pic("image3"), pic("BinData/image2.jpg"), pic("image7")];
  const pages = [{ runs: [run("첫 글", 0, 10), run("둘째 글", 1, 30)], images: [img(2, 1), img(12, 20), img(3, 40), img(3, 90), img(7, 0)] }, { runs: [run("셋째 글", 2, 10)], images: [img(7, 0), img(3, 20)] }];
  const got = locate(blocks, pages, ["1", "3", "5", "6", "7", "0"]).map((f) => f.boxes.map((b) => `${b.page}:${b.y}`).join("+")).join(" ");
  const docx = locate([pic("image_001.png")].map((b) => { b.imageData.source = "word/media/a.png"; return b; }), pages, ["0"], new Map([["word/media/a.png", 12]]))[0].boxes[0]?.y;
  check(got === "0:20 0:40 1:20 0:1 0:0+1:0 0:10" && docx === 20, `places on the pages: ${got}, DOCX ${docx}`);
}

// Differences in a table are found cell by cell: "0.2.1" is row 2, column 1 of the table that is block 0
{
  const table = (rows) => ({ type: "table", table: { rows: rows.length, cols: rows[0].length, cells: rows.map((r) => r.map((c) => (typeof c === "string" ? { text: c } : { text: "", blocks: c }))) } });
  const p = (text) => ({ type: "paragraph", text });
  const old = [["구분", "수량", "금액"], ["사과", "10", "1,000"], ["배", "20", "2,000"]];
  const now = (r, c, t) => old.map((row, i) => row.map((x, j) => (i === r && j === c ? t : x)));
  const pic = (n) => ({ type: "image", text: "image_001.png", imageData: { data: new Uint8Array([n, 2, 3]), mimeType: "image/png" } });
  const inCell = (n) => ({ type: "table", table: { rows: 1, cols: 1, cells: [[{ text: "![image](image_001.png)", colSpan: 1, rowSpan: 1, blocks: [pic(n)] }]] } });
  const cases = {
    "one value": [[p("앞"), table(old)], [p("앞"), table(now(2, 1, "25"))], "modified 1.2.1 1.2.1"],
    "another value": [[table(old)], [table(now(2, 2, "9,999"))], "modified 0.2.2 0.2.2"],
    "emptied cell": [[table(old)], [table(now(1, 1, ""))], "removed 0.1.1 null"],
    "table in a cell": [[table([["가", [p("설명"), table(old)]]])], [table([["가", [p("설명"), table(now(1, 0, "감"))]]])], "modified 0.0.1.1.1.0 0.0.1.1.1.0"],
    "new row": [[table(old)], [table([...old, ["감", "5", "500"]])], "added null 0.3.0, added null 0.3.1, added null 0.3.2"],
    "link in a table of contents": [[p("[2. 목적 3](#_Toc1)")], [p("2. 목적 3")], ""],
    "lost address": [[p("[누리집](http://a.kr)")], [p("누리집")], "removed 0 null, added null 0"],
    "caption": [[{ ...table(old), table: { ...table(old).table, caption: "<표 1> 매출" } }], [{ ...table(old), table: { ...table(old).table, caption: "<표 2> 매출" } }], "modified 0 0"],
    "same pictures": [[pic(1), pic(2)], [pic(1), pic(2)], ""],
    "replaced picture": [[p("앞"), pic(1), pic(2), pic(3)], [p("앞"), pic(1), pic(9), pic(3)], "modified 2 2"],
    "removed picture": [[pic(1), pic(2), pic(3)], [pic(2), pic(3)], "removed 0 null"],
    "replaced picture in a cell": [[inCell(1)], [inCell(9)], "modified 0.0.0 0.0.0"],
    "new table": [[p("앞"), p("뒤")], [p("앞"), table(old), p("뒤")], "added null 1"],
  };
  for (const [name, [a, b, want]] of Object.entries(cases)) {
    const got = (await compareBlocks(a, b)).pairs.filter((d) => d.type !== "unchanged").map((d) => `${d.type} ${d.a} ${d.b}`).join(", ");
    check(got === want, `compare tables, ${name}: ${got}`);
  }
}

// Where a row with a minimum height does not fit, Word starts it on the next page (page of 700 pt, lines of 26 pt)
{
  const line = (t) => `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="520" w:lineRule="exact"/></w:pPr><w:r><w:t>${t}</w:t></w:r></w:p>`;
  const row = (t, h) => `<w:tr><w:trPr><w:trHeight w:val="${h}"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="9000" w:type="dxa"/></w:tcPr>${line(t)}${line(t)}</w:tc></w:tr>`;
  const run = async (lines, heights) => {
    const side = (s) => `<w:${s} w:val="dotted" w:sz="8" w:color="000000"/>`;
    const body = line("글").repeat(lines) + `<w:tbl><w:tblPr><w:tblBorders>${["top", "left", "bottom", "right", "insideH"].map(side).join("")}</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid>`
      + heights.map((h, i) => row(`행${i}`, h)).join("") + "</w:tbl>" + line("끝")
      + '<w:sectPr><w:pgSz w:w="11000" w:h="16000"/><w:pgMar w:top="1000" w:bottom="1000" w:left="1000" w:right="1000" w:header="0" w:footer="0"/></w:sectPr>';
    const { data } = await docxToHwpx(zipSync({ "word/document.xml": strToU8(`<w:document><w:body>${body}</w:body></w:document>`) }));
    const z = unzipSync(data), xml = strFromU8(z["Contents/section0.xml"]);
    return { got: xml.split("<hp:tbl ").length - 1 + " " + [...xml.matchAll(/<hp:p [^>]*pageBreak="1"[^>]*>(?:(?!<\/hp:p>)[\s\S])*?<hp:t>([^<]*)/g)].map((m) => m[1]).join(","), head: strFromU8(z["Contents/header.xml"]) };
  };
  for (const [name, lines, heights, want] of [["fits", 5, [2000, 2000], "1 "], ["first row moves", 24, [3000, 1500], "1 행0"], ["later row moves", 20, [1500, 4000], "2 행1"], ["no stated height", 24, [0, 0], "1 "], ["page start unsure", 60, [3000, 3000], "1 "]]) {
    const { got, head } = await run(lines, heights);
    check(got === want, `row heights and pages, ${name}: ${got}`);
    if (name === "fits") check(/Border type="DASH"/.test(head) && !/Border type="DOT"/.test(head), "dotted borders get the name Hangul draws as dots");
  }
}

// Spaces: Hangul draws them half an em wide, so DOCX gets them that wide where the line has room, and HWPX gets them back.
// A line of nothing but a picture is as high as the picture
{
  const zip = unzipSync(await readFile(path.join(root, "samples", "pictures.hwpx"))), name = "Contents/section0.xml", src = strFromU8(zip[name]);
  const para = (t, lines, end) => `<hp:p id="0" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="0"><hp:t>${t}</hp:t></hp:run><hp:linesegarray>${`<hp:lineseg textpos="0" vertpos="0" vertsize="1000" textheight="1000" baseline="850" spacing="600" horzpos="0" horzsize="42520" flags="393216"/>`.repeat(lines)}</hp:linesegarray></hp:p>${end}`;
  const full = "가나다라 ".repeat(12).trim(), at = src.lastIndexOf("</hs:sec>");
  const { data } = await hwpxToDocx(zipSync({ ...zip, [name]: strToU8(src.slice(0, at) + para("하나 둘 셋", 1, "") + para(full, 1, "") + src.slice(at)) }));
  const doc = strFromU8(unzipSync(data)["word/document.xml"]).split("<w:p>");
  const wide = (t) => (doc.find((p) => p.replace(/<[^>]*>/g, "") === t)?.match(/<w:spacing w:val="\d+"\/>/g) || []).length;
  const back = unzipSync((await docxToHwpx(data)).data), head = strFromU8(back["Contents/header.xml"]), body = strFromU8(back[name]);
  const id = /charPrIDRef="(\d+)"><hp:t>하나 둘 셋</.exec(body)?.[1];
  const half = new RegExp(`<hh:charPr id="${id}"[^>]*useFontSpace="0"[\\s\\S]*?<hh:spacing hangul="0"`).test(head);
  check(wide("하나 둘 셋") === 2 && wide(full) === 0 && half, `spaces: ${wide("하나 둘 셋")} widened, ${wide(full)} in a full line, back in HWPX (${half})`);
  const pics = [...body.matchAll(/<hp:p paraPrIDRef="(\d+)"[^>]*>((?:(?!<\/hp:p>)[\s\S])*)/g)].filter((m) => /<hp:pic /.test(m[2]) && /treatAsChar="1"/.test(m[2]) && !/<hp:t>[^<]*[^\s<]/.test(m[2]));
  const tight = pics.filter((m) => new RegExp(`<hh:paraPr id="${m[1]}"(?:(?!</hh:paraPr>)[\\s\\S])*<hh:lineSpacing type="PERCENT" value="100"`).test(head));
  check(pics.length > 0 && tight.length === pics.length, `lines of pictures only: ${tight.length} of ${pics.length} as high as the picture`);
}

// A header that fills its area must not push the body down in Word: negative top margin, and the usual one back in HWPX
{
  const zip = unzipSync(await readFile(path.join(root, "samples", "pictures.hwpx"))), name = "Contents/section0.xml", src = strFromU8(zip[name]);
  const line = (size, t) => `<hp:p id="0" paraPrIDRef="0" styleIDRef="0"><hp:run charPrIDRef="0"><hp:t>${t}</hp:t></hp:run><hp:linesegarray><hp:lineseg textpos="0" vertpos="0" vertsize="${size}" textheight="${size}" baseline="850" spacing="600" horzpos="0" horzsize="42520" flags="393216"/></hp:linesegarray></hp:p>`;
  const room = +/<hp:margin header="(\d+)"/.exec(src)[1], at = src.lastIndexOf("</hs:sec>");
  const tops = [];
  for (const high of [1000, room - 700]) { // with the gap of 600 below it: far from full, all but full
    const head = `<hp:ctrl><hp:header id="1" applyPageType="BOTH"><hp:subList vertAlign="TOP">${line(high, "머리말")}</hp:subList></hp:header></hp:ctrl>`;
    const { data } = await hwpxToDocx(zipSync({ ...zip, [name]: strToU8((src.slice(0, at) + line(1000, "본문").repeat(30) + src.slice(at)).replace("</hp:secPr>", "</hp:secPr>" + head)) }));
    const top = +/<w:pgMar w:top="(-?\d+)"/.exec(strFromU8(unzipSync(data)["word/document.xml"]))[1];
    const m = /<hp:margin header="(\d+)"[^>]* top="(\d+)"/.exec(strFromU8(unzipSync((await docxToHwpx(data)).data)[name]));
    tops.push([top, Math.abs(+m[1] + +m[2] - Math.abs(top) * 5) <= 5]);
  }
  check(tops[0][0] > 0 && tops[1][0] === -tops[0][0] && tops[1][1], `a full header does not push the body: top ${tops[0][0]}, ${tops[1][0]}, back in HWPX (${tops[1][1]})`);
}

// Tables in the line: among text in a box of the line, side by side in a row without borders, wide ones on their own
{
  const zip = unzipSync(await readFile(path.join(root, "samples", "pictures.hwpx"))), name = "Contents/section0.xml", src = strFromU8(zip[name]), at = src.lastIndexOf("</hs:sec>");
  const t = (x) => `<hp:t>${x}</hp:t>`, para = (x) => `<hp:p id="0" paraPrIDRef="0" styleIDRef="0"><hp:run charPrIDRef="0">${x}</hp:run><hp:linesegarray><hp:lineseg textpos="0" vertpos="0" vertsize="1000" textheight="1000" baseline="850" spacing="600" horzpos="0" horzsize="42520" flags="393216"/></hp:linesegarray></hp:p>`;
  const tbl = (x, w) => `<hp:tbl id="0" rowCnt="1" colCnt="1" cellSpacing="0" borderFillIDRef="1"><hp:sz width="${w}" height="1900"/><hp:pos treatAsChar="1"/><hp:outMargin left="0" right="0" top="0" bottom="0"/><hp:inMargin left="0" right="0" top="0" bottom="0"/><hp:tr><hp:tc borderFillIDRef="1"><hp:subList vertAlign="CENTER">${para(t(x))}</hp:subList><hp:cellAddr colAddr="0" rowAddr="0"/><hp:cellSpan colSpan="1" rowSpan="1"/><hp:cellSz width="${w}" height="1900"/></hp:tc></hp:tr></hp:tbl>`;
  const hwpx = zipSync({ ...zip, [name]: strToU8(src.slice(0, at) + para(t("앞 글") + tbl("상자", 9000) + t("뒤 글")) + para(tbl("왼쪽", 9000) + tbl("오른쪽", 9000)) + para(t("넓은 표") + tbl("넓음", 42000)) + src.slice(at)) });
  const { data } = await hwpxToDocx(hwpx), xml = strFromU8(unzipSync(data)["word/document.xml"]);
  const box = /앞 글<(?:(?!앞 글|<w:p>)[\s\S])*<wp:inline (?:(?!<\/w:drawing>)[\s\S])*<w:txbxContent><w:tbl>(?:(?!<\/w:drawing>)[\s\S])*상자<(?:(?!<\/w:drawing>)[\s\S])*<\/w:drawing><\/w:r><w:r>(?:(?!<w:p>)[\s\S])*뒤 글</.test(whole(xml));
  const row = /<w:tr>(?:(?!<\/w:tr>)[\s\S])*왼쪽<(?:(?!<w:tr>)[\s\S])*<\/w:tr><\/w:tbl>(?:(?!<w:tr>)[\s\S])*<w:tc>(?:(?!<w:tc>)[\s\S])*<w:tbl>(?:(?!<\/w:tbl>)[\s\S])*오른쪽</.test(xml);
  const own = (xml.match(/<w:txbxContent>/g) || []).length === 1;
  const read = async (b) => { const r = await parse(b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength), { layoutTables: "keep", keepTrailingEmptyCols: true }); if (r.fileType === "docx") applyDocxRuns(b, r.blocks, r.images); return r.blocks; };
  const a = await read(hwpx), { stats } = await compareBlocks(a, await read(data)), other = await read((await hwpxToDocx(zipSync({ ...zip, [name]: strToU8(strFromU8(unzipSync(hwpx)[name]).replace("뒤 글", "딴 글")) }))).data);
  const same = !stats.modified && !stats.removed && !stats.added, found = (await compareBlocks(a, other)).pairs.some((d) => d.type !== "unchanged");
  check(box && row && own && same && found, `tables in the line: in a box (${box}), side by side (${row}), a wide one apart (${own}), no differences (${same}), a change is found (${found})`);
}

// Pages that belong together: one added, one gone, one written anew, and pages without text
{
  const p = ["표지 그림", "첫째 장은 목적을 적는다", "둘째 장은 방법을 적는다", "", "셋째 장은 결과를 적는다"];
  const got = [pairPages(p, p), pairPages(p, ["새로 넣은 안내문이다", ...p]), pairPages(p, p.toSpliced(1, 1)), pairPages(p, p.with(2, "아주 다른 말만 남았네"))].map((x) => x.map(([i, j]) => `${i ?? "-"}${j ?? "-"}`).join(" "));
  check(got.join("|") === "00 11 22 33 44|-0 01 12 23 34 45|00 1- 21 32 43|00 11 22 33 44", `pages paired by their text: ${got.join(" | ")}`);
}

// Emoji: no invisible parts Hangul would draw as boxes, and 6️⃣ in one run and one font even if Word split it
{
  const r = (t) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
  const { data } = await docxToHwpx(zipSync({ "word/document.xml": strToU8(`<w:document><w:body><w:p>${r("첫 문단")}</w:p><w:p>${r("가 6")}${r("\ufe0f\u20e3 나 7\ufe0f\u20e3")}${r("⚠\ufe0f 👍🏽 👩\u200d💻")}</w:p></w:body></w:document>`) }));
  const z = unzipSync(data), head = strFromU8(z["Contents/header.xml"]);
  const runs = [...strFromU8(z["Contents/section0.xml"]).matchAll(/<hp:run charPrIDRef="(\d+)"><hp:t>([^<]*)/g)];
  const emoji = /<hh:font id="(\d+)" face="Segoe UI Emoji"/.exec(head)?.[1];
  const caps = runs.filter((m) => m[2].includes("\u20e3")).every((m) => new RegExp(`<hh:charPr id="${m[1]}"[^>]*><hh:fontRef hangul="${emoji}" latin="${emoji}"`).test(head));
  const got = runs.map((m) => m[2]).join("|");
  check(got === "가 |6\u20e3| 나 |7\u20e3|⚠ 👍 👩💻" && emoji && caps, `emoji for Hangul: ${got}`);
}

// Word draws digits in the Korean font when the document's own language is Korean; a run's language does not count
for (const [lang, want] of [["ko", "굴림,바탕"], ["en-US", "Arial,Arial"]]) {
  const p = (ea) => `<w:p><w:r><w:rPr><w:rFonts w:eastAsia="${ea}"/><w:lang w:val="${lang === "ko" ? "en-US" : "ko"}"/></w:rPr><w:t>가 123</w:t></w:r></w:p>`;
  const { data } = await docxToHwpx(zipSync({
    "word/document.xml": strToU8(`<w:document><w:body><w:p><w:r><w:t>첫 문단</w:t></w:r></w:p>${p("굴림")}${p("Arial")}</w:body></w:document>`),
    "word/styles.xml": strToU8(`<w:styles><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:lang w:val="${lang}" w:eastAsia="ko-KR"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>`),
  }));
  const z = unzipSync(data), head = strFromU8(z["Contents/header.xml"]);
  const got = [...strFromU8(z["Contents/section0.xml"]).matchAll(/charPrIDRef="(\d+)"><hp:t>가 123/g)].map((m) => {
    const id = new RegExp(`<hh:charPr id="${m[1]}"[^>]*><hh:fontRef hangul="\\d+" latin="(\\d+)"`).exec(head)[1];
    return new RegExp(`<hh:font id="${id}" face="([^"]*)"`).exec(head)[1];
  }).join();
  check(got === want, `digits in a document whose language is ${lang}: ${got}`);
}

await page.goto(url);
await page.waitForFunction(() => document.getElementById("ver").textContent.includes("kordoc"), { timeout: 60000 });

const samples = (await readdir(path.join(root, "samples"))).filter((f) => /\.(hwpx?|docx)$/.test(f)).filter((_, i) => i % shards === shard);
let pageView = false;
{ // the first screen: its button opens the file chooser, and nothing about a document shows yet
  const [chooser] = await Promise.all([page.waitForFileChooser({ timeout: 5000 }).catch(() => null), page.click(".pick")]);
  const early = await page.$$eval(".when-doc", (els) => els.filter((el) => el.offsetParent).length);
  check(!served.some((u) => /pages-worker|\.wasm/.test(u)), "page view is not loaded before a file is opened");
  check(chooser && !early, `first screen: file chooser (${!!chooser}), ${early} document controls`);
  await chooser?.cancel();
}
for (const sample of samples) {
  console.log(`\n${sample}`);
  const dl = path.join(out, sample.replace(/\W+/g, "_"));
  await mkdir(dl, { recursive: true });
  await cdp.send("Browser.setDownloadBehavior", { behavior: "allow", downloadPath: dl });

  await (await page.$("#file")).uploadFile(path.join(root, "samples", sample));
  await page.waitForFunction((s) => document.getElementById("docname").textContent === s && document.getElementById("busy").hidden, { timeout: 60000 }, sample);
  await page.click("#mode-single");
  if (!pageView) { // a file opens as pages; when they cannot be drawn it shows the structure, and the button tries again
    pageView = true;
    const back = await page.waitForFunction(() => !document.querySelector("#pane.pages") && document.querySelector("#pane .blk") && !document.getElementById("toast").hidden, { timeout: 60000 }).then(() => true, () => false);
    await page.click("#view-pages");
    const drawn = await page.waitForFunction(() => document.querySelector("#pane.pages img")?.naturalWidth > 0, { timeout: 60000 }).then(() => true, () => false);
    check(back && drawn, `opens as pages: structure when the download fails (${back}), pages after another try (${drawn})`);
  }
  await page.click("#view-blocks");

  const tabs = await page.$$eval("#tabs .tab", (bs) => bs.map((b) => ({ key: b.dataset.key, label: b.textContent, err: !!b.querySelector(".err") })));
  check(tabs.length >= 3, `${tabs.length} tabs: ${tabs.map((t) => t.label).join(", ")}`);
  let partBold = false;
  for (const t of tabs) {
    await page.click(`#tabs .tab[data-key="${t.key}"]`);
    if (t.key === "hwp") {
      check(await page.$eval("#download", (b) => b.disabled), "HWP file is made only when asked for");
      await page.click("#makehwp");
      await page.waitForFunction(() => !document.querySelector("#makehwp") || document.querySelector("#pane .error"), { timeout: 60000 });
    }
    const info = await page.$eval("#pane", (p) => ({ text: p.innerText.trim().length, error: !!p.querySelector(".error"), tables: p.querySelectorAll("table").length }));
    check(!t.err && !info.error && info.text > 0, `tab ${t.label}: ${info.text} chars, ${info.tables} tables`);
    if (t.key === "original") partBold = await page.$$eval("#pane strong", (ss) => ss.some((s) => s.closest(".blk") && s.closest(".blk").innerText.trim().length > s.innerText.length + 5));
    if (sample === "images.docx") {
      const shown = await page.$$eval("#pane img", (is) => is.length);
      check(shown === 5, `tab ${t.label}: shows ${shown} of 5 pictures`);
    }
    if (sample === "textbox-nested.hwpx" || sample.startsWith("licbyl")) {
      const nested = await page.$$eval("#pane td table, #pane th table", (ts) => ts.length);
      check(nested > 0 || (t.key === "docx" && sample === "textbox-nested.hwpx"), // these sit in a text box, which kordoc reads from DOCX as text
        `tab ${t.label}: ${nested} tables inside cells`);
    }
    if (sample === "pictures.hwpx") {
      // stored without compression, as Hangul does with JPEG
      const shown = await page.$$eval("#pane img", (is) => is.length), lost = await page.$eval("#pane", (p) => p.innerText.includes("[이미지"));
      check(shown === 10 && !lost, `tab ${t.label}: shows ${shown} of 10 pictures`);
    }
    if (shots) await page.screenshot({ path: path.join(out, `${sample}-${t.key}.png`), fullPage: true });
    // page view: right number of pages, the first one really drawn, only near ones drawn
    const hwp = /^(hwpx?|docx)$/.test(t.key) || t.key === "original";
    check(await page.$eval("#views", (v) => !v.hidden) === hwp, `tab ${t.label}: page view ${hwp ? "offered" : "not offered"}`);
    check(await page.$eval("#print", (b) => !b.hidden), `tab ${t.label}: PDF offered`);
    if (hwp) {
      await page.click("#view-pages");
      await page.waitForFunction(() => document.querySelector("#pane .error") || document.querySelector("#pane img")?.naturalWidth, { timeout: 60000 });
      const p = await page.evaluate(async () => {
        const imgs = [...document.querySelectorAll("#pane img")], c = new OffscreenCanvas(800, 1130).getContext("2d");
        if (!imgs.length) return { error: document.getElementById("pane").innerText };
        await imgs[0].decode(); // the pictures inside the page
        c.fillStyle = "#fff"; c.fillRect(0, 0, 800, 1130); c.drawImage(imgs[0], 0, 0);
        const ink = c.getImageData(0, 0, 800, 1130).data.filter((v, i) => i % 4 === 0 && v < 250).length; // 0 when blank; only a few where there is no Korean font (GitHub)
        return { n: imgs.length, drawn: imgs.filter((i) => i.dataset.drawn).length, ink, wide: imgs.map((i) => i.width > i.height).indexOf(true) };
      });
      const want = t.key === "original" ? { "licbyl-18010101.hwpx": 6, "sections.hwpx": 7, "tabs.hwpx": 1, "pictures.hwpx": 1 }[sample] : undefined; // pages in Hangul
      check(!p.error && p.ink > 0 && (want ? p.n === want : p.n > 0) && p.drawn <= 3 && (sample !== "sections.hwpx" || t.key !== "original" || p.wide === 5), `tab ${t.label}: page view ${p.error || `${p.n} pages, ${p.drawn} drawn, ${p.ink} dots`}`);
      if (sample === "textbox-nested.hwpx" && t.key === "docx") { // tables in a table in a text box: drawn, and nothing over each other
        const rows = await page.$eval("#pane img", async (img) => {
          const at = new Map();
          for (const e of new DOMParser().parseFromString(await (await fetch(img.src)).text(), "image/svg+xml").querySelectorAll("text")) { const y = Math.round(e.getAttribute("y")); at.set(y, (at.get(y) || "") + e.textContent.trim()); }
          return [...at].sort((x, y) => x[0] - y[0]).map((x) => x[1]);
        });
        const order = ["글상자첫문단안내", "가람나래", "협조의견란", "결재비고사항", "글상자끝문단안내", "글상자뒤본문"].map((x) => rows.findIndex((row) => row.includes(x)));
        check(order.every((v, i) => v > (order[i - 1] ?? -1)), `tab ${t.label}: tables inside a text box drawn in order (${order})`);
      }
      if (p.n > 3) {
        await page.$eval("#pane", (el) => { el.scrollTop = el.scrollHeight; });
        check(await page.waitForFunction(() => [...document.querySelectorAll("#pane img")].at(-1).naturalWidth, { timeout: 10000 }).then(() => true, () => false), `tab ${t.label}: last page drawn after scrolling`);
      }
      if (shots) await page.screenshot({ path: path.join(out, `${sample}-${t.key}-pages.png`) });
      if (t.key === "docx") check(await page.$eval("#edit", (b) => b.hidden && b.disabled), "a DOCX made from HWP is only looked at");
      await page.click("#view-blocks");
      // PDF: the browser prints every page at its own size, with letters (not a picture of them)
      if (t.key === "original") {
        await page.evaluate(() => { window.print = () => { window.asked = document.title; }; window.asked = null; });
        await page.click("#print");
        const name = await page.waitForFunction(() => window.asked, { timeout: 60000 }).then((h) => h.jsonValue(), () => null);
        const pdf = Buffer.from(await page.pdf({ preferCSSPageSize: true })).toString("latin1");
        const boxes = [...pdf.matchAll(/\/MediaBox \[0 0 ([\d.]+) ([\d.]+)\]/g)], wide = boxes.filter((m) => +m[1] > +m[2]).length;
        const left = await page.evaluate(() => { dispatchEvent(new Event("afterprint")); return document.getElementById("sheets").childNodes.length; });
        check(name === sample.replace(/\.\w+$/, "") && boxes.length === p.n && wide > 0 === p.wide >= 0 && pdf.includes("/ToUnicode") && !left, `tab ${t.label}: PDF "${name}", ${boxes.length} pages, ${wide} wide`);
      }
    }
    if (t.key !== "original") {
      const saved = async () => (await readdir(dl)).filter((f) => !/\.(crdownload|tmp)$/.test(f)).length;
      const before = await saved();
      await page.click("#download");
      for (let i = 0; i < 100 && (await saved()) === before; i++) await new Promise((r) => setTimeout(r, 100));
      check((await saved()) === before + 1, `tab ${t.label}: file saved`);
    }
  }

  await page.click("#mode-compare");
  if (first) { // opens as pages like the single view, until the differences are asked for
    first = false;
    check(await page.waitForFunction(() => document.querySelector("#paneL.pages > img")?.naturalWidth, { timeout: 60000 }).then(() => true, () => false), "comparison opens as pages");
  }
  await page.click("#cmp-blocks");
  await page.waitForFunction(() => document.querySelectorAll("#stats .chip").length === 4 && document.getElementById("cmpnote").textContent.includes("쪽 위에 표시"), { timeout: 30000 });
  const stats = await page.$eval("#stats", (s) => s.innerText.replace(/\s+/g, " "));
  check(true, `compare ${await page.$eval("#left", (s) => s.selectedOptions[0].text)} ↔ ${await page.$eval("#right", (s) => s.selectedOptions[0].text)}: ${stats}`);
  // HWP/HWPX conversions must not lose, split or join any line
  check(/달라짐 0 왼쪽만 0 오른쪽만 0/.test(stats), "compare has no differences");
  // DOCX original shows run-level formatting, so it lines up with its HWPX (sample.docx has one partly bold paragraph)
  if (sample.endsWith(".docx")) {
    const changed = /달라짐 0/.test(stats);
    check(partBold && changed, `docx original keeps run-level bold (${partBold}), compare has no changed blocks (${changed})`);
  }
  if (shots) await page.screenshot({ path: path.join(out, `${sample}-compare.png`) });

  // The same two as pages; the DOCX by way of HWPX. Then back to the marked differences
  {
    await page.click("#cmp-pages");
    const drawn = await page.waitForFunction(() => /왼쪽 \d+쪽, 오른쪽 \d+쪽/.test(document.getElementById("cmpnote").textContent) && ["paneL", "paneR"].every((p) => document.querySelector(`#${p} > img`)?.naturalWidth), { timeout: 60000 }).then(() => true, () => false);
    const note = await page.$eval("#cmpnote", (n) => n.textContent);
    const synced = await page.evaluate(async () => {
      const [l, r] = [document.getElementById("paneL"), document.getElementById("paneR")];
      if (l.children.length < 2 || r.children.length < 2) return true;
      l.scrollTop = l.children[1].offsetTop;
      await new Promise((ok) => setTimeout(ok, 200));
      return Math.abs(r.scrollTop - Math.min(r.children[1].offsetTop, r.scrollHeight - r.clientHeight)) < 3;
    });
    check(drawn && synced && note.includes("Word와 조금") === !sample.endsWith(".hwp") && await page.$eval("#next", (b) => !b.offsetParent), `compare as pages: ${note}, scrolled together (${synced})`);
    if (shots) await page.screenshot({ path: path.join(out, `${sample}-compare-pages.png`) });
    // Over each other: the first page is there in both colours, and none but one pane is shown
    await page.click("#cmp-over");
    await page.waitForFunction(() => { const i = document.querySelectorAll(".over:first-child img"); return i.length === 2 && [...i].every((x) => x.naturalWidth); }, { timeout: 60000 }).catch(() => {});
    const laid = await page.evaluate(() => { const [a, b] = [...document.querySelectorAll(".over:first-child img")].map((i) => i.getBoundingClientRect()); return !!b && a.x === b.x && a.y === b.y && a.width > 100 && !document.getElementById("paneR").offsetParent && !document.getElementById("next").disabled; });
    check(laid, "compare over each other: first pages in one place");
    if (shots) await page.screenshot({ path: path.join(out, `${sample}-compare-over.png`) });
    await page.click("#cmp-blocks");
    await page.waitForFunction(() => document.querySelectorAll("#stats .chip").length === 4 && document.getElementById("cmpnote").textContent.includes("쪽 위에 표시"), { timeout: 30000 });
  }

  // The HWP file says the same as the HWPX file it was made from
  check(tabs.some((t) => t.key === "hwp") !== sample.endsWith(".hwp"), "HWP tab for everything but HWP files");
  if (!sample.endsWith(".hwp")) {
    await page.$eval("#stats", (s) => { s.innerHTML = ""; });
    await page.select("#left", sample.endsWith(".docx") ? "hwpx" : "original");
    await page.waitForFunction(() => document.querySelectorAll("#stats .chip").length === 4, { timeout: 30000 });
    await page.$eval("#stats", (s) => { s.innerHTML = ""; });
    await page.select("#right", "hwp");
    await page.waitForFunction(() => document.querySelectorAll("#stats .chip").length === 4, { timeout: 30000 });
    const same = await page.$eval("#stats", (s) => s.innerText.replace(/\s+/g, " "));
    check(/달라짐 0 왼쪽만 0 오른쪽만 0/.test(same), `compare HWPX ↔ HWP: ${same}`);
  }

  // Comparing with another file: a later version with one cell changed, and the same text in another format
  if (sample === "tables.docx" || sample === "sections.docx" || sample === "images.docx") {
    let file = path.join(dl, "sections.hwp"), want = "달라짐 0 왼쪽만 0 오른쪽만 0", cells = "";
    if (sample === "tables.docx") {
      const z = unzipSync(await readFile(path.join(root, "samples", sample)));
      z["word/document.xml"] = strToU8(strFromU8(z["word/document.xml"]).replace(">2-3<", ">바뀐 값<")
        // a look that only laying the pages over each other shows, and without any font: a cell turned black, thick lines gone
        .replace('w:fill="D0F0D0"', 'w:fill="000000"').replace(/w:val="single" w:sz="18"/g, 'w:val="nil"'));
      file = path.join(out, "수정본.docx"); want = "달라짐 1 왼쪽만 0 오른쪽만 0"; cells = "2-3|바뀐 값";
      await writeFile(file, zipSync(z));
    }
    if (sample === "images.docx") { // one picture replaced, the others only stored as different files (bytes after the end)
      const z = unzipSync(await readFile(path.join(root, "samples", sample)));
      for (const n of Object.keys(z)) if (n.startsWith("word/media/")) z[n] = new Uint8Array([...z[n], 0, 0]);
      z["word/media/image3.jpeg"] = z["word/media/image4.jpeg"];
      file = path.join(out, "그림 수정본.docx"); want = "달라짐 1 왼쪽만 0 오른쪽만 0"; cells = "그림|그림"; // the third picture, 45% down the page
      await writeFile(file, zipSync(z));
    }
    await page.$eval("#stats", (s) => { s.innerHTML = ""; });
    await (await page.$("#other")).uploadFile(file);
    await page.waitForFunction(() => document.querySelectorAll("#stats .chip").length === 4 && document.getElementById("busy").hidden, { timeout: 30000 });
    if (cells) {
      await page.waitForFunction(() => document.querySelector("#paneL .mark") && !document.getElementById("next").disabled, { timeout: 30000 });
      await page.click("#next");
      const seen = await page.$$eval(".paper .focus", (es) => es.length === 2 && es.every((e) => { const r = e.getBoundingClientRect(), p = e.closest("article").getBoundingClientRect(); return e.matches(".sheet > .mark") && r.width > 5 && (e.title !== "그림" || [...document.querySelectorAll("#paneL .mark, #paneR .mark")].length === 2 && Math.abs(parseFloat(e.style.top) - 45) < 3) && r.top >= p.top && r.top < p.bottom; }));
      if (shots) await page.screenshot({ path: path.join(out, `${sample}-marked.png`) });
      check(seen, "next difference: the changed place is in view on both sides");
    }
    const got = await page.evaluate(() => ({ stats: document.getElementById("stats").innerText.replace(/\s+/g, " "), right: document.getElementById("right").selectedOptions[0].text, cells: [...document.querySelectorAll(".paper .modified")].map((e) => e.title).join("|") }));
    if (sample === "tables.docx") { // lines gone on the right are red, the cell black there is blue, and the next difference finds its page; none with itself
      const next = async () => {
        await page.$eval("#toast", (t) => { t.hidden = true; });
        await page.waitForFunction(() => document.querySelector(".over") && !document.getElementById("next").disabled, { timeout: 60000 });
        await page.click("#next");
        await page.waitForFunction(() => !document.getElementById("next").disabled, { timeout: 60000 });
        return page.$eval("#toast", (t) => (t.hidden ? "" : t.textContent));
      };
      await page.click("#cmp-over");
      const differs = await next(), box = await (await page.$("#paneL")).screenshot({ encoding: "base64" });
      const ink = await page.evaluate(async (b64) => {
        const img = await createImageBitmap(await (await fetch(`data:image/png;base64,${b64}`)).blob()), c = new OffscreenCanvas(img.width, img.height).getContext("2d");
        c.drawImage(img, 0, 0);
        const d = c.getImageData(0, 0, img.width, img.height).data, n = { red: 0, blue: 0, black: 0 };
        for (let i = 0; i < d.length; i += 4) { const [r, g, b] = d.subarray(i, i + 3); if (r > 150 && b < 90) n.red++; else if (b > 150 && r < 90) n.blue++; else if (r + g + b < 120) n.black++; }
        return n;
      }, box);
      if (shots) await page.screenshot({ path: path.join(out, "tables-over.png") });
      await page.select("#right", "original");
      const alike = await next();
      check(!differs && ink.red > 300 && ink.blue > 300 && ink.black > 50 && alike.includes("없습니다"), `over each other: changed look ${JSON.stringify(ink)}, with itself "${alike}"`);
    }
    check(got.stats.includes(want) && got.right === path.basename(file) && got.cells === cells, `compare with ${got.right}: ${got.stats}, marked "${got.cells}"`);
  }

  // A later version with a page more at the front: that page stands alone, the others lie over their own
  if (sample === "pages.docx") {
    const z = unzipSync(await readFile(path.join(root, "samples", sample))), file = path.join(out, "쪽 늘린 수정본.docx");
    z["word/document.xml"] = strToU8(strFromU8(z["word/document.xml"]).replace("<w:body>", '<w:body><w:p><w:r><w:t>새로 넣은 첫 쪽</w:t></w:r></w:p><w:p><w:r><w:br w:type="page"/></w:r></w:p>'));
    await writeFile(file, zipSync(z));
    await (await page.$("#other")).uploadFile(file);
    await page.waitForFunction(() => document.getElementById("right").value === "other" && document.getElementById("busy").hidden, { timeout: 30000 });
    await page.click("#cmp-over");
    await page.waitForFunction(() => document.querySelector(".over img")?.naturalWidth && !document.getElementById("next").disabled, { timeout: 60000 }).catch(() => {});
    const rows = await page.$$eval("#paneL > .over", (es) => es.map((e) => [e.querySelector(".l img"), e.querySelector(".r img")].map((i) => (i ? parseInt(i.alt) : 0)).join("/")));
    const said = await page.$$eval("#paneL > .pair", (es) => es.map((e) => e.textContent));
    if (shots) await page.screenshot({ path: path.join(out, "pages-over.png") });
    check(rows.length > 2 && rows[0] === "0/1" && rows.slice(1).every((r, i) => r === `${i + 1}/${i + 2}`) && said.length === rows.length && said[0].includes("오른쪽에만"), `over each other with a page more: ${rows.join(" ")}, "${said[0]}"`);
    // The new text is marked on its page, on the right only, and the left goes to the place before it
    await page.click("#cmp-blocks");
    await page.waitForFunction(() => document.getElementById("cmpnote").textContent.includes("쪽 위에 표시"), { timeout: 60000 }).catch(() => {});
    const marks = await page.$$eval(".mark", (es) => es.map((e) => `${e.closest("article").id} ${e.className} ${e.title} ${[...e.closest("article").children].indexOf(e.parentNode)}`).join("|"));
    check(marks === "paneR mark added 새로 넣은 첫 쪽 0", `differences on the pages: ${marks}`);
  }

  // Validate the downloaded files outside the browser
  for (const f of await readdir(dl)) {
    const bytes = await readFile(path.join(dl, f));
    const buf = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
    if (f.endsWith(".hwpx")) {
      const v = await validateHwpx(bytes);
      check(v.ok, `download ${f}: validateHwpx ${v.ok ? "ok" : JSON.stringify(v.issues).slice(0, 200)}`);
    }
    if (f.endsWith(".hwp")) {
      const r = await parse(buf);
      check(r.success && r.fileType === "hwp" && r.blocks.length > 0, `download ${f}: reparses as ${r.fileType}, ${r.blocks?.length} blocks`);
    }
    if (f.endsWith(".docx") || f.endsWith(".hwpx")) {
      const r = await parse(buf);
      check(r.success && r.blocks.length > 0, `download ${f}: reparses as ${r.fileType}, ${r.blocks?.length} blocks`);
      // HWP/HWPX -> DOCX keeps formatting: alignment, several font sizes, and tables inside cells
      if (sample.startsWith("numbering") && f.endsWith(".docx")) {
        // Hangul automatic numbers, outline numbers and bullets are written into the text
        const texts = r.blocks.map((b) => `${b.type}:${b.text}`);
        const ok = ["heading:2. 둘째 개요", "paragraph:3. 번호 셋", "paragraph:● 글머리 나"].every((t) => texts.includes(t));
        check(ok && /달라짐 0 왼쪽만 0 오른쪽만 0/.test(stats), `download ${f}: keeps outline/paragraph numbers and bullets (${ok}), compare equal`);
      } else if (sample === "objects.hwpx" && f.endsWith(".docx")) {
        const xml = strFromU8(unzipSync(bytes)["word/document.xml"]);
        const order = ["묶음 왼쪽 글상자", "묶음 오른쪽 글상자", "표보다 위에 있는 글", "표 왼쪽", "표 아래 설명글", "⑩", "성명: ", "떠 있는 상자"].map((t) => whole(xml).indexOf(t));
        const inOrder = order.every((p, i) => p > (order[i - 1] ?? 0));
        const scripts = /"superscript"\/>(?:(?!<w:t[ >]).)*<w:t[^>]*>2</.test(xml) && /"subscript"\/>(?:(?!<w:t[ >]).)*<w:t[^>]*>2</.test(xml);
        check(inOrder && scripts && !xml.includes("입력하세요"), `download ${f}: group, caption and composed characters in order (${inOrder}), super/subscript (${scripts}), no form field prompt`);
        const drawings = xml.match(/<w:drawing>[\s\S]*?<\/w:drawing>/g) || [], one = (...res) => drawings.some((d) => res.every((x) => x.test(d)));
        const grouped = one(/<wp:inline /, /<wpg:wgp>/, /<a:off x="2159000" y="0"/, /묶음 오른쪽 글상자/); // 17000 HWPUNIT from the left
        const floats = one(/<wp:positionH relativeFrom="column"><wp:posOffset>254000</, /prst="roundRect"/, /D0F0D0/, /떠 있는 상자/) && one(/prst="ellipse"/) && one(/<a:custGeom>/) && one(/prst="line"/, /<a:tailEnd type="triangle"/);
        check(drawings.length === 5 && grouped && floats, `download ${f}: ${drawings.length} drawings, group (${grouped}), floating shapes (${floats})`);
      } else if (sample === "notes.hwpx" && f.endsWith(".docx")) {
        const z = unzipSync(bytes), part = (re) => Object.keys(z).filter((n) => re.test(n)).map((n) => whole(strFromU8(z[n]))).join("");
        const header = part(/word\/header\d+\.xml$/).includes("2026년 사업 보고서");
        const number = /<w:instrText[^>]*>\s*PAGE\b/.test(part(/word\/footer\d+\.xml$/));
        const notes = part(/word\/footnotes\.xml$/).includes("둘째 각주입니다.") && part(/word\/endnotes\.xml$/).includes("미주입니다.");
        const refs = (part(/word\/document\.xml$/).match(/<w:(footnote|endnote)Reference /g) || []).length;
        check(header && number && notes && refs === 3, `download ${f}: header (${header}), page number (${number}), notes (${notes}), ${refs} note marks`);
      } else if (sample === "pictures.hwpx" && f.endsWith(".docx")) {
        // pictures of one paragraph stay in one paragraph: two inline, three in a cell, two floating 120 pt apart.
        // The last two paragraphs have pictures among their text
        const paras = strFromU8(unzipSync(bytes)["word/document.xml"]).split("<w:p>").filter((p) => p.includes("<w:drawing>"));
        const counts = paras.map((p) => p.split("<w:drawing>").length - 1);
        const apart = /<w:tab w:val="left" w:pos="2600"\/>/.test(paras[2]) && /<w:ind w:left="200"\/>/.test(paras[2]);
        const order = (p) => p.replace(/<w:drawing>[\s\S]*?<\/w:drawing>/g, "[]").replace(/<[^>]+>/g, "").replace(/\s+/g, "");
        const inText = /^문장가운데에\[\]그림이.*뒤쪽에도\[\]작은/.test(order(paras[3])) && order(paras[4]) === "[]그림으로시작하는문단" && paras.slice(3).every((p) => p.includes('w:lineRule="atLeast"'));
        check(counts.join() === "2,3,2,2,1" && apart && inText, `download ${f}: pictures side by side (${counts}), floating ones keep their distance (${apart}), in the text (${inText})`);
      } else if (sample === "tabs.hwpx" && f.endsWith(".docx")) {
        const xml = strFromU8(unzipSync(bytes)["word/document.xml"]);
        const of = (text) => whole(xml).split("<w:p>").find((p) => p.includes(text)) || "";
        const stops = (text) => [...of(text).matchAll(/<w:tab w:val="(\w+)" w:pos="(\d+)"(?: w:leader="(\w+)")?/g)].map((m) => m.slice(1).filter(Boolean).join(" ")).join(", ");
        const got = ["제1장", "제2장", "내어쓰기", "담당", "기본", "왼쪽 글"].map(stops);
        // past the edge of the text (8504): pulled back to it, less the right indent; none: the default step
        const want = ["right 8504 dot", "right 8104 dot", "left 1600", "left 1200, center 6000 hyphen", "", "right 8504"];
        const step = strFromU8(unzipSync(bytes)["word/settings.xml"]).includes('<w:defaultTabStop w:val="800"/>'), hanging = /w:hanging/.test(of("내어쓰기"));
        check(JSON.stringify(got) === JSON.stringify(want) && step && !hanging, `download ${f}: tab stops ${got.join(" / ")}, default step (${step}), no hanging indent in the way (${!hanging})`);
      } else if (sample === "sections.hwpx" && f.endsWith(".docx")) {
        // header, page number format, new number and orientation on the first page of each Word section
        // (pages 1, 2-3, 4-5, 6, 7); what Hangul prints on each is in samples/NOTICE.md
        const z = unzipSync(bytes), xml = strFromU8(z["word/document.xml"]), rels = strFromU8(z["word/_rels/document.xml.rels"]);
        const story = (sect, kind, type) => {
          const id = new RegExp(`<w:${kind}Reference [^>]*>`, "g"), ref = (sect.match(id) || []).find((r) => r.includes(`w:type="${type}"`));
          const rel = ref && (rels.match(/<Relationship [^>]*>/g) || []).find((r) => r.includes(`Id="${/r:id="([^"]+)"/.exec(ref)[1]}"`));
          return rel ? strFromU8(z["word/" + /Target="([^"]+)"/.exec(rel)[1]]) : "";
        };
        const got = (xml.match(/<w:sectPr[\s\S]*?<\/w:sectPr>/g) || []).map((s) => {
          const type = /<w:titlePg\/>/.test(s) ? "first" : "default";
          return [/본문 머리말|앞부분 머리말/.exec(whole(story(s, "header", type)))?.[0] || "-", /\bPAGE\b/.test(story(s, "footer", type)) ? /<w:pgNumType[^>]*w:fmt="(\w+)"/.exec(s)[1] : "-", /w:start="(\d+)"/.exec(s)?.[1] || "", +/w:w="(\d+)"/.exec(s)[1] > +/w:h="(\d+)"/.exec(s)[1] ? "가로" : "세로"].join(" ");
        });
        const want = ["- -  세로", "앞부분 머리말 -  세로", "본문 머리말 decimal 1 세로", "본문 머리말 decimal  가로", "본문 머리말 decimal  세로"];
        const third = /\bPAGE\b/.test(story(xml.match(/<w:sectPr[\s\S]*?<\/w:sectPr>/g)[1], "footer", "default")); // hidden on page 2 only
        check(JSON.stringify(got) === JSON.stringify(want) && third, `download ${f}: sections ${got.join(" / ")}, number back on page 3 (${third})`);
      } else if (!sample.endsWith(".docx") && f.endsWith(".docx")) {
        const xml = strFromU8(unzipSync(bytes)["word/document.xml"]);
        const aligned = /<w:jc w:val="(center|right|both)"\/>/.test(xml);
        const sizes = new Set([...xml.matchAll(/<w:sz w:val="(\d+)"\/>/g)].map((m) => m[1])).size;
        const nested = /<w:tc>(?:(?!<\/w:tc>)[\s\S])*<w:tbl>/.test(xml);
        check(aligned && sizes > 1 && nested, `download ${f}: keeps alignment (${aligned}), ${sizes} font sizes, nested tables (${nested})`);
        if (sample.startsWith("licbyl")) {
          // Columns only merged cells use, and the fixed row height that would cut off a wrapped line
          const row = xml.slice(xml.lastIndexOf("<w:tr>", xml.indexOf("소요시간")), xml.indexOf("소요시간"));
          const cells = [...row.matchAll(/<w:tcW [^>]*w:w="(\d+)"/g)].map((m) => +m[1]);
          const height = +/<w:trHeight w:val="(\d+)" w:hRule="exact"/.exec(row)?.[1];
          const widow = /<w:pPrDefault>.*<w:widowControl w:val="false"\/>/.test(strFromU8(unzipSync(bytes)["word/styles.xml"]));
          check(cells.length > 1 && cells.every((w) => Math.abs(w - 3200) < 60) && height > 1800 && height < 1901 && widow, `download ${f}: merged cell widths (${cells}), row height (${height}), no widow control (${widow})`);
        }
      }
      // DOCX -> HWPX keeps run formatting and sizes (sample.docx has a bold run and a 14 pt heading)
      if (sample.endsWith(".docx") && f.endsWith(".hwpx")) {
        // from the file itself: kordoc reports no spans for a paragraph with a footnote
        const boldIds = new Set([...strFromU8(unzipSync(bytes)["Contents/header.xml"]).matchAll(/<hh:charPr id="(\d+)"(?:(?!<\/hh:charPr>)[\s\S])*<hh:bold\/>/g)].map((m) => m[1]));
        const bold = strFromU8(unzipSync(bytes)["Contents/section0.xml"]).split("<hp:p ").some((p) => {
          const runs = [...p.matchAll(/<hp:run charPrIDRef="(\d+)"><hp:t>[^<]/g)].map((m) => boldIds.has(m[1]));
          return runs.includes(true) && runs.includes(false);
        });
        const sized = sample === "tabs.docx" || r.blocks.some((b) => b.type === "heading" && b.style?.fontSize !== 10); // no headings there
        check(bold && sized, `download ${f}: keeps run-level bold (${bold}) and font sizes (${sized})`);
        const z = unzipSync(bytes), xml = strFromU8(z["Contents/section0.xml"]);
        // Hangul's body starts at top + header, so the two must add up to Word's top margin
        const m = /<hp:margin header="(\d+)" footer="(\d+)"[^>]* top="(\d+)" bottom="(\d+)"/.exec(xml);
        const mar = /<w:pgMar [^>]*>/.exec(strFromU8(unzipSync(await readFile(path.join(root, "samples", sample)))["word/document.xml"]))[0];
        const tw = (k) => +new RegExp(`w:${k}="(\\d+)"`).exec(mar)[1] * 5;
        // a header taller than its margin pushes the body: 720 + 4 lines of 13 pt
        // and so does the footer of notes.docx, by 4.6 pt (measured in Word). The bottom also gives up what the last line lacks (pageRest)
        // the cover of sections.docx has no header, but its default indent disagrees with itself (10/100 of a letter, 2 pt), which makes Word keep a line for one
        const top = sample === "spacing.docx" ? (720 + 4 * 260) * 5 : sample === "sections.docx" ? 851 * 5 + 1301 : tw("top"), bottom = sample === "notes.docx" ? 7660 : tw("bottom");
        check(Math.abs(+m[1] + +m[3] - top) <= 10 && +m[2] + +m[4] >= bottom - 10 && +m[2] + +m[4] <= bottom + 1500, // within 0.1 pt
           `download ${f}: page margins match Word`);
        if (sample === "tabs.docx") {
          const head = strFromU8(z["Contents/header.xml"]);
          const stops = (text) => {
            const para = /paraPrIDRef="(\d+)"/.exec(xml.split("<hp:p ").find((p) => p.includes(text)))[1];
            const tab = new RegExp(`<hh:paraPr id="${para}" tabPrIDRef="(\\d+)"`).exec(head)[1];
            const items = new RegExp(`<hh:tabPr id="${tab}"[^>]*?(?:/>|>([\\s\\S]*?)</hh:tabPr>)`).exec(head)[1] || "";
            return [...items.matchAll(/pos="(\d+)" type="(\w+)" leader="(\w+)" unit/g)].map((m) => m.slice(1).join(" ")).join(", ");
          };
          const got = ["왼쪽 머리말", "제1장", "부록", "내어쓰기", "금액"].map(stops);
          const want = ["22565 CENTER NONE, 45130 RIGHT NONE", "45130 RIGHT DASH", "20000 LEFT NONE", "5000 LEFT NONE", "30000 DECIMAL DOT"];
          check(JSON.stringify(got) === JSON.stringify(want) && /tabStopVal="4000"/.test(xml), `download ${f}: tab stops ${got.join(" / ")}`);
        }
        if (sample === "sections.docx") {
          // what Word prints: cover, i-ii, 1-2 (nothing on the first; a continuous section joins), landscape 3, 4 without header
          const names = Object.keys(z).filter((n) => /^Contents\/section\d+\.xml$/.test(n)).sort(), hpf = strFromU8(z["Contents/content.hpf"]);
          const got = names.map((n) => {
            const x = strFromU8(z[n]), story = (k) => new RegExp(`<hp:${k} [\\s\\S]*?</hp:${k}>`).exec(x)?.[0];
            const h = story("header"), f = story("footer");
            return [h ? /<hp:t>([^<]+)/.exec(h)?.[1] || "비움" : "-", f ? /numType="PAGE"><hp:autoNumFormat type="(\w+)"/.exec(f)[1] : "-", /<hp:startNum [^>]*?page="(\d+)"/.exec(x)[1],
              /hideFirstHeader="1" hideFirstFooter="1"/.test(x) ? "첫쪽숨김" : "", /landscape="NARROWLY"/.test(x) ? "가로" : "세로", /<hp:p [^>]*>/.exec(x)[0].includes("pageBreak") ? "쪽나눔" : ""].filter(Boolean).join(" ");
          });
          const want = ["- - 0 세로", "앞부분 머리말 ROMAN_SMALL 1 세로", "본문 머리말 DIGIT 1 첫쪽숨김 세로", "본문 머리말 DIGIT 0 가로", "비움 DIGIT 0 세로"];
          const listed = names.every((_, i) => hpf.includes(`id="section${i}"`) && hpf.includes(`idref="section${i}"`)) && strFromU8(z["Contents/header.xml"]).includes(`secCnt="${names.length}"`);
          const table = /<hp:sz width="69790"/.test(strFromU8(z[names[3]])); // as wide as the landscape page allows
          check(JSON.stringify(got) === JSON.stringify(want) && listed && table, `download ${f}: sections ${got.join(" / ")}, listed (${listed}), wide table (${table})`);
        }
        if (sample === "sections.docx") {
          // line heights as Word draws them: an empty line takes the Latin font (Arial 1.15), Korean text keeps the inherited Korean font (바탕 1.3)
          const x = strFromU8(z["Contents/section4.xml"]), h = strFromU8(z["Contents/header.xml"]);
          const at = x.indexOf("영문 글꼴만"), para = [...x.slice(0, at).matchAll(/<hp:p paraPrIDRef="(\d+)"/g)].slice(-2).map((m) => m[1]);
          const lines = para.map((id) => +/<hh:lineSpacing type="PERCENT" value="(\d+)"/.exec(new RegExp(`<hh:paraPr id="${id}"[\\s\\S]*?</hh:paraPr>`).exec(h)[0])?.[1]);
          const font = +/<hh:fontRef hangul="(\d+)"/.exec(new RegExp(`<hh:charPr id="${/.*charPrIDRef="(\d+)"/s.exec(x.slice(0, at))[1]}"[\\s\\S]*?</hh:charPr>`).exec(h)[0])[1];
          const face = [.../<hh:fontface lang="HANGUL"[\s\S]*?<\/hh:fontface>/.exec(h)[0].matchAll(/ face="([^"]*)"/g)][font]?.[1];
          check(lines.join() === "115,130" && face === "바탕", `download ${f}: line heights ${lines}, Korean font ${face}`);
        }
        if (sample === "pages.docx") {
          const h = strFromU8(z["Contents/header.xml"]);
          const keep = (text) => {
            const id = [...xml.slice(0, xml.indexOf(text)).matchAll(/<hp:p paraPrIDRef="(\d+)"/g)].pop()[1];
            return /widowOrphan="(\d)" keepWithNext="(\d)"/.exec(new RegExp(`<hh:paraPr id="${id}"[\\s\\S]*?</hh:paraPr>`).exec(h)[0]).slice(1).join("");
          };
          const got = [keep("쪽 끝에 홀로"), keep("제목은 이 문단과")].join();
          // rows kept whole; one row in the line of text; breakable. 28.7 pt + 6 pt padding + 0.5 pt border = 35.2 pt
          const tables = [...xml.matchAll(/<hp:tbl [^>]*pageBreak="(\w+)"[\s\S]*?treatAsChar="(\d)"/g)].map((m) => m[1] + m[2]).join();
          const row = xml.includes('height="3520"/>'), foot = +m[2] + +m[4]; // the line's 13 pt for 10 pt of text
          check(got === "11,10" && tables === "TABLE0,TABLE1,CELL0" && row && Math.abs(foot - 7500) <= 10, `download ${f}: keep ${got}, tables ${tables}, row height (${row}), bottom ${foot}`);
        }
        if (sample === "spacing.docx") {
          const head = strFromU8(z["Contents/header.xml"]);
          const paras = xml.split("<hp:p ").slice(1), at = (t) => paras.findIndex((p) => p.includes(t));
          const shape = (kind, id) => new RegExp(`<hh:${kind} id="${id}"[\\s\\S]*?</hh:${kind}>`).exec(head)[0];
          const run = (t) => shape("charPr", new RegExp(`charPrIDRef="(\\d+)"><hp:t>${t}`).exec(xml)[1]);
          const para = (t) => shape("paraPr", /paraPrIDRef="(\d+)"/.exec(paras[at(t)])[1]);
          const prev = (t) => +/<hc:prev value="(\d+)"/.exec(para(t))[1];
          // 0.5 and 1 pt of 10 pt, 80 % wide
          const letters = /<hh:spacing hangul="-5"/.test(run("좁힌")) && /<hh:spacing hangul="10"/.test(run("넓힌")) && /<hh:ratio hangul="80"/.test(run("줄인"));
          const breaks = /breakNonLatinWord="KEEP_WORD"/.test(para("한글과 워드는")) && /breakNonLatinWord="BREAK_WORD"/.test(para("어절 단위"));
          const pages = [at("쪽 나눔 뒤"), at("구역 뒤")].every((i) => /^[^>]*pageBreak="1"/.test(paras[i])) && (xml.match(/ pageBreak="1"/g) || []).length === 2;
          // 14 pt, all of it after the paragraph above, where it goes away at the end of a page; dropped; kept
          const above = +/<hc:next value="(\d+)"/.exec(shape("paraPr", /paraPrIDRef="(\d+)"/.exec(paras[at("자동 간격 문단") - 1])[1]))[1];
          const space = [above, prev("자동 간격 문단"), prev("쪽 나눔 뒤"), prev("구역 뒤")].join();
          check(letters && breaks && pages && space === "1400,0,0,2400", `download ${f}: letter spacing and width (${letters}), word breaking (${breaks}), page and section breaks (${pages}), spacing (${space})`);
        }
        if (sample === "notes.docx") {
          const header = /<hp:header [^>]*applyPageType="BOTH">(?:(?!<\/hp:header>)[\s\S])*2026년 사업 보고서/.test(xml);
          const number = /<hp:footer (?:(?!<\/hp:footer>)[\s\S])*numType="PAGE"/.test(xml);
          const foot = (xml.match(/<hp:footNote /g) || []).length, end = (xml.match(/<hp:endNote /g) || []).length;
          check(header && number && foot === 2 && end === 1, `download ${f}: header (${header}), page number (${number}), ${foot} footnotes, ${end} endnote`);
        }
        const odd = strFromU8(z["Contents/header.xml"]).match(/Border type="\w+" width="\d+ mm"/g); // Hangul reads "2 mm" as the thinnest line, it wants "2.0 mm"
        check(!odd, `download ${f}: border widths Hangul can read${odd ? ": " + odd[0] : ""}`);
        if (sample.endsWith(".docx")) check(!/ textOffset="[^0]/.test(strFromU8(z["Contents/header.xml"])), `download ${f}: headings start at the left edge`);
        if (sample === "tables.docx") {
          // borders and background Hangul will draw for the cell with this text
          const fills = new Map([...strFromU8(z["Contents/header.xml"]).matchAll(/<hh:borderFill id="(\d+)"[\s\S]*?<\/hh:borderFill>/g)].map((m) => [m[1], m[0]]));
          const cells = (text) => xml.split("<hp:tc ").slice(1).filter((c) => c.includes(`<hp:t>${text}</hp:t>`)).map((c) => fills.get(/borderFillIDRef="(\d+)"/.exec(c)[1]));
          const has = (cell, side, type, more = "") => new RegExp(`<hh:${side}Border type="${type}"${more}`).test(cell);
          const face = (cell) => /faceColor="([^"]+)"/.exec(cell)?.[1];
          const [styled, direct, plain] = cells("1-1");
          const style = face(styled) === "#156082" && face(cells("2-2")[0]) === "#C1E4F5" && !face(cells("3-2")[0]);
          const shade = face(direct) === "#FFE0C0" && face(cells("2-1")[1]) === "#D0F0D0";
          const lines = has(direct, "top", "SOLID", ' width="0.[78] mm"') && has(direct, "left", "NONE") && has(cells("3-2")[1], "bottom", "DOUBLE_SLIM", '[^>]*color="#FF0000"') && has(cells("2-3")[1], "bottom", "DOT") && has(cells("3-3")[1], "top", "DOT");
          const none = ["left", "right", "top", "bottom"].every((s) => has(plain, s, "NONE"));
          check(style && shade && lines && none, `download ${f}: table style (${style}), cell shading (${shade}), borders (${lines}), borderless table (${none})`);
        }
        if (sample === "shapes.docx") {
          const groups = xml.match(/<hp:container [\s\S]*?<\/hp:container>/g) || [], count = (tag) => xml.split(`<hp:${tag} `).length - 1;
          const place = (text) => { const r = xml.split(/(?=<hp:(?:rect|ellipse) )/).find((x) => x.includes(`<hp:t>${text}</hp:t>`)); return /<hp:offset x="(\d+)" y="(\d+)"/.exec(r).slice(1).join(); };
          const flow = place("접수") === "0,0" && place("검토") === "13000,0" && place("완료") === "26000,0" && groups[0].split('tailStyle="ARROW"').length === 3;
          const nested = /<hp:offset x="9000" y="0"\/><hp:orgSz width="7500" height="6000"\/>/.test(groups[1]) && !/<hp:container [^>]*groupLevel="1"/.test(xml);
          const flipped = /<hc:pt x="4000" y="0"\/><hc:pt x="0" y="4000"\/><hc:pt x="4000" y="4000"\/><hc:pt x="4000" y="0"\/>/.test(groups[3]); // the right angle now on the right
          const open = xml.includes('<hc:pt x="0" y="0"/><hc:pt x="4000" y="0"/><hc:pt x="4000" y="5000"/><hc:pt x="8000" y="5000"/><hp:sz'), dashed = /style="DOT"[^>]*headStyle="ARROW"/.test(xml);
          check(groups.length === 4 && flow && nested && flipped && open && dashed && count("ellipse") === 4 && count("line") === 4, `download ${f}: ${groups.length} groups, flow chart (${flow}), group in a group (${nested}), flipped (${flipped}), line with corners (${open}), dashes (${dashed}), ${count("ellipse")} ellipses, ${count("line")} lines, ${count("polygon")} polygons`);
        }
        if (sample === "boxes.docx") {
          const sup = new Set([...strFromU8(z["Contents/header.xml"]).matchAll(/<hh:charPr id="(\d+)"(?:(?!<\/hh:charPr>)[\s\S])*<hh:supscript\/>/g)].map((m) => m[1]));
          check(sup.has(/charPrIDRef="(\d+)"><hp:t>위첨자/.exec(xml)?.[1]), `download ${f}: superscript`);
          const rects = xml.match(/<hp:rect [\s\S]*?<\/hp:rect>/g) || [];
          const floating = rects.some((r) => r.includes("둘째 줄") && /textWrap="SQUARE"/.test(r) && /horzAlign="RIGHT"/.test(r) && r.includes('faceColor="#D0F0D0"') && /<hp:lineShape color="#FF0000" width="150"/.test(r));
          const inline = rects.some((r) => r.includes("줄 안에") && /treatAsChar="1"/.test(r));
          const header = strFromU8(z["Contents/header.xml"]);
          const paraOf = (text) => new RegExp(`<hh:paraPr id="${/paraPrIDRef="(\d+)"/.exec(xml.split("<hp:p ").find((p) => p.includes(text)))[1]}"[\\s\\S]*?</hh:paraPr>`).exec(header)[0];
          const fillOf = (text) => new RegExp(`<hh:borderFill id="${/<hh:border borderFillIDRef="(\d+)"/.exec(paraOf(text))[1]}"[\\s\\S]*?</hh:borderFill>`).exec(header)[0];
          const under = /bottomBorder type="SOLID"[^>]*color="#0070C0"/.test(fillOf("아래 선이"));
          const box = /faceColor="#FFF2CC"/.test(fillOf("상자로 묶은 첫")) && /connect="1"/.test(paraOf("상자로 묶은 둘째")) && /connect="0"/.test(paraOf("아래 선이"));
          check(rects.length === 2 && floating && inline && under && box, `download ${f}: ${rects.length} text boxes, floating (${floating}), inline (${inline}), line under paragraph (${under}), boxed paragraphs (${box})`);
        }
        if (sample === "sample.docx") {
          // the 24 pt before "3. 추진 일정" sits below the table; list items keep no space between them
          const paras = new Map([...strFromU8(z["Contents/header.xml"]).matchAll(/<hh:paraPr id="(\d+)"[\s\S]*?<\/hh:paraPr>/g)].map((m) => [m[1], m[0]]));
          const of = (text) => paras.get(/paraPrIDRef="(\d+)"/.exec(xml.split("<hp:p ").find((p) => p.includes(text)))[1]);
          const next = (text) => +/<hc:next value="(\d+)"/.exec(of(text))[1];
          const gap = /<hp:outMargin left="0" right="0" top="0" bottom="2400"\/>/.test(xml);
          const list = next("지역 주민의") === 0 && next("공공 공간") > 0;
          const lines = !/type="PERCENT" value="160"/.test(of("추진 배경"));
          check(gap && list && lines, `download ${f}: space below table (${gap}), list spacing (${list}), line height by font (${lines})`);
        }
        if (sample === "images.docx") {
          // one-row table around a picture sits in the line, other tables float
          const inLine = [...xml.matchAll(/<hp:tbl [^>]*rowCnt="(\d+)"[\s\S]*?<hp:pos treatAsChar="(\d)"[\s\S]*?<\/hp:tbl>/g)].map((m) => m[2] === (m[1] === "1" && m[0].includes("<hp:pic ") ? "1" : "0"));
          check(inLine.length > 0 && inLine.every(Boolean), `download ${f}: picture table keeps its place in the text`);
          const pics = xml.match(/<hp:pic [\s\S]*?<\/hp:pic>/g) || [];
          const stored = pics.every((p) => { const id = /binaryItemIDRef="(\w+)"/.exec(p)[1]; return Object.keys(z).some((n) => n.startsWith(`BinData/${id}.`) && z[n].length); });
          const sized = pics.some((p) => p.includes('<hp:curSz width="30000" height="15000"/>')); // 300 x 150 pt
          const cropped = pics.some((p) => { const [, l, w] = /<hp:imgClip left="(\d+)" right="(\d+)"/.exec(p); return +l > 0 && Math.abs(+w - 2 * l) <= 1; });
          const floating = pics.some((p) => /textWrap="SQUARE"/.test(p) && /treatAsChar="0"/.test(p) && /horzAlign="RIGHT"/.test(p));
          const inCell = /<hp:tc (?:(?!<\/hp:tc>)[\s\S])*<hp:pic /.test(xml);
          // in the picture's own pixels, 75 to one: HWP files made from this need it
          const units = pics.every((p) => { const [, w, h] = /<hp:imgDim dimwidth="(\d+)" dimheight="(\d+)"/.exec(p); return w % 75 === 0 && h % 75 === 0; });
          check(units, `download ${f}: picture clips count in pixels`);
          check(pics.length === 5 && stored && sized && cropped && floating && inCell, `download ${f}: ${pics.length} pictures, stored (${stored}), size (${sized}), crop (${cropped}), floating (${floating}), in cell (${inCell})`);
        }
      }
    }
  }
  await page.click("#mode-single");
}

if (shard) await finish(); // the rest does not depend on the samples: once is enough

// Page drawings: 6️⃣ in one text, or the digit and its frame come out side by side; bold letters once in what is printed
{
  const file = path.join(out, "이모지.docx");
  await writeFile(file, zipSync({ "word/document.xml": strToU8("<w:document><w:body><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>6\ufe0f\u20e3 교시</w:t></w:r></w:p></w:body></w:document>") }));
  await (await page.$("#file")).uploadFile(file);
  await page.waitForFunction(() => document.getElementById("docname").textContent === "이모지.docx" && document.getElementById("busy").hidden, { timeout: 60000 });
  await page.click('#tabs [data-key="hwpx"]');
  await page.evaluate(() => { window.print = () => { window.asked = document.title; }; window.asked = null; });
  await page.click("#print");
  await page.waitForFunction(() => window.asked, { timeout: 60000 }).catch(() => {});
  const svg = await page.evaluate(async () => { const img = document.querySelector("#sheets img"); return img ? (await fetch(img.src)).text() : ""; });
  await page.evaluate(() => dispatchEvent(new Event("afterprint")));
  check(svg.includes(">6\u20e3</text>"), "page drawing keeps a boxed digit together");
  check(svg.includes('font-weight="bold">6\u20e3<') && !/<text[^>]* stroke=/.test(svg), "printed bold letters are drawn once");
}

// Without the pages the differences are shown on the text alone
{
  noWasm = true;
  const plain = await browser.newPage();
  await plain.goto(page.url());
  await (await plain.$("#file")).uploadFile(path.join(root, "samples", "tables.docx"));
  await plain.waitForFunction(() => document.querySelector("#pane .blk") && document.getElementById("busy").hidden, { timeout: 60000 });
  await plain.click("#mode-compare");
  await plain.waitForFunction(() => document.querySelector("#paneL .blk"), { timeout: 30000 }).catch(() => {});
  await plain.click("#cmp-blocks");
  const flat = await plain.waitForFunction(() => document.querySelector("#paneL .blk") && document.querySelector("#paneR .blk") && document.querySelectorAll("#stats .chip").length === 4 && !document.querySelector("#compare .pages"), { timeout: 30000 }).then(() => true, () => false);
  check(flat, "differences without pages when those cannot be drawn");
  await plain.close();
  noWasm = false;
}

// Phones: every file can be chosen, a name without extension is no obstacle, KakaoTalk's browser gets a way out
{
  const phone = await browser.newPage();
  await phone.setUserAgent("Mozilla/5.0 (Linux; Android 14) Chrome/120.0 Mobile Safari/537.36 KAKAOTALK 10.0");
  await phone.setViewport({ width: 390, height: 800, isMobile: true, hasTouch: true });
  await phone.goto(page.url());
  check(await phone.evaluate(() => matchMedia("(pointer: coarse)").matches && !document.querySelector("input[accept]")), "a phone offers all files");
  check(await phone.$eval("#outside", (a) => !!a.offsetParent && a.href.startsWith("kakaotalk://web/openExternal?url=http")), "KakaoTalk is offered another browser");
  for (const [sample, ext] of [["textbox-nested.hwp", "hwp"], ["notes.hwpx", "hwpx"], ["sample.docx", "docx"]]) {
    const file = path.join(out, `이름만_${ext}`);
    await writeFile(file, await readFile(path.join(root, "samples", sample)));
    await (await phone.$("#file")).uploadFile(file);
    const ok = await phone.waitForFunction((n) => document.getElementById("docname").textContent === n && document.getElementById("busy").hidden, { timeout: 60000 }, `이름만_${ext}.${ext}`).then(() => true, () => false);
    check(ok, `${ext} without extension opens`);
  }
  const file = path.join(out, "그냥글");
  await writeFile(file, "HWP가 아닌 글");
  await (await phone.$("#file")).uploadFile(file);
  check(await phone.waitForFunction(() => document.getElementById("toast").textContent.includes("파일만 열 수"), { timeout: 5000 }).then(() => true, () => false), "another kind of file is refused");
  const broken = await readFile(path.join(root, "samples", "textbox-nested.hwp"));
  broken.fill(0xff, 64, 128);
  await writeFile(path.join(out, "깨짐.hwp"), broken);
  await (await phone.$("#file")).uploadFile(path.join(out, "깨짐.hwp"));
  check(await phone.waitForFunction(() => /오류가 발생했습니다: \w*Error: ./.test(document.getElementById("toast").textContent), { timeout: 5000 }).then(() => true, () => false), "an unexpected error tells its cause");
  // A GIF is a picture kordoc wants to convert with a package the browser build does not have
  const zip = unzipSync(await readFile(path.join(root, "samples", "pictures.hwpx")));
  const gif = Buffer.from("R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7", "base64");
  for (const n of Object.keys(zip)) if (n.startsWith("BinData/")) zip[n] = gif;
  await writeFile(path.join(out, "gif.hwpx"), zipSync(zip));
  await (await phone.$("#file")).uploadFile(path.join(out, "gif.hwpx"));
  check(await phone.waitForFunction(() => document.getElementById("docname").textContent === "gif.hwpx" && document.getElementById("busy").hidden, { timeout: 30000 }).then(() => true, () => false), "a document with GIF pictures opens");
  check(!(await phone.$eval("#warnings", (w) => w.textContent)).includes("sharp"), "no word about a missing package");
  await phone.close();
}
check(await page.$eval("#file", (i) => i.accept) === ".hwp,.hwpx,.docx" && await page.$eval("#inapp", (p) => p.hidden), "a PC still filters by extension");

// HWPX pictures: the size on the page counts, not what is left in curSz; borders come along, in the text and floating
{
  const zip = unzipSync(await readFile(path.join(root, "samples", "pictures.hwpx")));
  let made;
  const drawn = async (edit) => {
    const name = "Contents/section0.xml";
    const { data: bytes } = await hwpxToDocx(zipSync({ ...zip, [name]: strToU8(edit(strFromU8(zip[name]))) }));
    made = bytes;
    return strFromU8(unzipSync(bytes)["word/document.xml"]);
  };
  const sizes = (xml) => [...xml.matchAll(/<wp:extent cx="(\d+)" cy="(\d+)"/g)].map((m) => m[1] + "x" + m[2]).join();
  const plain = await drawn((x) => x);
  const line = '<hp:lineShape color="#1010B5" width="85" style="SOLID"/>';
  const odd = await drawn((x) => x.replace(/<hp:curSz [^>]*>/g, '<hp:curSz width="99999" height="88888"/>').replace(/<hp:imgRect>/g, line + "<hp:imgRect>"));
  const over = await drawn((x) => x.replace(/textWrap="\w+"/g, 'textWrap="BEHIND_TEXT"').replace(/treatAsChar="1"/g, 'treatAsChar="0"').replace(/<hp:imgRect>/g, line + "<hp:imgRect>"));
  const back = strFromU8(unzipSync((await docxToHwpx(made)).data)["Contents/section0.xml"]);
  check((back.match(/<hp:pic (?:(?!<\/hp:pic>)[\s\S])*?<hp:lineShape color="#1010B5" width="85"/g) || []).length === 10, "picture borders come back from DOCX");
  const borders = (xml) => (xml.match(/<a:ln w="10795">[\s\S]*?1010B5/g) || []).length;
  check(sizes(plain) && sizes(odd) === sizes(plain), `pictures keep their size on the page: ${sizes(odd)}`);
  const spaced = await drawn((x) => x.replace(/<\/hp:pic>/g, "</hp:pic><hp:t> </hp:t>"));
  const count = (xml) => xml.split("<w:p>").length - 1;
  check(count(spaced) === count(plain), `spaces after a picture leave no paragraph of their own (${count(spaced)} of ${count(plain)})`);
  check(borders(odd) === 10 && borders(over) === 10 && over.includes("<wp:anchor") && !borders(plain), `picture borders: ${borders(odd)} in the text, ${borders(over)} behind it`);
}

// A footer with a table and a picture: read differently from each format, yet no difference; real changes are found
{
  const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", rels = (x) => strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${x}</Relationships>`);
  const png = (px) => Buffer.from(px, "base64");
  const dot = png("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="), gif = png("R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7");
  const p = (x) => `<w:p>${x}</w:p>`, t = (x) => `<w:r><w:t xml:space="preserve">${x}</w:t></w:r>`, cell = (x) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${x}</w:tc>`;
  const pic = `<w:r><w:drawing><wp:inline><wp:extent cx="228600" cy="142875"/><a:graphic><a:graphicData uri="p"><pic:pic><pic:blipFill><a:blip r:embed="rId1"/></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="228600" cy="142875"/></a:xfrm></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
  const make = (name, media) => zipSync({
    "[Content_Types].xml": strToU8('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>'),
    "word/document.xml": strToU8(`<w:document xmlns:w="w" xmlns:r="${R}"><w:body>${p(t("본문"))}<w:sectPr><w:footerReference w:type="default" r:id="rId1"/></w:sectPr></w:body></w:document>`),
    "word/_rels/document.xml.rels": rels(`<Relationship Id="rId1" Type="${R}/footer" Target="footer1.xml"/>`),
    "word/footer1.xml": strToU8(`<w:ftr xmlns:w="w" xmlns:r="${R}" xmlns:wp="wp" xmlns:a="a" xmlns:pic="pic"><w:tbl><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell(p(pic + t(" " + name)))}${cell(p(t("첫 줄")) + p(t("둘째 줄")))}</w:tr></w:tbl>${p("")}</w:ftr>`),
    "word/_rels/footer1.xml.rels": rels(`<Relationship Id="rId1" Type="${R}/image" Target="media/image1.${media === gif ? "gif" : "png"}"/>`),
    [`word/media/image1.${media === gif ? "gif" : "png"}`]: media,
  });
  const read = async (b) => { const r = await parse(b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength), { layoutTables: "keep", keepTrailingEmptyCols: true }); if (r.fileType === "docx") applyDocxRuns(b, r.blocks, r.images); return r.blocks; };
  const docx = make("법제처", dot), was = await read(docx), hwpx = await read((await docxToHwpx(docx)).data);
  const count = async (b) => Object.values((await compareBlocks(b, hwpx)).stats).join();
  const got = [await count(was), await count(await read(make("법무부", dot))), await count(await read(make("법제처", gif)))];
  check(got[0] === "3,0,0,0" && got.slice(1).every((s) => s !== got[0]), `footer table and picture: same ${got[0]}, other text ${got[1]}, other picture ${got[2]}`);
}

// The start of cut-off data, as Node's zlib gives it: compressed, stored, more than a chunk
{
  const long = Buffer.from(Array.from({ length: 200000 }, (_, i) => (i * 7919) % 251)), noise = Buffer.from(Array.from({ length: 9000 }, (_, i) => (Math.imul(i, 2654435761) >>> 13) & 255));
  const opts = { finishFlush: 2 };
  const same = [long, noise].every((d) => [0, 6].every((level) => [["deflateRawSync", "inflateRawSync"], ["deflateSync", "inflateSync"]].every(([pack, open]) => {
    const z = zlib[pack](d, { level });
    return [z.subarray(0, 1024), z.subarray(0, z.length - 9), z].every((c) => zlib[open](c, opts).equals(Buffer.from(shim[open](c, opts))));
  })));
  check(same, "browser zlib unpacks cut-off data like Node");
}

// Small corrections: they end up in a new document, and nothing else changes
for (const [name, word, cell] of [["sample.docx", "추", "6"], ["notes.hwpx", "둘", null], ["textbox-nested.hwp", "글", null]]) {
  console.log(`\ncorrecting ${name}`);
  const dl = path.join(out, "edit_" + name.replace(/\W+/g, "_"));
  await mkdir(dl, { recursive: true });
  await cdp.send("Browser.setDownloadBehavior", { behavior: "allow", downloadPath: dl });
  await page.setViewport(name === "notes.hwpx" ? { width: 390, height: 800 } : { width: 1280, height: 900 }); // a phone shows pages smaller
  const opened = (n) => page.waitForFunction((n) => document.getElementById("docname").textContent === n && document.getElementById("busy").hidden, { timeout: 60000 }, n);
  const ready = () => page.waitForFunction(() => !document.getElementById("edit").disabled && document.querySelector("#pane img")?.naturalWidth, { timeout: 60000 });
  await (await page.$("#file")).uploadFile(path.join(root, "samples", name));
  await opened(name);
  await page.click("#mode-single");
  await page.click("#view-pages");
  await ready();
  const text = () => page.evaluate(async () => { // the first page as drawn
    const svg = await (await fetch(document.querySelector("#pane img").src)).text();
    return [...svg.matchAll(/<text[^>]*>([^<]*)/g)].map((m) => m[1]).join("");
  });
  const has = (t) => page.waitForFunction(async (t) => {
    const img = document.querySelector("#pane img"), svg = img?.src ? await (await fetch(img.src).catch(() => null))?.text() : "";
    return [...(svg ?? "").matchAll(/<text[^>]*>([^<]*)/g)].map((m) => m[1]).join("").includes(t);
  }, { timeout: 20000, polling: 100 }, t).then(() => true, () => false);
  const press = async (ch) => { // on the first such letter of the page
    const at = await page.evaluate(async (ch) => {
      const img = document.querySelector("#pane img"), svg = await (await fetch(img.src)).text();
      const m = [...svg.matchAll(/<text x="([\d.]+)" y="([\d.]+)"[^>]*>([^<]*)/g)].find((m) => m[3] === ch);
      document.getElementById("pane").scrollTop = Math.max(0, m[2] - 200);
      const r = img.getBoundingClientRect(), k = r.width / img.getAttribute("width");
      return { x: r.left + (+m[1] + 3) * k, y: r.top + (+m[2] - 4) * k };
    }, ch);
    await page.mouse.click(at.x, at.y);
    return page.waitForSelector("#editbox textarea", { timeout: 10000 }).then(() => page.$eval("#editbox textarea", (t) => t.value), () => null);
  };
  const before = await text();
  const files = await page.$$eval("#tabs .tab", (b) => b.length);

  // giving up leaves everything as it was
  await page.click("#edit");
  const hidden = await page.$$eval("#tabs, #print, #download, #mode-compare", (els) => els.every((el) => !el.offsetParent));
  const old = await press(word);
  check(old?.includes(word), `the pressed paragraph opens: ${old}`);
  await page.keyboard.type("가나다");
  await page.keyboard.press("Enter");
  const typed = await has("가나다");
  page.once("dialog", (d) => d.accept());
  await page.click("#editcancel");
  await ready();
  check(hidden && typed && await has(before) && await page.$$eval("#tabs .tab", (b) => b.length) === files, `giving up: other controls hidden (${hidden}), typed (${typed}), document as before`);

  // change, undo, replace, line break
  await page.click("#edit");
  await press(word);
  await page.keyboard.type("잘못");
  await page.keyboard.press("Enter");
  await has("잘못");
  await page.click("#undo");
  check(await has(before) && await page.$eval("#editdone", (b) => b.disabled), "undo brings the text back");
  await press(word);
  await page.keyboard.press("End");
  await page.keyboard.type(" 고침<&>");
  await page.keyboard.press("Enter");
  check(await has("&lt;&amp;&gt;"), "a paragraph is changed");
  if (cell) { // the cell right of the last one with text is reached with the same press: a digit in a table
    const was = await press(cell);
    await page.keyboard.press("End");
    await page.keyboard.type("칸");
    await page.click("#editbox .primary");
    check(await has(was + "칸"), `a table cell is changed (${was})`);
  }
  await page.type('#replace [name="find"]', "고침");
  await page.type('#replace [name="to"]', "수정함");
  await page.keyboard.press("Enter");
  check(await has("수정함&lt;"), "find and replace");
  await page.click("#editdone");
  const base = name.replace(/\.\w+$/, ""), ext = name.endsWith(".hwp") ? "hwp" : "hwpx", made = `${base}-수정본.${ext}`;
  await opened(made);
  await page.waitForFunction(() => document.querySelector('#right option[value="other"]'), { timeout: 30000 }).catch(() => {});
  const label = await page.$eval("#tabs .tab", (b) => b.textContent);
  await page.click("#download");
  const file = path.join(dl, made);
  for (let i = 0; i < 100 && !existsSync(file); i++) await new Promise((r) => setTimeout(r, 100));
  const bytes = existsSync(file) ? await readFile(file) : null;
  const whole = JSON.stringify((await parse(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.length))).blocks);
  const valid = ext === "hwp" || (await validateHwpx(bytes)).ok;
  check(label.startsWith("수정본") && whole.includes("수정함<&>") && !whole.includes("잘못") && valid, `${made}: saved (${whole.includes("수정함<&>")}), valid (${valid}), tab "${label}"`);
  await page.click("#mode-compare");
  await page.waitForFunction(() => document.getElementById("stats").textContent, { timeout: 30000 });
  const stats = await page.$eval("#stats", (e) => e.innerText.replace(/\s+/g, " "));
  const [, mod, left, right] = /달라짐 (\d+).*왼쪽만 (\d+).*오른쪽만 (\d+)/.exec(stats) ?? [];
  check(+mod === (cell ? 2 : 1) && +left === 0 && +right === 0, `only what was changed differs from before: ${stats}`);
  await page.click("#mode-single");
}

await finish();
async function finish() {
check(errors.length === 0, `no page errors${errors.length ? ": " + errors.join(" | ") : ""}`);
await writeFile(path.join(out, "README.txt"), "Files downloaded by scripts/e2e.mjs. Safe to delete.\n");
await browser.close();
server.close();
console.log(failures ? `\n${failures} check(s) failed` : "\nall checks passed");
process.exit(failures ? 1 : 0);
}
