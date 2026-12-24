// 문서를 변환하고 다시 읽어 글을 비교한다(브라우저 없이). 달라진 줄은 <출력>/*.diff.txt
// node scripts/measure/convert.mjs <저장소> <입력 폴더> <출력 폴더> 파일…
import {pathToFileURL} from "node:url";import {readFileSync,writeFileSync} from "node:fs";
const [,,r,inDir,outDir,...names]=process.argv;const im=p=>import(pathToFileURL(r+p));
const {parse,diffBlocks,convertToHwpx,validateHwpx}=await im("/node_modules/kordoc/dist/index.js");const {hwpxToDocx,plainGlyphs}=await im("/src/convert/hwpx-to-docx.js");const {docxToHwpx}=await im("/src/convert/docx-to-hwpx.js");
const src=readFileSync(r+"/src/worker.js","utf8");const lines=new Function("plainGlyphs",src.slice(src.indexOf("const MARKER"),src.indexOf("function diff("))+";return lines")(plainGlyphs);
const ab=b=>b.buffer.slice(b.byteOffset,b.byteOffset+b.byteLength);
const P=async(b,o={layoutTables:"keep"})=>{const p=await parse(ab(b),o);if(!p.success)throw new Error("parse: "+p.error);return p};
for(const n of names){const t=Date.now(),b=new Uint8Array(readFileSync(inDir+"/"+n)),stem=n.replace(/\W/g,"_");
 try{const s0=await P(b,undefined),s=await P(b);let res={},warn=[];
  if(s0.fileType==="docx"){const c=await docxToHwpx(b);res.hwpx=c.data;warn=c.warnings;}
  else{let h=b;if(s0.fileType!=="hwpx"){const c=await convertToHwpx(b);h=c.data;warn.push("hwpx:"+c.mode,...(c.warnings||[]).map(x=>x.message||x).slice(0,3));res.hwpx=h;}
   const c=await hwpxToDocx(h,{title:n,headings:s0.blocks.filter(x=>x.type==="heading").map(x=>({text:x.text,level:x.level}))});res.docx=c.data;warn.push(...c.warnings);}
  for(const [k,d] of Object.entries(res)){writeFileSync(`${outDir}/${stem}.${k}`,d);const q=await P(new Uint8Array(d));const df=diffBlocks(lines(s.blocks).map(x=>x.e),lines(q.blocks).map(x=>x.e));
   writeFileSync(`${outDir}/${stem}.${k}.diff.txt`,df.diffs.filter(x=>x.type!=="unchanged").map(y=>`${y.type}\n  - ${y.before?.type==="image"?"[image]":y.before?.text}\n  + ${y.after?.type==="image"?"[image]":y.after?.text}`).join("\n"));
   console.log(n,s0.fileType,"->",k,JSON.stringify(df.stats),k==="hwpx"?"valid:"+(await validateHwpx(Buffer.from(d))).ok:"",(Date.now()-t)+"ms",(d.length/1024|0)+"KB")}
  if(warn.length)console.log("   ",warn.join(" | ").slice(0,400));
 }catch(e){console.log(n,"ERROR",e.stack?.split("\n").slice(0,4).join(" / "))}}
