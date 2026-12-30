// Browser replacement for Node's zlib, backed by fflate (sync only).
import * as F from "fflate";
import { Buffer } from "buffer";
import * as pako from "pako";
const u8 = (d) => (d instanceof Uint8Array ? d : new Uint8Array(d));
const B = (d) => Buffer.from(d.buffer, d.byteOffset, d.byteLength);

// Node's { finishFlush: Z_SYNC_FLUSH } unpacks as much as there is of cut-off data;
// kordoc looks at the first 1 KB of a picture in an HWP file that way.
// Not with fflate: of a block stored without compression it gives nothing until all of it is there.
const part = (raw, d) => {
  const out = [], inf = new pako.Inflate({ raw });
  inf.onData = (chunk) => out.push(chunk);
  inf.onEnd = () => {};
  inf.push(u8(d), constants.Z_SYNC_FLUSH);
  if (inf.err) throw new Error(inf.msg || "inflate failed");
  const { output, next_out: end } = inf.strm; // what did not fill a chunk
  if (end && !inf.ended) out.push(output.slice(0, end));
  return Buffer.concat(out.map(B));
};

// Node's { info: true } also reports how many input bytes were consumed;
// kordoc uses that to spot damaged stream tails, so this path goes through pako.
export const inflateRawSync = (d, o) => {
  if (o?.finishFlush === constants.Z_SYNC_FLUSH) return part(true, d);
  if (o && o.info) {
    const inf = new pako.Inflate({ raw: true });
    inf.push(u8(d), true);
    if (inf.err) throw new Error(inf.msg || "inflate failed");
    return { buffer: B(inf.result), engine: { bytesWritten: inf.strm.total_in } };
  }
  return B(F.inflateSync(u8(d)));
};
export const deflateRawSync = (d, o) => B(F.deflateSync(u8(d), { level: o?.level ?? 6 }));
export const inflateSync = (d, o) => (o?.finishFlush === constants.Z_SYNC_FLUSH ? part(false, d) : B(F.unzlibSync(u8(d))));
export const deflateSync = (d, o) => B(F.zlibSync(u8(d), { level: o?.level ?? 6 }));
export const gunzipSync = (d) => B(F.gunzipSync(u8(d)));
export const gzipSync = (d) => B(F.gzipSync(u8(d)));
export const unzipSync = (d) => (u8(d)[0] === 0x1f ? gunzipSync(d) : inflateSync(d));

const cb = (fn) => (d, o, done) => {
  if (typeof o === "function") done = o;
  try { done(null, fn(d, o)); } catch (e) { done(e); }
};
export const deflate = cb(deflateSync);
export const inflate = cb(inflateSync);
export const deflateRaw = cb(deflateRawSync);
export const inflateRaw = cb(inflateRawSync);
export const constants = { Z_NO_FLUSH: 0, Z_SYNC_FLUSH: 2, Z_FINISH: 4 };
export function createInflate() { throw new Error("zlib streams are not available in the browser"); }
export function createInflateRaw() { throw new Error("zlib streams are not available in the browser"); }

export default {
  inflateRawSync, deflateRawSync, inflateSync, deflateSync, gunzipSync, gzipSync, unzipSync,
  deflate, inflate, deflateRaw, inflateRaw, constants, createInflate, createInflateRaw,
};
