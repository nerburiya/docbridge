// kordoc reads ZIP entries that are stored without compression through JSZip's Node stream,
// which browsers do not have. Hangul stores JPEG pictures that way.
import JSZip from "jszip";

Object.getPrototypeOf(new JSZip().file("a", "").file("a")).nodeStream = function () {
  const stream = this.internalStream("uint8array");
  queueMicrotask(() => stream.resume()); // once the reader has set its handlers
  return stream;
};
