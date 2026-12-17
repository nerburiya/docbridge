import { Buffer } from "buffer";
import process from "process/browser.js";
if (!globalThis.Buffer) globalThis.Buffer = Buffer;
if (!globalThis.process) globalThis.process = process;
export { Buffer, process };
