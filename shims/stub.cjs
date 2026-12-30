// Stand-in for Node-only modules (fs, child_process, net, ...).
// Any property is a function that throws when called, so code paths
// that need the file system fail loudly instead of silently.
const fail = (name) => function () { throw new Error("Node-only API not available in browser: " + String(name)); };
const handler = {
  get(_t, prop) {
    if (prop === "__esModule") return false;
    if (prop === "default") return proxy;
    if (prop === "then") return undefined; // or await takes the stub for a promise
    if (prop === "promises") return proxy;
    if (prop === "constants") return {};
    if (prop === "platform") return "browser";
    if (prop === "sep") return "/";
    if (typeof prop === "symbol") return undefined;
    // module.createRequire(import.meta.url) runs at import time: hand back a require that fails only when used
    if (prop === "createRequire") return () => { const r = (id) => { throw new Error("require(" + id + ") not available in browser"); }; r.resolve = r; return r; };
    // url helpers used at import time to find package folders
    if (prop === "fileURLToPath") return (u) => String(u).replace(/^file:\/\//, "");
    if (prop === "pathToFileURL") return (p) => new URL("file://" + p);
    if (prop === "URL") return URL;
    if (prop === "cpus") return () => [{}];
    if (prop === "tmpdir" || prop === "homedir") return () => "/tmp";
    if (prop === "EOL") return "\n";
    return fail(prop);
  },
};
const NAMES = ["AsyncLocalStorage", "Command", "Help", "InvalidArgumentError", "Option", "Readable", "Worker", "access", "basename", "chmodSync", "closeSync", "constants", "copyFile", "createCipheriv", "createDecipheriv", "createHash", "createInflate", "createInflateRaw", "createInterface", "createReadStream", "createRequire", "createServer", "createWriteStream", "deflate", "deflateRawSync", "deflateSync", "delimiter", "dirname", "execFile", "execFileSync", "existsSync", "extname", "fileURLToPath", "fork", "format", "fstatSync", "fsyncSync", "homedir", "hostname", "inflateRawSync", "inflateSync", "isAbsolute", "isIP", "join", "lookup", "lstat", "lstatSync", "mkdir", "mkdirSync", "mkdtempSync", "on", "open", "openSync", "pathToFileURL", "pbkdf2Sync", "pipeline", "platform", "promisify", "randomBytes", "randomUUID", "readFile", "readFileSync", "readSync", "readdir", "readdirSync", "readlinkSync", "realpath", "realpathSync", "relative", "rename", "request", "resolve", "rmSync", "sep", "setMaxListeners", "setTimeout", "spawn", "spawnSync", "stat", "statSync", "stdin", "stdout", "timingSafeEqual", "tmpdir", "unlink", "unlinkSync", "watch", "win32", "writeFile", "writeFileSync", "z"];
handler.ownKeys = () => NAMES;
handler.getOwnPropertyDescriptor = (t, k) => ({ configurable: true, enumerable: true, get: () => handler.get(t, k) });
handler.has = () => true;
const proxy = new Proxy({}, handler);
module.exports = proxy;
