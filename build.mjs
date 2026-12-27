// Builds the static site into dist/.
//   node build.mjs          one-off production build
//   node build.mjs --serve  rebuild on change and serve http://127.0.0.1:8000
//
// kordoc is written for Node. The worker bundle swaps Node built-ins for the
// browser shims in shims/ (see CLAUDE.md "How kordoc runs in the browser").

import * as esbuild from "esbuild";
import { createRequire, builtinModules } from "node:module";
import { cp, mkdir, rm } from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";

const require = createRequire(import.meta.url);
const root = path.dirname(fileURLToPath(import.meta.url));
const dist = path.join(root, "dist");
const serve = process.argv.includes("--serve");

// Node built-ins with a working browser stand-in
const REAL = {
  zlib: path.join(root, "shims/zlib.js"),
  module: path.join(root, "shims/module.js"),
  buffer: require.resolve("buffer/"),
  path: require.resolve("path-browserify"),
  util: require.resolve("util/"),
  events: require.resolve("events/"),
  stream: require.resolve("stream-browserify"),
  process: require.resolve("process/browser.js"),
};
// Everything else Node-only loads as a stub that throws when called
const STUB = path.join(root, "shims/stub.cjs");
// Optional heavy/native peers of kordoc that the browser build leaves out
const LEFT_OUT = /^(@rhwp\/core|puppeteer-core|libheif-js|onnxruntime-node|onnxruntime-web|sharp|canvas|@modelcontextprotocol\/sdk.*|commander)$/;
const BUILTINS = new Set(builtinModules);

const nodeShim = {
  name: "node-shim",
  setup(b) {
    b.onResolve({ filter: /.*/ }, (args) => {
      const id = args.path.replace(/^node:/, "");
      if (!BUILTINS.has(id) && !BUILTINS.has(id.split("/")[0])) return;
      return { path: REAL[id] || STUB };
    });
    b.onResolve({ filter: LEFT_OUT }, () => ({ path: STUB }));
  },
};

const common = { bundle: true, format: "esm", platform: "browser", target: "es2022", minify: !serve, sourcemap: serve ? "inline" : false, logLevel: "warning" };

const copyStatic = {
  name: "copy-static",
  setup(b) {
    b.onEnd(async () => {
      await cp(path.join(root, "src/index.html"), path.join(dist, "index.html"));
      await cp(path.join(root, "src/style.css"), path.join(dist, "style.css"));
      // page view: the WASM next to its worker, with the notices its licenses ask for
      const rhwp = path.join(root, "node_modules/@rhwp/core");
      await cp(path.join(rhwp, "rhwp_bg.wasm"), path.join(dist, "rhwp_bg.wasm"));
      await cp(path.join(rhwp, "LICENSE"), path.join(dist, "licenses/rhwp/LICENSE"));
      await cp(path.join(rhwp, "notices"), path.join(dist, "licenses/rhwp/notices"), { recursive: true });
      await cp(path.join(root, "samples"), path.join(dist, "samples"), { recursive: true });
    });
  },
};

await rm(dist, { recursive: true, force: true });
await mkdir(dist, { recursive: true });

const appOpts = { ...common, entryPoints: [path.join(root, "src/app.js")], outfile: path.join(dist, "app.js"), plugins: [copyStatic] };
const pagesOpts = { ...common, entryPoints: [path.join(root, "src/pages-worker.js")], outfile: path.join(dist, "pages-worker.js") };
const workerOpts = {
  ...common,
  entryPoints: [path.join(root, "src/worker.js")],
  outfile: path.join(dist, "worker.js"),
  plugins: [nodeShim],
  inject: [path.join(root, "shims/globals.js")],
  define: { global: "globalThis" },
};

if (serve) {
  const [app, ...rest] = await Promise.all([appOpts, workerOpts, pagesOpts].map((o) => esbuild.context(o)));
  await Promise.all([app, ...rest].map((c) => c.watch()));
  const { hosts, port } = await app.serve({ servedir: dist, host: "127.0.0.1", port: 8000 });
  console.log(`serving http://${hosts[0]}:${port}`);
} else {
  await Promise.all([appOpts, workerOpts, pagesOpts].map((o) => esbuild.build(o)));
  console.log("built dist/");
}
