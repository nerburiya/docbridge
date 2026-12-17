// Browser stand-in for node:module. kordoc calls createRequire(import.meta.url)("cfb"),
// so we hand back a tiny require that knows the CommonJS packages it actually loads.
import * as CFB from "cfb";
const known = { cfb: CFB.default ?? CFB };
export function createRequire() {
  const req = (id) => {
    if (id in known) return known[id];
    throw new Error("require(" + id + ") is not available in the browser");
  };
  req.resolve = (id) => { throw new Error("require.resolve(" + id + ") is not available in the browser"); };
  return req;
}
export const builtinModules = [];
export default { createRequire, builtinModules };
