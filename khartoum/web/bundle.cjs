const fs = require("node:fs"),
  path = require("node:path");
const dir = path.dirname(require.resolve("@ironcalc/wasm-xlsx"));
const bundled = require("esbuild").buildSync({
  stdin: {
    contents: 'export {initSync,Model,getTokens,quoteName} from "@ironcalc/wasm-xlsx";export {zipSync,unzipSync,zlibSync,unzlibSync,strFromU8,strToU8} from "fflate"; export {default as SSF} from "ssf"',
    resolveDir: __dirname,
  },
  bundle: true,
  write: false,
  format: "iife",
  globalName: "Iron",
  minify: true,
  logOverride: { "empty-import-meta": "silent" },
});
const data = fs.readFileSync(path.join(dir, "wasm_bg.wasm")).toString("base64");
const notices = ["LICENSE-MIT", "THIRD-PARTY-NOTICES.md"]
  .map((file) => fs.readFileSync(path.join(dir, file), "utf8"))
  .concat(["ssf","frac","fflate"].map(name=>name+"\n"+fs.readFileSync(path.join(__dirname,"node_modules",name,"LICENSE"),"utf8"))).join("\n");
fs.writeFileSync(
  "iron.js",
  bundled.outputFiles[0].text +
    '\nIron.initSync({module:Uint8Array.from(atob("' +
    data +
    '"),c=>c.charCodeAt(0))});\n/*' +
    notices.replaceAll("*/", "* /").replace(/<\/script/gi, "<\\/script") +
    "*/",
);
