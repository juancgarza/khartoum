// One classic program powers both the Vite site and downloadable workbooks.
// The latter must be able to re-export themselves without a server or React.
const fs = require("node:fs");
const path = require("node:path");
const {deflateSync} = require("node:zlib");

const scripts = [
  "compare", "stream-groups", "codecs", "grid", "references", "dependencies", "numeric", "blood-model", "data", "formulas", "workbook",
  "editing", "panels", "formatting", "conditional", "analysis", "charts", "excel", "excel-rules", "excel-writer", "excel-charts",
  "tabs", "storage", "macros", "db-worker", "portable", "sql-params", "database",
  "sample", "studio", "studio-session", "connections", "sql-forms", "sql-view",
  "sql-studio", "s3-client", "s3-select", "object-sql", "object-tags", "notifications",
  "transfers", "buckets", "redis", "stream-view", "live", "shell", "appearance",
  "print-layout", "print", "workspace", "worksheet"
];
const styles = ["palette", "style", "studio", "shell", "workspace", "appearance",
  "compare", "stream-groups", "print"];
const resolve = file => path.resolve(__dirname, file);
const read = file => fs.readFileSync(resolve(file), "utf8");
const bytes = file => fs.readFileSync(resolve(file));
const encode = data => data.toString("base64");
const compress = data => encode(deflateSync(data, {level: 9}));

// The small standalone React source distribution keeps the four inputs that
// normally live outside web/ in runtime/ so npm ci works from its root.
const runtime = file => fs.existsSync(resolve("runtime/"+path.basename(file)))
  ? "runtime/"+path.basename(file) : file;

function engines() {
  const sheet = runtime("../engine.wasm"), sql = runtime("../../vault/vault.wasm");
  if (fs.existsSync(resolve(sheet)) && fs.existsSync(resolve(sql))) {
    return {sheet: encode(bytes(sheet)), sql: compress(bytes(sql))};
  }
  // The generated Wasm files are gitignored. A checkout can still build the
  // site using just the two binary payloads in the shipped offline app.
  const fallback = resolve("../Khartoum.html");
  const source = fs.existsSync(fallback) ? read(fallback) : "";
  const a = source.match(/new WebAssembly\.Module\(\s*Uint8Array\.from\(atob\("([A-Za-z0-9+/=]+)"\)/);
  const b = source.match(/databaseModule\?\?=WebAssembly\.compile\(Codec\.unzlibSync\(fromBase64\("([A-Za-z0-9+/=]+)"\)/);
  if (!a || !b) throw Error("Missing Blood engines. Build with khartoum/build-web.sh or use the React source archive.");
  return {sheet:a[1], sql:b[1]};
}

function compile() {
  const wasm=engines();
  const css=styles.map(file=>read(file+".css")).join("\n").replace(
    /url\("(fonts\/[^"]+\.woff2)"\)/g, (_,file)=>'url("data:font/woff2;base64,'+encode(bytes(file))+'")'
  );
  const program=scripts.map(file=>read(file+".js")).join("\n");
  const assets={
    "/*STYLES*/":css,
    "/*SCRIPT*/":program,
    "MARK_ICON":"data:image/svg+xml;base64,"+encode(bytes("mark.svg")),
    "/*LICENSE*/":read("lucide-license.txt"),
    // Normalize the upstream license before compressing the export prefix.
    "/*FONTS*/":["Anton","OpenMono"].map(f=>read("fonts/"+f+"-OFL.txt").replace(/\r\n/g,"\n")).join("\n").replaceAll("--","- -"),
    "BRAND_SVG":JSON.stringify(read("mark.svg")+read("wordmark.svg")),
    "MACRO_EXAMPLE":JSON.stringify(read(runtime("../automate.khm"))),
    "FUNCTION_INDEX":read("function-data.json").replaceAll("</","<\\/"),
    "ICON_DATA":read("icons.json"),
    "VAULT_WASM":wasm.sql,
    "WASM_BASE64":wasm.sheet,
    "/* Blood license */":"/*\n"+read(runtime("../../vault/blood-license.txt")).replaceAll("*/","* /")+"*/"
  };
  let html=read("worksheet.html");
  for(const [key,value] of Object.entries(assets)){
    if(!html.includes(key))throw Error("Missing worksheet template token "+key);
    html=html.replaceAll(key,()=>value);
  }
  const snapshot=html.indexOf('<script id="kh-snapshot"');
  if(snapshot<0||html.split("STANDALONE_PREFIX_DATA").length!==2)throw Error("Missing export template");
  return html.replace("STANDALONE_PREFIX_DATA",compress(html.slice(0,snapshot)));
}
module.exports={compile,engines};
if(require.main===module){
  const target=fs.existsSync(resolve("runtime/engine.wasm"))?"Khartoum.html":"../Khartoum.html";
  fs.writeFileSync(resolve(target),compile());
}
