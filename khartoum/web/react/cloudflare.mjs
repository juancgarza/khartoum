// Run after Vite. Workers Static Assets and Pages share this output.
// Keep the web build independent of both the CLI and a Cloudflare account.
import {createHash} from "node:crypto";
import {readFile, writeFile, readdir} from "node:fs/promises";

const root=new URL("../dist-cloudflare/",import.meta.url);
const file=name=>new URL(name,root);
const names=await readdir(root);
if(names.length!==1||names[0]!=="index.html"){
  throw Error("Expected a fresh, single-file Vite build. Run npm run build:cloudflare.");
}
const html=(await readFile(file("index.html"),"utf8")).replace("<head>",'<head><meta name="kh-network" content="offline">');
if(!html.includes('name="kh-network"'))throw Error("Cannot mark the Cloudflare build as offline.");
await writeFile(file("index.html"),html);
if(Buffer.byteLength(html)>25*1024*1024)throw Error("The page exceeds the Cloudflare 25 MiB asset limit.");

// HTML parsing normalizes newlines before a browser verifies script hashes.
// Authorize exactly the theme initializer, React module and classic engine.
const hashes=[];
for(const [,attributes,body] of html.matchAll(/<script\b([^>]*)>([\s\S]*?)<\/script>/gi)){
  if(attributes.includes('id="kh-snapshot"')){
    if(body.length)throw Error("Refusing to publish a workbook snapshot.");
    continue;
  }
  if(!body.length||/\bsrc\s*=/i.test(attributes))throw Error("Unexpected external script.");
  const hash=createHash("sha256").update(body.replace(/\r\n?/g,"\n")).digest("base64");
  hashes.push("'sha256-"+hash+"'");
}
if(hashes.length!==3||!html.includes('id="kh-program" data-vite'))throw Error("Review the new script layout before deploying.");
const csp=[
  "default-src 'none'", "script-src 'wasm-unsafe-eval' "+hashes.join(" "),
  "style-src 'unsafe-inline'", "img-src data: blob:", "font-src data:", "worker-src blob:",
  "connect-src 'none'", "frame-ancestors 'none'", "base-uri 'none'", "form-action 'none'"
].join("; ");
const headers=[
  "/*",
  "  Content-Security-Policy: "+csp,
  "  Referrer-Policy: no-referrer",
  "  X-Content-Type-Options: nosniff",
  "  X-Frame-Options: DENY",
  "  Cache-Control: no-cache, no-transform"
];
if(headers.some(line=>line.length>2000))throw Error("Cloudflare header too long.");
await writeFile(file("_headers"),headers.join("\n")+"\n");
// A top-level 404 prevents the default SPA fallback from serving the
// spreadsheet on unknown paths, especially /_vault/app on local preview.
await writeFile(file("404.html"),`<!doctype html>
<html lang="en"><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>Page not found · Khartoum</title>
<style>
body{margin:0;background:#101011;color:#f5f2eb;font:16px/1.6 system-ui,sans-serif}
main{max-width:30rem;margin:20vh auto;padding:1.5rem}
strong{font:bold 1rem monospace;letter-spacing:.08em;color:#ff5067}
h1{font-size:2rem;margin:1rem 0 .5rem}
a{display:inline-block;padding:.65rem 1rem;border-radius:.25rem;background:#ff5067;color:#0a0a0a;text-decoration:none;font-weight:600}
</style>
<main><strong>KHARTOUM / 404</strong><h1>Page not found</h1>
<p>This site runs the spreadsheet in your browser. The worksheet opens at the home page.</p>
<a href="/">Open Khartoum</a></main></html>
`);
console.log("Cloudflare static assets ready in dist-cloudflare/");
