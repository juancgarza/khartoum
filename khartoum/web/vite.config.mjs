import {defineConfig} from "vite";
import react from "@vitejs/plugin-react";
import {readFileSync} from "node:fs";
import {fileURLToPath} from "node:url";
import {execFileSync} from "node:child_process";
import {relative, resolve} from "node:path";
import {compile} from "./pack.cjs";

const root=fileURLToPath(new URL(".",import.meta.url));

// Keep the engine in its original classic script. Portable HTML exports use
// its verbatim source and the original, React-free document prefix.
function workbook(){
  return {
    name:"khartoum-workbook",
    configResolved(){
      execFileSync(process.execPath,["bundle.cjs"],{cwd:root,stdio:"inherit"});
    },
    transformIndexHtml:{
      order:"post",
      handler(html){
        if(!html.includes("<!--WORKBOOK_BODY-->"))return html;
        const offline=compile();
        const head=offline.slice(offline.indexOf("<meta"),offline.indexOf("<main"));
        const body=offline.slice(offline.indexOf("<main"),offline.lastIndexOf("</html>"))
          .replace('<script id="kh-program">','<script id="kh-program" data-vite>');
        return html.replace("<!--WORKBOOK_HEAD-->",()=>head)
          .replace("<!--WORKBOOK_BODY-->",()=>body);
      }
    },
    configureServer(server){
      // The classic scripts share one global scope. Reload on changes to
      // those inputs while React components use Vite's normal fast refresh.
      const outside=["../engine.wasm","../automate.khm","../ticket-sales.khm","../../vault/vault.wasm"].map(f=>resolve(root,f));
      server.watcher.add(outside);
      server.watcher.on("change",file=>{
        const path=relative(root,file);
        if(outside.includes(file)||/^(?:[^/\\]+\.(?:js|css|svg|json)|worksheet\.html|fonts[/\\].+|runtime[/\\].+)$/.test(path)){
          server.ws.send({type:"full-reload"});
        }
      });
    },
    generateBundle:{
      order:"post",
      handler(_,bundle){
        // Vault serves one HTML document. Inline the same self-contained
        // module we deploy on static hosts, with the React license notices.
        const entry=Object.values(bundle).find(file=>file.type==="chunk"&&file.isEntry);
        const home=bundle["index.html"];
        if(!home||!entry||entry.imports.length||entry.dynamicImports.length||/<\/script/i.test(entry.code)){
          this.error("Expected a single, self-contained React entry");
        }
        const licenses=["react","react-dom","scheduler"].map(name=>
          name+"\n"+readFileSync(resolve(root,"node_modules",name,"LICENSE"),"utf8")
        ).join("\n").replaceAll("*/","* /");
        const head=String(home.source);
        const marker=/<script type="module"[^>]+src="([^"]+)"[^>]*><\/script>/;
        const modulePath=head.match(marker)?.[1];
        if(!modulePath?.endsWith(entry.fileName))this.error("Cannot find React bootstrap");
        home.source=head.replace(marker,()=>'<script type="module">\n/*\n'+licenses+'*/\n'+entry.code+'\n</script>');
        delete bundle[entry.fileName];
      }
    }
  };
}
export default defineConfig({
  base:"./",
  publicDir:false,
  plugins:[react(),workbook()],
  server:{host:"127.0.0.1"},
  preview:{host:"127.0.0.1"},
  build:{target:"es2022", sourcemap:false}
});
