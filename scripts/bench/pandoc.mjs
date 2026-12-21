// Internal pipe for pandoc.py. Never print the note to a terminal.
import {readFileSync} from "node:fs";
import {fileURLToPath} from "node:url";
import {createServer} from "vite";

if (process.stdout.isTTY) throw Error("Run pandoc.py instead");
const root=fileURLToPath(new URL("../../",import.meta.url));
const server=await createServer({root,configFile:false,logLevel:"silent",server:{middlewareMode:true,watch:null},appType:"custom"});
try {
  const {checkNote}=await server.ssrLoadModule("/src/body/preflight.ts");
  const {latexToOmml}=await server.ssrLoadModule("/src/convert/math.ts");
  const source=readFileSync(0,"utf8").replace(/\r\n?/g,"\n");
  const {scan}=checkNote(source);
  process.stdout.write(JSON.stringify(scan.equations.map(({latex,display})=>({
    latex,display,native:!!latexToOmml(latex,display)
  }))));
} finally { await server.close(); }
