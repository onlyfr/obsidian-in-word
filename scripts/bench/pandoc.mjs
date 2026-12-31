// Internal pipe for pandoc.py. Never print the note to a terminal.
import {readFileSync} from "node:fs";
import {fileURLToPath} from "node:url";
import {createServer} from "vite";

if (process.stdout.isTTY) throw Error("Run pandoc.py instead");
const root=fileURLToPath(new URL("../../",import.meta.url));
const server=await createServer({root,configFile:false,logLevel:"silent",server:{middlewareMode:true,watch:null},appType:"custom"});
try {
  const {frontMatterLength}=await server.ssrLoadModule("/src/body/note-syntax.ts");
  const {noteCodeRanges}=await server.ssrLoadModule("/src/convert/obsidian.ts");
  const {findMath}=await server.ssrLoadModule("/src/convert/equations.ts");
  const {latexToOmml}=await server.ssrLoadModule("/src/convert/math.ts");
  const source=readFileSync(0,"utf8").replace(/\r\n?/g,"\n");
  // This process has no browser DOM. Only collect the original equation spans.
  const body=source.slice(frontMatterLength(source));
  const equations=findMath(body,[],noteCodeRanges(body));
  process.stdout.write(JSON.stringify(equations.map(({latex,display})=>({
    latex,display,native:!!latexToOmml(latex,display)
  }))));
} finally { await server.close(); }
