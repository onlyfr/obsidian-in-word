// Local planning only. Word COM time and WebView message transfer are excluded.
import assert from "node:assert/strict";
import {createServer} from "vite";
import {JSDOM} from "jsdom";

const {window}=new JSDOM();
globalThis.DOMParser=window.DOMParser;
const server=await createServer({configFile:false,optimizeDeps:{noDiscovery:true},server:{middlewareMode:true},appType:"custom"});
function measure(label,iterations,run,verify) {
  const times=[];
  for(let i=0;i<iterations;i++) {
    const start=performance.now();
    const result=run();
    times.push(performance.now()-start);
    verify(result);
  }
  console.log(label,"median_ms",times.sort((a,b)=>a-b)[Math.floor(iterations/2)].toFixed(2));
}
try {
  const {nativeTextEdit,upgradePictures,parseSidecars}=await server.ssrLoadModule("/src/body/native-port.ts");
  const source=Array.from({length:150},(_,i)=>"문단 "+i+" **bold** *a*").join("\n\n");
  measure("150 formatted paragraphs",11,()=>nativeTextEdit(source),rows=>{
    assert.equal(rows.length,150);
    rows.forEach((runs,i)=>{
      assert.equal(runs.map(run=>run.text).join(""),"문단 "+i+" bold a");
      assert.ok(runs[1].bold && runs[3].italic);
    });
  });
  for(const distinct of [1,2000]) {
    const pictures=Array.from({length:2000},(_,start)=>({
      start,end:start+1,alt:"owb:math:deadbeef \\frac{x^{2}}{y}+\\sqrt{z}"+(start%distinct)
    }));
    measure("2000 pictures, unique sources "+distinct,15,()=>upgradePictures(pictures,parseSidecars([])),edits=>{
      assert.equal(edits.length,pictures.length);
      assert.equal(new Set(edits.map(edit=>edit.omml)).size,distinct);
      edits.forEach((edit,i)=>assert.equal(edit.start,i));
    });
  }
} finally {
  await server.close();
  window.close();
}
