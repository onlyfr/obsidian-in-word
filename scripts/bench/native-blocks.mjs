import {createServer} from "vite";
import {performance} from "node:perf_hooks";
const server=await createServer({configFile:false,optimizeDeps:{noDiscovery:true},server:{middlewareMode:true},appType:"custom"});
try{
 console.log("blocks characters median_ms");
 const {nativeBlockChanges}=await server.ssrLoadModule("/src/body/native-port.ts");
 for(const count of [500,2000,6000]){
  const blocks=Array.from({length:count},(_,i)=>({kind:i%2?"table":null,text:i%2?"[Word protected table "+i+"]":"Paragraph "+i}));
  const original=blocks.map(b=>b.text).join("\n\n");
  const edited=original.replace("Paragraph 0","changed");
  const times=[];
  for(let i=0;i<9;i++){
   const start=performance.now();
   const result=nativeBlockChanges(blocks,original,edited);
   times.push(performance.now()-start);
   if(result.length!==1 || result[0].text!=="changed" || result[0].first!==0)throw Error("diff");
  }
  console.log(count,original.length,times.sort((a,b)=>a-b)[4].toFixed(2));
 }
} finally {await server.close()}
