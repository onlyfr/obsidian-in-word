import {createServer} from "vite";
import {performance} from "node:perf_hooks";
import {JSDOM} from "jsdom";
const {window}=new JSDOM();
for(const name of ["DOMParser","NodeFilter","Text","Element"]) globalThis[name]=window[name];
const server=await createServer({configFile:false,optimizeDeps:{noDiscovery:true},server:{middlewareMode:true},appType:"custom"});
try{
 const {checkNote}=await server.ssrLoadModule("/src/body/preflight.ts");
 const {renderNativeRich}=await server.ssrLoadModule("/src/body/native-rich.ts");
 for(const examples of [false,true]) {
 const unit="## Topic\n\n"+ "lecture text ".repeat(105)+"$x^2+\\frac{a}{b}$\n\n"+(examples?"~~~js\nconst x=2;\n~~~\n\n":"");
 const source=unit.repeat(Math.floor(200000/unit.length)).padEnd(200000,"a");
  const times=[[],[]];
  let expected;
  for(let i=0;i<22;i++){
    const reuse=i%2;
    const start=performance.now();
    const result=checkNote(source);
    const output=await renderNativeRich(source,"hybrid",{},undefined,reuse?result.scan:undefined);
    times[reuse].push(performance.now()-start);
    if(result.issues.length || result.equations!==output.objects.length)throw Error("unexpected output");
    const actual=JSON.stringify(output);
    expected??=actual;
    if(actual!==expected)throw Error("output changed");
  }
  const [rescan,reuse]=times.map(values=>values.sort((a,b)=>a-b)[5].toFixed(2));
  console.log({examples,characters:source.length,rescanMs:rescan,reuseMs:reuse});
 }
}finally{await server.close();window.close()}
