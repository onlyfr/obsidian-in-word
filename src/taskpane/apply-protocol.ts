import type {WordMathFont} from "../convert/math-appearance";
import type {nativeBlockChanges,nativeCellChange,nativeTextEdit,readNativeTable} from "../body/native-port";
import type {renderNativeRich} from "../body/native-rich";
import type {initWordFonts} from "./word-fonts";

type Blocks=ReturnType<typeof nativeBlockChanges>;
type Table=ReturnType<typeof readNativeTable>;
type PlainCells=NonNullable<Table["planPlain"]>;
type Rich=Awaited<ReturnType<typeof renderNativeRich>>;
type Fonts=ReturnType<ReturnType<typeof initWordFonts>["renderFonts"]>;
export type ApplyPlan={readId:string} & (
  | {kind:"partial";partial:Blocks[number]}
  | {kind:"blocks";blocks:Blocks}
  | {kind:"mixed";pieces:(string|null)[]}
  | {kind:"cells";cells:ReturnType<typeof nativeCellChange>|ReturnType<PlainCells>}
  | {kind:"runs";paragraphs:ReturnType<typeof nativeTextEdit>;body:string;code:string;caret?:number;unchanged:boolean}
  | ({kind:"rich";fonts:Fonts;unchanged:boolean} & Rich)
);
export type SelectionState={readId:string;markdown:string} & (
  | {mode:"empty"|"locked"|"direct"}
  | {mode:"blocks";blocks:Parameters<typeof nativeBlockChanges>[0];plan:typeof nativeBlockChanges}
  | {mode:"table";plain?:PlainCells;plan:typeof nativeCellChange}
  | {mode:"text";plan:typeof nativeTextEdit;map?:typeof import("../body/caret-map").sourceCaret}
  | {mode:"objects";pieces:(source:string)=>(string|null)[]|undefined;clean:(source:string)=>string}
);
export type Bridge=EventTarget & {postMessage:(message:string)=>void};
type Request={kind:"apply";id:string;partial:boolean;direct:boolean;wordFont:WordMathFont|null};
type Progress={kind:"files";files:string[]}|{kind:"review";open:boolean};
type Reply=ApplyPlan|Progress|{kind:"error";error:string};
export interface ApplyContext extends Request {
  checkFiles:(files:string[])=>Promise<string[]>;
  review:(open:boolean)=>void;
  signal:AbortSignal;
}

export function bindApply(bridge:Bridge,plan:(request:ApplyContext)=>Promise<ApplyPlan>) {
  let active:AbortController|undefined;
  bridge.addEventListener("message",async event=>{
    const data=(event as MessageEvent).data;
    if(data?.kind!=="apply" || typeof data.id!=="string" || active) return;
    const request:Request=data;
    const id=request.id;
    const controller=active=new AbortController();
    const {signal}=controller;
    const send=(reply:Reply)=>{
      if(!signal.aborted) bridge.postMessage("apply:"+JSON.stringify({...reply,id}));
    };
    const receive=(event:Event)=>{
      const message=(event as MessageEvent).data;
      if(message?.id===id && message.kind==="cancel-apply") controller.abort();
    };
    bridge.addEventListener("message",receive,{signal});
    function checkFiles(files:string[]) {
      return new Promise<string[]>((resolve,reject)=>{
        signal.throwIfAborted();
        const complete=(event:Event)=>{
          const message=(event as MessageEvent).data;
          if(message?.id!==id || message.kind!=="files-checked") return;
          bridge.removeEventListener("message",complete);
          resolve(message.missing);
        };
        signal.addEventListener("abort",()=>reject(signal.reason),{once:true});
        bridge.addEventListener("message",complete,{signal});
        send({kind:"files",files});
      });
    }
    signal.addEventListener("abort",()=>{if(active===controller) active=undefined;},{once:true});
    try {
      send(await plan({...request,signal,checkFiles,review:open=>send({kind:"review",open})}));
    } catch(error) {
      send({kind:"error",error:error instanceof Error ? error.message : String(error)});
    } finally {
      controller.abort();
    }
  });
}
