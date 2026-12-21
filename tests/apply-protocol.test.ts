import {it,expect,vi} from "vitest";
import {bindApply,type ApplyPlan,type ApplyContext} from "../src/taskpane/apply-protocol";

const result:ApplyPlan={kind:"mixed",pieces:[null,"after"],readId:"selection"};
function setup(plan:(ctx:ApplyContext)=>Promise<ApplyPlan>) {
  const messages:unknown[]=[];
  const bridge=Object.assign(new EventTarget(),{postMessage(raw:string){
    expect(raw.startsWith("apply:")).toBe(true);
    messages.push(JSON.parse(raw.slice(6)));
  }});
  bindApply(bridge,plan);
  const send=(kind:string,id:string,missing:string[]=[])=>
    bridge.dispatchEvent(new MessageEvent("message",{data:{kind,id,missing}}));
  return {messages,send};
}

it("correlates file checks, review and final replies while ignoring concurrent requests",async()=>{
  const plan=vi.fn(async(ctx:ApplyContext)=>{
    const missing=await ctx.checkFiles(["img"]);
    expect(missing).toEqual(["img"]);
    ctx.review(true);
    ctx.review(false);
    return result;
  });
  const {send,messages}=setup(plan);
  send("apply","a");
  send("apply","b");
  send("files-checked","b");
  send("cancel-apply","b");
  send("files-checked","a",["img"]);
  send("files-checked","a");
  await vi.waitFor(()=>expect(messages).toEqual([
    {kind:"files",files:["img"],id:"a"},
    {kind:"review",open:true,id:"a"},
    {kind:"review",open:false,id:"a"},
    {...result,id:"a"}
  ]));
  expect(plan).toHaveBeenCalledTimes(1);
});

it("releases a cancelled file check without replying to an old request",async()=>{
  const {send,messages}=setup(async ctx=>{
    if(ctx.id==="old") await ctx.checkFiles(["file"]);
    return result;
  });
  send("apply","old");
  send("cancel-apply","old");
  send("apply","new");
  send("files-checked","old");
  await vi.waitFor(()=>expect(messages).toEqual([
    {kind:"files",id:"old",files:["file"]},{...result,id:"new"}
  ]));
});

it("reports errors once and allows a retry",async()=>{
  const {send,messages}=setup(async ctx=>{
    if(ctx.id==="a") throw new Error("stale");
    return result;
  });
  send("apply","a");
  await vi.waitFor(()=>expect(messages).toEqual([{kind:"error",error:"stale",id:"a"}]));
  send("apply","b");
  await vi.waitFor(()=>expect(messages[1]).toEqual({...result,id:"b"}));
});
