import {it,expect} from "vitest";
import {EditorView} from "@codemirror/view";
import {trackDrafts} from "../src/taskpane/drafts";

it("keeps unbound input in session storage and rebinds after insert and apply",async()=>{
 document.body.innerHTML='<button id="open-drafts"></button><dialog id="draft-dialog"></dialog>';
 const view=new EditorView({doc:""});
 let synced=view.state.doc;
 const drafts=trackDrafts(view,()=>synced,()=>{});
 const replace=(insert:string)=>view.dispatch({changes:{from:0,to:view.state.doc.length,insert}});
 const keys=(store:Storage)=>Object.keys(store).filter(k=>k.startsWith("oiw:draft:"));
 try {
   replace("before read");
   expect(drafts.save()).toBe(true);
   expect(keys(sessionStorage)).toHaveLength(1);
   synced=view.state.doc;
   drafts.save();
   expect(keys(sessionStorage)).toHaveLength(0);
   for(const [pos,baseline] of [[1,"Alpha"],[45,"Beta"],[45,"Gamma"]] as const) {
     replace(baseline);
     synced=view.state.doc;
     drafts.save();
     await drafts.bind("saved",pos,baseline,"Example",pos===45);
     replace(baseline+" edit");
     expect(drafts.save()).toBe(true);
     const ids=keys(localStorage);
     expect(ids).toHaveLength(1);
     expect(ids[0]).toContain("saved:"+pos+":");
     expect(JSON.parse(localStorage.getItem(ids[0])!)).toMatchObject({baseline,text:baseline+" edit"});
   }
   synced=view.state.doc;
   replace("typed during apply");
   await drafts.bind("saved",80,synced.toString(),"Example",true);
   const remaining=keys(localStorage);
   expect(remaining).toHaveLength(1);
   expect(remaining[0]).toContain("saved:80:");
   expect(JSON.parse(localStorage.getItem(remaining[0])!)).toMatchObject({
     baseline:"Gamma edit",text:"typed during apply"
   });
 } finally {
   synced=view.state.doc;
   drafts.save();
   view.destroy();
   document.body.replaceChildren();
 }
});
