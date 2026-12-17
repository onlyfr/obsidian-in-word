import {EditorState,EditorSelection} from "@codemirror/state";
import {expect,it} from "vitest";
import {formatSelection} from "../src/taskpane/formatting";

it("toggles formatting while preserving selection direction",()=>{
 const state=EditorState.create({doc:"한글",selection:EditorSelection.single(2,0)});
 const bold=state.update(formatSelection(state,"**")).state;
 expect(bold.doc.toString()).toBe("**한글**");
 expect(bold.selection.main.head).toBe(2);
 expect(bold.update(formatSelection(bold,"**")).state.doc.toString()).toBe("한글");
});
it("toggles a multiline callout and handles an empty line",()=>{
 const state=EditorState.create({doc:"a\nb",selection:EditorSelection.single(0,3)});
 const quote=state.update(formatSelection(state,"> [!check]\n> ","")).state;
 expect(quote.doc.toString()).toBe("> [!check]\n> a\n> b");
 expect(quote.update(formatSelection(quote,"> [!check]\n> ","")).state.doc.toString()).toBe("a\nb");
 const empty=EditorState.create();
 expect(empty.update(formatSelection(empty,"## ","")).state.selection.main.head).toBe(3);
});

it("converts bullets to tasks and toggles the whole selection",()=>{
 let state=EditorState.create({doc:"- a\nb",selection:EditorSelection.single(0,5)});
 for(const expected of ["- [ ] a\n- [ ] b","- [x] a\n- [x] b","- [ ] a\n- [ ] b"]){
   state=state.update(formatSelection(state,"- [ ] ","")).state;
   expect(state.doc.toString()).toBe(expected);
 }
});
