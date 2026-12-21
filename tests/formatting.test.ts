import {EditorState,EditorSelection} from "@codemirror/state";
import {expect,it} from "vitest";
import {formatSelection,numberedFootnote} from "../src/taskpane/formatting";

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

it("switches list types without stacking prefixes and numbers siblings independently",()=>{
 const doc="- A\n   - B\n   - C\n- D\n   - E";
 const state=EditorState.create({doc,selection:EditorSelection.single(0,doc.length)});
 const numbered=state.update(formatSelection(state,"1. ","")).state;
 expect(numbered.doc.toString()).toBe("1. A\n   1. B\n   2. C\n2. D\n   1. E");
 expect(numbered.update(formatSelection(numbered,"- ","")).state.doc.toString()).toBe(doc);
});

it("indents two-space children enough for numbered Markdown",()=>{
 const doc="- top\n  - nested\n- last";
 const state=EditorState.create({doc,selection:EditorSelection.single(0,doc.length)});
 expect(state.update(formatSelection(state,"1. ","")).state.doc.toString()).toBe("1. top\n   1. nested\n2. last");
});

it("appends unused numbered definitions and moves each cursor to its own body",()=>{
 const state=EditorState.create({doc:"한글 A[^1]",extensions:EditorState.allowMultipleSelections.of(true),
   selection:EditorSelection.create([EditorSelection.range(2,0),EditorSelection.cursor(8)],1)});
 const result=state.update(numberedFootnote(state)).state;
 expect(result.doc.toString()).toBe("한글[^2] A[^1][^3]\n\n[^2]: \n[^3]: ");
 expect(result.selection.main.head).toBe(result.doc.length);
 expect(result.selection.ranges.map(r=>result.doc.lineAt(r.head).text)).toEqual(["[^2]: ","[^3]: "]);
});
