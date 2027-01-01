import { describe, expect, it } from "vitest";
import { EditorState } from "@codemirror/state";
import { MemoryDataStore, PluginHost } from "../src/plugins/host";

const manifest = { id: "toy", name: "Toy" };

// CommonJS bundle shaped like what esbuild produces for an Obsidian plugin.
const toy = `
const { Plugin, Notice } = require("obsidian");
const { EditorState } = require("@codemirror/state");
module.exports = class Toy extends Plugin {
  async onload() {
    const saved = (await this.loadData()) || { runs: 0 };
    saved.runs++;
    await this.saveData(saved);
    this.registerEditorExtension(EditorState.transactionFilter.of((tr) => tr));
    this.addCommand({ id: "hello", name: "Say hello", callback: () => new Notice("hello") });
    this.addSettingTab({});
    this.app.workspace.onLayoutReady(() => { this.ready = true; });
  }
};`;

describe("PluginHost", () => {
  it("loads a plugin, collects extensions and commands, persists data", async () => {
    const store = new MemoryDataStore();
    const notices: string[] = [];
    const host = new PluginHost(store, (m) => notices.push(m));
    const r = await host.load(manifest, toy);
    expect(r).toMatchObject({ loaded: true, editorExtensions: 1, commands: 1 });
    expect(host.extensions()).toHaveLength(1);
    expect(host.commands()[0].id).toBe("toy:hello");
    host.commands()[0].callback!();
    expect(notices).toEqual(["hello"]);
    expect(store.get("toy")).toEqual({ runs: 1 });
    // extensions are usable in a real CM6 state
    EditorState.create({ doc: "x", extensions: host.extensions() });
  });

  it("reports unsupported modules and APIs instead of crashing", async () => {
    const src = `
      const { Plugin, MarkdownRenderer } = require("obsidian");
      const fs = require("fs");
      module.exports = class P extends Plugin {
        onload() { this.app.metadataCache.somethingNew; MarkdownRenderer.renderMarkdown("x"); this.registerView(); }
      };`;
    const r = await new PluginHost().load({ id: "p", name: "P" }, src);
    expect(r.loaded).toBe(true);
    expect(r.unsupportedModules).toEqual(["fs"]);
    expect(r.unsupportedApis).toEqual(expect.arrayContaining(["obsidian.MarkdownRenderer.renderMarkdown", "Plugin.registerView"]));
  });

  it("returns an error report when main.js throws or exports nothing", async () => {
    const host = new PluginHost();
    expect((await host.load({ id: "a", name: "A" }, "throw new Error('boom')")).error).toBe("boom");
    expect((await host.load({ id: "b", name: "B" }, "module.exports = 42")).error).toMatch(/Plugin class/);
    expect(host.extensions()).toHaveLength(0);
  });

  it("unload removes extensions, commands and injected styles", async () => {
    const host = new PluginHost();
    await host.load(manifest, toy, ".toy{color:red}");
    expect(document.querySelectorAll('style[data-plugin="toy"]')).toHaveLength(1);
    host.unload("toy");
    expect(host.extensions()).toHaveLength(0);
    expect(host.commands()).toHaveLength(0);
    expect(document.querySelectorAll('style[data-plugin="toy"]')).toHaveLength(0);
  });

  it("reloading a plugin replaces, not duplicates, its extensions", async () => {
    const host = new PluginHost();
    await host.load(manifest, toy);
    await host.load(manifest, toy);
    expect(host.extensions()).toHaveLength(1);
  });
});

describe("PluginHost compatibility details", () => {
  it("is not the desktop app, so plugins skip their Node fs/path code paths", async () => {
    const src = `
      const { Plugin, Platform, TFile } = require("obsidian");
      module.exports = class P extends Plugin {
        async onload() {
          if (Platform.isDesktop) { require("fs"); }
          this.flags = [Platform.isDesktop, new TFile() instanceof TFile];
          this.saveData(this.flags);
        }
      };`;
    const store = new MemoryDataStore();
    const r = await new PluginHost(store).load({ id: "p", name: "P" }, src);
    expect(r.loaded).toBe(true);
    expect(r.unsupportedModules).toEqual([]);
    expect(store.get("p")).toEqual([false, true]);
  });

  it("workspace.updateOptions asks the host to re-read extensions", async () => {
    const src = `
      const { Plugin } = require("obsidian");
      module.exports = class P extends Plugin { onload() { this.app.workspace.updateOptions(); } };`;
    const host = new PluginHost();
    let changes = 0;
    host.onChange = () => changes++;
    await host.load({ id: "p", name: "P" }, src);
    expect(changes).toBeGreaterThanOrEqual(1);
  });

  it("keeps editorCheckCallback commands", async () => {
    const src = `
      const { Plugin } = require("obsidian");
      module.exports = class P extends Plugin {
        onload() { this.addCommand({ id: "c", name: "C", editorCheckCallback: (checking) => !checking }); }
      };`;
    const host = new PluginHost();
    await host.load({ id: "p", name: "P" }, src);
    expect(host.commands()[0].editorCheckCallback!(false, null, null)).toBe(true);
  });
});

import { EditorView } from "@codemirror/view";
import { ObsidianEditor } from "../src/plugins/editor";
import { MarkdownView } from "../src/plugins/host";

describe("Editor shim and command running", () => {
  const makeEditor = (doc: string) => {
    const view = new EditorView({ doc, extensions: [EditorState.allowMultipleSelections.of(true)], parent: document.body });
    return { view, editor: new ObsidianEditor(view) };
  };

  it("applies plugin edits in original coordinates and selects the resulting lines in one undo step",async()=>{
    const {history,undo}=await import("@codemirror/commands");
    const view=new EditorView({doc:"ab",extensions:[history(),EditorState.allowMultipleSelections.of(true)]});
    const editor=new ObsidianEditor(view);
    try {
      editor.transaction({
        changes:[{from:{line:0,ch:0},text:"first\n"},{from:{line:0,ch:2},text:"!"}],
        selections:[{anchor:{line:0,ch:0},head:{line:0,ch:5}},{anchor:{line:1,ch:3},head:{line:1,ch:0}}]
      });
      expect(editor.getSelections()).toEqual(["first","ab!"]);
      expect(undo(view)).toBe(true);
      expect(editor.getValue()).toBe("ab");
    } finally { view.destroy(); }
  });

  it("implements the common Editor API on a CM6 view", () => {
    const { editor } = makeEditor("hello\nworld");
    expect(editor.getValue()).toBe("hello\nworld");
    expect(editor.lineCount()).toBe(2);
    expect(editor.getLine(1)).toBe("world");
    editor.setSelection({ line: 0, ch: 1 }, { line: 0, ch: 4 });
    expect(editor.getSelection()).toBe("ell");
    editor.replaceSelection("ipp");
    expect(editor.getValue()).toBe("hippo\nworld");
    expect(editor.getCursor("to")).toEqual({ line: 0, ch: 4 });
    editor.replaceRange("W", { line: 1, ch: 0 }, { line: 1, ch: 1 });
    expect(editor.getRange({ line: 1, ch: 0 }, { line: 1, ch: 5 })).toBe("World");
    expect(editor.offsetToPos(editor.posToOffset({ line: 1, ch: 2 }))).toEqual({ line: 1, ch: 2 });
  });

  it("preserves multiple plugin selections and clips positions at document boundaries", () => {
    const {editor,view} = makeEditor("one\ntwo");
    try {
      editor.setLine(1,"next");
      editor.setSelections([{anchor:{line:0,ch:3},head:{line:0,ch:0}}, {anchor:{line:1,ch:4}}],1);
      expect(editor.getCursor()).toEqual({line:1,ch:4});
      expect(editor.listSelections()[0].head.ch).toBe(0);
      expect(editor.somethingSelected()).toBe(true);
      editor.replaceSelection("!");
      expect(editor.getValue()).toBe("!\nnext!");
      expect(editor.posToOffset({line:1,ch:-2})).toBe(2);
      expect(editor.offsetToPos(100)).toEqual({line:1,ch:5});
    } finally { view.destroy(); }
  });

  const editorPlugin = `
    const { Plugin, MarkdownView } = require("obsidian");
    module.exports = class P extends Plugin {
      onload() {
        this.addCommand({ id: "up", name: "Uppercase", hotkeys: [{ modifiers: ["Mod", "Shift"], key: "U" }],
          editorCallback: (editor) => editor.setValue(editor.getValue().toUpperCase()) });
        this.addCommand({ id: "sel", name: "Needs selection",
          editorCheckCallback: (checking, editor) => { if (!editor.somethingSelected()) return false; if (!checking) editor.replaceSelection("X"); return true; } });
        this.addCommand({ id: "active", name: "Active view",
          callback: () => { const v = this.app.workspace.getActiveViewOfType(MarkdownView); v && v.editor.setValue("viewed"); } });
      }
    };`;

  it("runs editor commands against the active editor and reports hotkeys", async () => {
    const { editor } = makeEditor("abc");
    const host = new PluginHost();
    host.activeView = new MarkdownView(editor);
    await host.load({ id: "p", name: "P" }, editorPlugin);
    expect(host.hotkeys()).toEqual([{ key: "Mod-Shift-u", commandId: "p:up" }]);
    expect(host.runCommand("p:up")).toBe(true);
    expect(editor.getValue()).toBe("ABC");
    expect(host.runCommand("p:sel")).toBe(false); // check callback declines without a selection
    editor.setSelection({ line: 0, ch: 0 }, { line: 0, ch: 1 });
    expect(host.runCommand("p:sel")).toBe(true);
    expect(editor.getValue()).toBe("XBC");
    expect(host.runCommand("p:active")).toBe(true);
    expect(editor.getValue()).toBe("viewed");
    expect(host.runCommand("p:missing")).toBe(false);
  });

  it("reports command errors through notify instead of throwing", async () => {
    const notices: string[] = [];
    const host = new PluginHost(undefined, (m) => notices.push(m));
    const src = `const { Plugin } = require("obsidian");
      module.exports = class P extends Plugin { onload() { this.addCommand({ id: "x", name: "Boom", callback: () => { throw new Error("bad"); } }); } };`;
    await host.load({ id: "p", name: "P" }, src);
    expect(host.runCommand("p:x")).toBe(false);
    expect(notices).toEqual(["Boom: bad"]);
  });
});


import {appendSnippets,snippetSettings} from "../src/plugins/snippets";
it("imports only snippet settings and rejects invalid array entries",()=>{
  const items=[{trigger:"(a+)",replacement:"$0",options:"rtA"}];
  expect(JSON.parse(snippetSettings(JSON.stringify(items)).snippets)).toEqual(items);
  expect(snippetSettings(JSON.stringify({snippets:"[/* custom */]",other:true}))).toEqual({snippets:"[/* custom */]"});
  for(const bad of ["[]","{}","[{}]",JSON.stringify([{...items[0],trigger:"("}])])
    expect(()=>snippetSettings(bad)).toThrow();
});

it("adds snippets without evaluating the plugin's default JavaScript",()=>{
  const source="export default [ // defaults\n {trigger:'mk',replacement:()=>foo()} ]";
  const items=[{trigger:"zzq",replacement:"$0",options:"tA"}];
  const result=appendSnippets(source,items);
  expect(result).toContain(source.slice(source.indexOf("//")));
  expect(()=>appendSnippets(result,items)).toThrow(/이미/);
  expect(()=>appendSnippets("makeSnippets()",items)).toThrow();
});

it("merges arrays, allows the same trigger in different modes and rejects duplicate definitions",()=>{
  const item={trigger:"mk",replacement:"$0",options:"tA"};
  const merged=appendSnippets(JSON.stringify([item]),[{...item,options:"mA"}] as typeof item[]);
  expect(JSON.parse(merged)).toHaveLength(2);
  expect(()=>snippetSettings(JSON.stringify([item,item]))).toThrow(/중복/);
  expect(()=>snippetSettings(JSON.stringify({snippets:JSON.stringify([item,item])}))).toThrow(/중복/);
});

it.each([true,false])("ignores a superseded asynchronous plugin load (reject=%s)",async reject=>{
 const host=new PluginHost();
 const late=host.load(manifest,`module.exports=class extends require("obsidian").Plugin {
   async onload(){
     await Promise.resolve();
     this.addCommand({id:"stale",name:"Stale"});
     this.registerEditorExtension([]);
     this.addSettingTab({display(){}});
     if(${reject}) throw new Error("old load failed");
   }
 }`,".stale{}");
 const active=await host.load(manifest,toy);
 expect((await late).loaded).toBe(false);
 expect(active.loaded).toBe(true);
 expect(host.commands().map(c=>c.id)).toEqual(["toy:hello"]);
 expect(host.extensions()).toHaveLength(1);
 expect(host.settingTabs("toy")).toHaveLength(0);
 expect(document.querySelector('style[data-plugin="toy"]')).toBeNull();
 host.unload("toy");
});

describe("editor plugin interoperability", () => {
  it("replaces reversed and multi-line selections atomically and preserves the main cursor", async () => {
    const {history,undo}=await import("@codemirror/commands");
    const view=new EditorView({doc:"abc def",extensions:[history(),EditorState.allowMultipleSelections.of(true)]});
    const editor=new ObsidianEditor(view);
    const p=(ch:number)=>({line:0,ch});
    try {
      editor.setSelections([{anchor:p(3),head:p(0)},{anchor:p(4),head:p(7)}],1);
      expect(editor.getRange(p(3),p(0))).toBe("abc");
      expect(()=>editor.replaceSelections(["one"])).toThrow(RangeError);
      editor.replaceSelections(["가\r\n나","xyz"]);
      expect(editor.getValue()).toBe("가\n나 xyz");
      expect(editor.getCursor()).toEqual({line:1,ch:5});
      expect(undo(view)).toBe(true);
      expect(editor.getValue()).toBe("abc def");
      editor.replaceRange("A",p(3),p(0));
      expect(editor.getValue()).toBe("A def");
    } finally { view.destroy(); }
  });

  it("dispatches editor changes after CM updates and detaches listeners on reload and unload",async()=>{
    const host=new PluginHost();
    const src=`const {Plugin,Events}=require("obsidian");
      module.exports=class extends Plugin {
        onload(){
          const w=this.app.workspace, events=new Events();
          const fail=()=>this.count+=100;
          this.count=0;
          events.on("run",fail); events.off("run",fail);
          w.offref(w.on("editor-change",fail));
          events.on("run",function(){this.count++},this);
          this.registerEvent(w.on("editor-change",(editor,view)=>{
            if(view.editor===editor) events.trigger("run");
            if(editor.getValue()==="first") editor.setValue("changed");
          }));
          w.on("editor-change",()=>this.count++);
          this.addCommand({id:"count",name:"Count",callback:()=>{document.title=String(this.count)}});
        }
      }`;
    const title=document.title;
    const view=new EditorView({doc:"initial"});
    const editor=new ObsidianEditor(view);
    host.activeView=new MarkdownView(editor);
    try {
      expect((await host.load(manifest,src)).loaded).toBe(true);
      const {StateEffect}=await import("@codemirror/state");
      view.dispatch({effects:StateEffect.appendConfig.of(host.stateFields())});
      editor.setCursor({line:0,ch:1});
      editor.setValue("first");
      await Promise.resolve(); await Promise.resolve();
      expect(editor.getValue()).toBe("changed");
      host.runCommand("toy:count");
      expect(document.title).toBe("4");
      editor.setValue("first");
      host.unload("toy");
      await Promise.resolve();
      expect(editor.getValue()).toBe("first");
      expect((await host.load(manifest,src)).loaded).toBe(true);
      editor.setValue("second");
      await Promise.resolve();
      host.runCommand("toy:count");
      expect(document.title).toBe("2");
    } finally {host.unload("toy");view.destroy();document.title=title;}
  });
});
