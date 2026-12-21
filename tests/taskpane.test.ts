import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import {EditorView} from "@codemirror/view";
import {readFileSync} from "node:fs";
const markup=new DOMParser().parseFromString(readFileSync('src/taskpane/index.html','utf8'),'text/html').body.innerHTML;

describe("native task pane", () => {
  let bridge:EventTarget;
  const send=(data:object)=>bridge.dispatchEvent(new MessageEvent("message",{data}));
  const select=(text:string)=>send({kind:"selection",readId:"r1",sidecars:[],blockData:[{kind:null,text}]});
  beforeEach(()=>{
    vi.resetModules();
    localStorage.clear();
    document.body.innerHTML=markup;
    bridge=Object.assign(new EventTarget(),{postMessage:vi.fn()});
    vi.stubGlobal("chrome",{webview:bridge});
    vi.doMock("../src/taskpane/plugins-ui",()=>({initPlugins:async()=>({})}));
  });
  afterEach(()=>{
    vi.doUnmock("@codemirror/lang-markdown");
    vi.unstubAllGlobals();
    const content=document.querySelector<HTMLElement>(".cm-content");
    if(content) EditorView.findFromDOM(content)?.destroy();
  });
  const settle=()=>new Promise(resolve=>setTimeout(resolve,50));
  it("requests settings and keeps language failures visible",async()=>{
    vi.doMock("@codemirror/lang-markdown",()=>{throw new Error("chunk failed");});
    await import("../src/taskpane/taskpane");
    await settle();
    expect((bridge as import('../src/taskpane/apply-protocol').Bridge).postMessage).toHaveBeenCalledWith("fonts:get");
    expect(document.getElementById("status")!.textContent).toContain("마크다운 언어 지원을 불러오지 못했습니다");
  });
  it("retranslates Word errors and toolbar commands without translating the draft",async()=>{
    await import("../src/taskpane/taskpane");
    await settle();
    const language=document.querySelector<HTMLSelectElement>("#ui-language")!;
    const status=document.getElementById("status")!;
    const editor=EditorView.findFromDOM(document.querySelector(".cm-content")!)!;
    const message="선택 영역이 이동했습니다. 다시 적용하세요.";
    editor.dispatch({changes:{from:0,insert:message}});
    language.value="en";
    language.dispatchEvent(new Event("change"));
    send({kind:"read-error",message});
    await vi.waitFor(()=>expect(status.textContent).toBe("The selection moved. Apply again."));
    expect(document.querySelector("#format-tools button")?.getAttribute("aria-label")).toBe("Bold");
    expect(editor.contentDOM.textContent).toBe(message);
    language.value="ko";
    language.dispatchEvent(new Event("change"));
    expect(status.textContent).toBe(message);
    expect(document.querySelector("#format-tools button")?.getAttribute("aria-label")).toBe("굵게");
    expect(editor.state.doc.toString()).toBe(message);
  });

  it("only requests native restoration for the exact full-body read and unchanged draft",async()=>{
    await import("../src/taskpane/taskpane");
    const editor=EditorView.findFromDOM(document.querySelector(".cm-content")!)!;
    const post=vi.mocked((bridge as import('../src/taskpane/apply-protocol').Bridge).postMessage);
    send({kind:"selection",readId:"one",sidecars:[],blockData:[{kind:"표",text:""},{kind:null,text:"end"}]});
    await vi.waitFor(()=>expect(editor.state.doc.toString()).toContain("[Word 원본 표 1]"));
    const apply=async(id:string,restoreId?:string)=>{
      send({kind:"apply",id,restoreId,direct:true,partial:false});
      return vi.waitFor(()=>{
        const result=post.mock.calls.map(([v])=>v).filter(v=>v.startsWith("apply:"))
          .map(v=>JSON.parse(v.slice(6))).find(v=>v.id===id);
        expect(result).toBeDefined();
        return result;
      });
    };
    expect((await apply("a")).kind).toBe("error");
    expect((await apply("b","old")).kind).toBe("error");
    expect(await apply("c","one")).toEqual({id:"c",kind:"restore",readId:"one"});
    editor.dispatch({changes:{from:0,to:editor.state.doc.length,insert:"replacement"}});
    expect((await apply("d","one")).error).toContain("실행 취소");
  });

  it("shows one toolbar without the obsolete web apply button",()=>{
    expect(document.querySelector("header #format-tools")).not.toBeNull();
    expect(document.querySelector("#apply")).toBeNull();
    expect(document.querySelector("#open-drafts")?.textContent).toBe("저장된 초안");
  });

  it("keeps edits made while confirming a new selection",async()=>{
    await import("../src/taskpane/taskpane");
    const editor=EditorView.findFromDOM(document.querySelector(".cm-content")!)!;
    editor.dispatch({changes:{from:0,insert:"old"}});
    select("replacement");
    await settle();
    editor.dispatch({changes:{from:3,insert:" draft"}});
    document.getElementById("inline-confirm-yes")!.click();
    await settle();
    expect(editor.state.doc.toString()).toBe("old draft");
  });
  it('applies and saves editor appearance without replacing the document',async()=>{
    await import('../src/taskpane/taskpane');
    select('saved **text**');
    await vi.waitFor(()=>expect(document.querySelector('.cm-content')?.textContent).toBe('saved **text**'));
    const content=document.querySelector('.cm-content') as HTMLElement;
    const numbers=document.getElementById('editor-line-numbers') as HTMLInputElement;
    numbers.checked=false;numbers.dispatchEvent(new Event('change'));
    const wrap=document.getElementById('editor-wrap') as HTMLInputElement;
    wrap.checked=false;wrap.dispatchEvent(new Event('change'));
    const size=document.getElementById('editor-font-size') as HTMLSelectElement;
    size.value='18';size.dispatchEvent(new Event('change'));
    expect(document.querySelector('.cm-lineNumbers')).toBeNull();
    expect(document.querySelector('.cm-lineWrapping')).toBeNull();
    expect(JSON.parse(localStorage.getItem('oiw:editor-options')!)).toEqual({lineNumbers:false,wrap:false,fontSize:18});
    // Options reconfigure the same editor instead of creating a new view.
    expect(document.querySelector('.cm-content')).toBe(content);
    expect(content.textContent).toBe('saved **text**');
  });
  it('restores saved editor appearance on startup',async()=>{
    localStorage.setItem('oiw:editor-options',JSON.stringify({lineNumbers:false,wrap:false,fontSize:20}));
    await import('../src/taskpane/taskpane');await settle();
    expect((document.getElementById('editor-line-numbers') as HTMLInputElement).checked).toBe(false);
    expect((document.getElementById('editor-wrap') as HTMLInputElement).checked).toBe(false);
    expect((document.getElementById('editor-font-size') as HTMLSelectElement).value).toBe('20');
    expect(document.querySelector('.cm-lineNumbers')).toBeNull();expect(document.querySelector('.cm-lineWrapping')).toBeNull();
  });
  it('refuses a settings transfer during Word apply, then refreshes options without replacing the editor document',async()=>{
    let transfer:any;
    vi.doMock('../src/taskpane/plugins-ui',()=>({initPlugins:async(...args:any[])=>{transfer=args[4];}}));
    await import('../src/taskpane/taskpane');await settle();
    const editor=EditorView.findFromDOM(document.querySelector(".cm-content")!)!;
    editor.dispatch({changes:{from:0,insert:"![[photo.png]]"}});
    send({kind:"apply",direct:true,id:"1"});
    const action=vi.fn();
    await expect(transfer.exclusive(action)).rejects.toThrow('진행 중');expect(action).not.toHaveBeenCalled();
    send({kind:"cancel-apply",id:"1"});await vi.waitFor(()=>expect((document.getElementById("editor-wrap") as HTMLInputElement).disabled).toBe(false));const content=document.querySelector('.cm-content')!.textContent;
    await transfer.exclusive(async()=>{localStorage.setItem('oiw:editor-options',JSON.stringify({lineNumbers:false,wrap:false,fontSize:18}));transfer.preferencesChanged();});
    expect((document.getElementById('editor-font-size') as HTMLSelectElement).value).toBe('18');expect(document.querySelector('.cm-content')!.textContent).toBe(content);
  });
  it('restores selection style choice and keeps manual controls disabled until manual mode',async()=>{
    localStorage.setItem('oiw:math-output','images');localStorage.setItem('oiw:math-image-appearance-source','selection');
    localStorage.setItem('oiw:math-image-appearance',JSON.stringify({sizePt:16,color:'#2457a6'}));
    await import('../src/taskpane/taskpane');await settle();
    const source=document.getElementById('math-appearance-source') as HTMLSelectElement;
    const size=document.getElementById('math-image-size') as HTMLInputElement;
    expect(source.value).toBe('selection');expect(source.disabled).toBe(false);expect(size.disabled).toBe(true);
    source.value='manual';source.dispatchEvent(new Event('change'));
    expect(size.disabled).toBe(false);expect(size.value).toBe('16');expect(localStorage.getItem('oiw:math-image-appearance-source')).toBe('manual');
  });
});
