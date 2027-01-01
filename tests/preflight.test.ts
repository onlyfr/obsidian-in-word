import {parseAttachment} from "../src/body/note-syntax";
import {expect,it} from "vitest";
import {EditorView} from "@codemirror/view";
import {prepareReview} from "../src/taskpane/preflight";
import {checkNote,reviewIssues} from "../src/body/preflight";

it("keeps original offsets after metadata and comments and checks duplicate files only once",()=>{
 const source="---\ntitle: ![[meta.png]]\n---\n%% ![[private.png]] %%\n한글 😀 ![[a.png|30]]\n![[a.png]]\n$broken\n![[note.pdf]]\n[^lost]";
 const note=checkNote(source);
 expect(note.files).toEqual(["a.png"]);
 const warnings=reviewIssues(note,["a.png"]);
 expect(warnings.map(i=>i.kind)).toEqual(["missing","missing","math","embed","reference"]);
 expect(warnings.map(i=>source.slice(i.from,i.to))).toEqual(["![[a.png|30]]","![[a.png]]","$","![[note.pdf]]","[^lost]"]);
});
it("skips math literals, prices, escaped dollars, code, comments and valid definitions",()=>{
 const note=checkNote("Cost $12 and $30\n\\$literal\n$x$ $$y$$\n`![[no.png]] $x`\n%%$bad%%\n\n~~~txt\n$broken\n![[skip.png]]\n~~~\n\ntext[^yes]\n\n[^yes]: fine");
 expect(note.files).toEqual([]);
 expect(note.equations).toBe(2);
 expect(note.issues).toEqual([]);
});
it("flags incomplete display math and unsupported diagram blocks without scanning examples",()=>{
 const note=checkNote("~~~mermaid\n![[x.png]]\n~~~\n\n$$\ny");
 expect(reviewIssues(note,[]).map(i=>i.kind)).toEqual(["diagram","math"]);
});
it("leaves clean input alone and checks each attachment option",()=>{
 const note=checkNote("![[ok.JPG|center|50]]\n![[a.png|bad|wrong]]");
 expect(note.files).toEqual(["ok.JPG"]);
 expect(reviewIssues(note,[]).map(i=>i.kind)).toEqual(["embed"]);
});

it("keeps scan offsets in sync with conversion for comments and front matter",async()=>{
 const {renderNativeRich}=await import("../src/body/native-rich");
 for(const source of ["---\ntitle: Example\n---\n$x$ $x$","%%hidden%% $x$\n\n~~~\n$code$\n~~~","a $$x$$ b"]){
   const note=checkNote(source);
   const opts={sizePt:11,color:"#000000"};
   const baseline=await renderNativeRich(source,"hybrid",opts);
   expect(await renderNativeRich(source,"hybrid",opts,undefined,note.scan)).toEqual(baseline);
 }
});
it("ignores fenced diagrams in omitted comments",()=>{
 expect(checkNote("%%\n~~~mermaid\ngraph\n~~~\n%%\ntext").issues).toEqual([]);
});

it("catches inline math adjacent to Korean text and an invalid closing delimiter",()=>{
 expect(checkNote("한글$x\n$x $").issues.map(i=>i.from)).toEqual([2,5]);
});

it("does not show a clean review, pages warnings, and refuses stale approvals",async()=>{
 const {stripEquationLabels}=await import("../src/body/native-port");
 const view=new EditorView({doc:"ordinary",parent:document.body});
 const proto=HTMLDialogElement.prototype;
 const show=Object.getOwnPropertyDescriptor(proto,"showModal");
 const close=Object.getOwnPropertyDescriptor(proto,"close");
 const language=document.documentElement.lang;
 try {
   document.documentElement.lang="en";
   proto.showModal=function(){this.open=true;};
   proto.close=function(value=""){this.returnValue=value;this.open=false;this.dispatchEvent(new Event("close"));};
   expect(await prepareReview("ordinary",view).show([])).toBe(true);
   expect(document.getElementById("note-review")).toBeNull();
   const source="![[a.png]]\n".repeat(52);
   view.dispatch({changes:{from:0,to:8,insert:source}});
   const review=prepareReview(source,view);
   const first=review.show(["a.png"]);
   const dialog=document.querySelector<HTMLDialogElement>("#note-review")!;
   expect(dialog.textContent).toContain("52 warnings");
   expect(dialog.querySelectorAll("small")).toHaveLength(40);
   dialog.querySelector<HTMLButtonElement>(".review-list button:last-child")!.click();
   expect(dialog.querySelectorAll("small")).toHaveLength(52);
   dialog.close();
   expect(await first).toBe(false);
   view.dispatch({changes:{from:source.length,insert:"[^missing]"}});
   const mixed=prepareReview(view.state.doc.toString(),view);
   const filtered=mixed.show(["a.png"]);
   const filter=document.querySelector<HTMLSelectElement>("#note-review select")!;
   expect(filter.getAttribute("aria-label")).toBe("Warning type");
   expect(filter.options[0].textContent).toBe("All warnings (53)");
   filter.value="reference";
   filter.dispatchEvent(new Event("change"));
   expect(document.querySelectorAll(".review-list small")).toHaveLength(1);
   filter.value="missing";
   filter.dispatchEvent(new Event("change"));
   expect(document.querySelectorAll(".review-list small")).toHaveLength(40);
   document.querySelector<HTMLDialogElement>("#note-review")!.close();
   expect(await filtered).toBe(false);
   view.dispatch({changes:{from:source.length,to:view.state.doc.length}});
   const second=prepareReview(source,view).show(["a.png"]);
   view.dispatch({changes:{from:0,insert:"changed"}});
   document.querySelector<HTMLButtonElement>("#note-review footer button:last-child")!.click();
   expect(await second).toBe(false);
   const table="A|B\n---|---\na|b|lost";
   view.dispatch({changes:{from:0,to:view.state.doc.length,insert:table}});
   const blocked=prepareReview(table,view).show([]);
   expect(document.querySelectorAll("#note-review footer button")).toHaveLength(1);
   document.querySelector<HTMLButtonElement>("#note-review .review-list button")!.click();
   expect(await blocked).toBe(false);
   expect(view.state.sliceDoc(view.state.selection.main.from,view.state.selection.main.to)).toBe("a|b|lost");
   const objects=[1,2].map(n=>"$x$<!-- Word 개체 "+n+" -->");
   const draft=objects.join(" ").replace("x","y")+"\n[^lost]";
   view.dispatch({changes:{from:0,to:view.state.doc.length,insert:draft}});
   const removed:{at:number;length:number}[]=[];
   const cleaned=stripEquationLabels(draft,objects,removed);
   const mapped=prepareReview(cleaned,view,removed);
   for(const report of [undefined,{nativeCount:2,imageCount:0,attachments:0,missing:0,seconds:"1"}]){
     const pending=mapped.show([],[],report);
     const row=document.querySelector<HTMLButtonElement>(".review-list button")!;
     expect(row.querySelector("small")!.textContent).toBe("[^lost]");
     row.click();
     expect(await pending).toBe(false);
     expect(view.state.sliceDoc(view.state.selection.main.from,view.state.selection.main.to)).toBe("[^lost]");
   }
   expect(document.getElementById("note-review")).toBeNull();
 } finally {
   if(show) Object.defineProperty(proto,"showModal",show);else Reflect.deleteProperty(proto,"showModal");
   if(close) Object.defineProperty(proto,"close",close);else Reflect.deleteProperty(proto,"close");
   document.documentElement.lang=language;
   view.destroy();
 }
});

it("recognizes indented footnote bodies without consuming an unindented paragraph",()=>{
 const s="A[^a] B[^b] C[^c]\n\n[^a]:\n    ok\n[^b]:\n\talso ok\n[^c]:\nnot a note";
 expect(checkNote(s).issues.map(i=>s.slice(i.from,i.to))).toEqual(["[^c]","[^c]"]);
});

it("does not reject duplicate-looking definitions hidden inside comments during scanning",()=>{
 expect(()=>checkNote("A[^a]\n\n[^a]: one\n    two\n%%\n[^a]: hidden\n%%")).not.toThrow();
});

it("keeps unmatched backticks from hiding equations and attachments in later blocks",async()=>{
 const {renderNativeRich}=await import("../src/body/native-rich");
 const source=["`ok` stray`","$x$ ![[a.png]]","~~~\n$literal$\n~~~","$$y$$","![[map.excalidraw|90]] `ok`"].join("\n\n");
 const note=checkNote(source);
 expect(note.files).toEqual(["a.png","map.excalidraw.png"]);
 expect(note.scan.equations.map(e=>e.latex)).toEqual(["x","y"]);
 const result=await renderNativeRich(source,"hybrid",{sizePt:11,color:"#000000"},undefined,note.scan);
 expect(result.objects).toHaveLength(4);
 expect(result.objects[3]).toMatchObject({source:"![[map.excalidraw|90]]",file:"map.excalidraw.png",width:90});
 expect(result.html).toContain("$literal$");
 expect(reviewIssues(note,["map.excalidraw.png"]).map(e=>e.kind)).toEqual(["missing"]);
});
it("allows multiline inline code but not across list items, headings or paragraphs",()=>{
 const source=["`multi","$literal$`","- stray`","- $a$","# $b$ `title`","","``open","","$c$ ``code``"].join("\n");
 expect(checkNote(source).scan.equations.map(m=>m.latex)).toEqual(["a","b","c"]);
});

it("keeps vault image aliases separate from paths and dimensions",()=>{
 expect(parseAttachment("a.png|%")).toEqual({file:"a.png",size:undefined,align:""});
 expect(parseAttachment("img/a.png\\|wave (a)\\|200x100 ")).toEqual({file:"img/a.png",size:[200,100],align:""});
 expect(parseAttachment("a.png|left|200 ")).toEqual({file:"a.png",size:[200],align:"left"});
 expect(parseAttachment("a.png|200x")).toBeNull();
});

it("distinguishes numbered aliases from malformed image dimensions",()=>{
 expect(parseAttachment("fig.png|2024 회로도|300")?.size).toEqual([300]);
 expect(parseAttachment("fig.png|1번 그림")?.file).toBe("fig.png");
 expect(parseAttachment("fig.png|alias|center")?.align).toBe("center");
 expect(parseAttachment("fig.png|2번|right|300x200")).toEqual({file:"fig.png",align:"right",size:[300,200]});
 for(const bad of ["200x","x300","300x2x1","123456","alias|200x","alias|bad"])
   expect(parseAttachment("fig.png|"+bad)).toBeNull();
});

it("treats TeX and comment delimiters inside attachment names and aliases as data",async()=>{
 const {renderNativeRich}=await import("../src/body/native-rich");
 const source="%%hide%% ![[a%%test%%.png|$x$|300]] $x$ ![[b.png|$x$]]";
 const note=checkNote(source);
 expect(note.equations).toBe(1);
 const result=await renderNativeRich(source,"hybrid",{sizePt:11,color:"#000000"},undefined,note.scan);
 expect(result.objects.map(o=>o.file)).toEqual(["a%%test%%.png",undefined,"b.png"]);
 expect(result.objects[0]).toMatchObject({source:"![[a%%test%%.png|$x$|300]]",width:300});
 expect(result.objects[2].source).toBe("![[b.png|$x$]]");
 expect(result.warnings).toEqual([]);
});
it("checks exactly the files inserted outside escapes, links and footnotes",async()=>{
 const {renderNativeRich}=await import("../src/body/native-rich");
 const source="\\![[a.png]] [![[b.png]]](https://example.com) ![[c.png]] A[^n]\n\n[^n]: ![[d.png]]";
 const note=checkNote(source);
 const result=await renderNativeRich(source,"hybrid",{sizePt:11,color:"#000000"},undefined,note.scan);
 expect(note.files).toEqual(["c.png"]);
 expect(result.objects.filter(o=>o.file).map(o=>o.file)).toEqual(note.files);
 expect(result.html).toContain("![[a.png]]");
 expect(result.objects.find(o=>o.footnote)?.footnote).toBe("![[d.png]]");
});

it("keeps file checks and original ranges stable across comments and escaped table pipes",async()=>{
 const {renderNativeRich}=await import("../src/body/native-rich");
 const cell="![[pic.png\\|$z$\\|80]]";
 const source="---\ntitle: test\n---\n%%hidden%%\n| Image | Formula |\n|---|---|\n| "+cell+" | $x$ |\n\n!%%skip%%[[joined.png]]";
 const note=checkNote(source);
 expect(note.files).toEqual(["pic.png"]);
 const [issue]=reviewIssues(note,note.files);
 expect(source.slice(issue.from,issue.to)).toBe(cell);
 const result=await renderNativeRich(source,"hybrid",{sizePt:11,color:"#000000"},undefined,note.scan);
 expect(result.objects).toHaveLength(2);
 expect(result.objects[0]).toMatchObject({file:"pic.png",source:cell,width:80});
 expect(result.stats.nativeCount).toBe(1);
 expect(result.html).toContain("![[joined.png]]");
});

it.each(["|[[Topic|Alias]]|Final|","|[[Topic\\|Alias]]|Final|","[[Topic|Alias]] | Final"])("keeps both table cells for %s",async row=>{
 const {renderNativeRich}=await import("../src/body/native-rich");
 const src="|A|B|\n|---|---|\n"+row;
 const {html}=await renderNativeRich(src,"hybrid",{sizePt:11,color:"#000000"});
 const doc=new DOMParser().parseFromString(html,"text/html");
 expect([...doc.querySelectorAll("td")].map(cell=>cell.textContent)).toEqual(["Alias","Final"]);
 expect(doc.querySelector("a")?.getAttribute("href")).toBe("obsidian://open?file=Topic");
});
it.each(["extra","$x$","![[last.png]]"])("blocks silent truncation of %s and points to its source line",async extra=>{
 const {renderNativeRich}=await import("../src/body/native-rich");
 const row="|one|two|"+extra+"|";
 const src="---\ntitle: Note\n---\n%%omit%%\n$$\nx=2\n$$\n\n|A|B|\n|---|---|\n"+row;
 const note=checkNote(src);
 expect(note.scan.blocked).toBe(true);
 const issue=note.issues.find(i=>i.kind==="overflow")!;
 expect(src.slice(issue.from,issue.to)).toBe(row);
 await expect(renderNativeRich(src,"hybrid",{sizePt:11,color:"#000000"})).rejects.toThrow("누락");
});
it("keeps escaped pipes, aliases and fenced examples distinct",()=>{
 const source="[[A|B]] and [[C|D]]\n\n~~~\n|a|b|\n|---|---|\n|[[A|B]]|c|d|\n~~~\n\n|A|B|\n|---|---|\n|a\\|b|c|";
 const {scan}=checkNote(source);
 expect(scan.blocked).toBe(false);
 expect(scan.html).toContain("[[A|B]]|c|d");
 expect(scan.html).toContain('file=A">B</a>');
});
it("keeps dollar pairs in URLs, titles and image sources out of Word Find",async()=>{
 const {renderNativeRich}=await import("../src/body/native-rich");
 const src='[link](https://example.org/$v$/ "note $a$") and ![pic](https://example.org/$b$.png) $y$';
 const note=checkNote(src);
 expect(note.scan.equations.map(e=>e.latex)).toEqual(["y"]);
 const {html,objects}=await renderNativeRich(src,"hybrid",{sizePt:11,color:"#000000"},undefined,note.scan);
 expect(objects).toHaveLength(1);
 expect(html).toContain('href="https://example.org/$v$/" title="note $a$"');
 expect(html).toContain('src="https://example.org/$b$.png"');
 expect(html.split(objects[0].marker)).toHaveLength(2);
});
it("requires a unique visible body marker before dispatch",async()=>{
 const {renderNativeRich}=await import("../src/body/native-rich");
 for(const html of ['<p title="OWBNATIVEMATH0END">x</p>',"<p>OWBNATIVEMATH0END OWBNATIVEMATH0END</p>"]){
   const {scan}=checkNote("$x$");
   await expect(renderNativeRich("$x$","hybrid",{sizePt:11,color:"#000000"},undefined,{...scan,html})).rejects.toThrow("위치");
 }
});
it("preserves digits between equations without consuming prices",()=>{
 expect(checkNote("$y$2$z$").scan.equations.map(e=>e.latex)).toEqual(["y","z"]);
 expect(checkNote("$2$3$4$",true).scan.equations.map(e=>e.latex)).toEqual(["2","4"]);
 expect(checkNote("$2$3").scan.equations).toHaveLength(0);
});

it("keeps dollar signs and comment delimiters literal in wikilink paths and aliases",async()=>{
 const {renderNativeRich}=await import("../src/body/native-rich");
 const src="[[Budget $x$#50%%|$10%% off]] %%private%% $y$";
 const note=checkNote(src);
 expect(note.scan.equations.map(eq=>eq.latex)).toEqual(["y"]);
 const {html,objects}=await renderNativeRich(src,"hybrid",{sizePt:11,color:"#000000"},undefined,note.scan);
 const a=new DOMParser().parseFromString(html,"text/html").querySelector("a");
 expect(a?.textContent).toBe("$10%% off");
 expect(a?.getAttribute("href")).toBe("obsidian://open?file="+encodeURIComponent("Budget $x$#50%%"));
 expect(html).not.toContain("private");
 expect(objects).toHaveLength(1);
});
