import {it,expect} from "vitest";
import {renderNativeRich} from "../src/body/native-rich";
import {readNativeSelection} from "../src/body/native-port";
import {wrapPackage} from "../src/convert/equations";

it("renders only allowlisted note styles and attachments outside code",async()=>{
 const result=await renderNativeRich('<u>abc</u> <mark style="background:#abcdef">hi</mark> <font color="#123456">blue</font><br>![[a.png|center|50]] $x$\n\n|A|B|\n|---|---|\n|![[b.png\\|30]]|ok|\n\n`![[ignore.png]]` <script>bad</script>',"hybrid",{sizePt:11,color:"#000000"});
 expect(result.html).toContain("text-decoration:underline");
 expect(result.html).toContain("background-color:#abcdef");
 expect(result.html).toContain("color:#123456");
 expect(result.html).toContain("<br>");
 expect(result.html).not.toContain("<script>");
 expect(result.objects).toHaveLength(3);
 expect(result.objects[0]).toMatchObject({file:"a.png",align:"center",width:50});
 expect(result.objects[2]).toMatchObject({file:"b.png",width:30});
});

it("reads Word underline, foreground, shading and soft breaks",()=>{
 const xml=wrapPackage('<w:p><w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t>abc</w:t></w:r><w:r><w:br/></w:r><w:r><w:rPr><w:color w:val="123456"/><w:shd w:fill="abcdef"/></w:rPr><w:t>blue</w:t></w:r></w:p>');
 expect(readNativeSelection(xml,"abc\vblue")).toBe('<u>abc</u>\n<mark style="background:#abcdef"><font color="#123456">blue</font></mark>');
});

it("styles every default callout and alias while leaving fenced examples literal",async()=>{
 const groups=["note","abstract summary tldr","info","todo","tip hint important","success check done","question help faq","warning caution attention","failure fail missing","danger error","bug","example","quote cite"];
 for(const group of groups) {
   const colors=new Set<string>();
   for(const name of group.split(" ")) {
     const {html}=await renderNativeRich(`> [!${name.toUpperCase()}]- Title\n> Body`,"hybrid",{sizePt:11,color:"#000000"});
     const doc=new DOMParser().parseFromString(html,"text/html");
     const title=doc.querySelector("strong")!;
     expect(title.style.color).toBeTruthy();
     colors.add(title.style.color);
     expect(doc.querySelector("blockquote")?.textContent).toContain("Body");
     expect(title.closest("p")?.textContent).not.toContain("Body");
     expect(doc.body.textContent).toContain("Body");
   }
   expect(colors.size).toBe(1);
 }
 const {html}=await renderNativeRich("~~~\n> [!check] literal\n~~~","hybrid",{sizePt:11,color:"#000000"});
 expect(html).toContain("[!check] literal");
 expect(html).not.toContain("<strong>");
});

it("renders note highlights and task status outside literal examples",async()=>{
 const src="==중요 **bold**== and `==code==` and a == b and === and \\==literal==\n\n- [ ] Todo\n- [x] **Done**\n- Regular\n\n~~~\n- [x] sample\n~~~";
 const {html}=await renderNativeRich(src,"hybrid",{sizePt:11,color:"#000000"});
 const doc=new DOMParser().parseFromString(html,"text/html");
 expect(doc.querySelector("span strong")?.textContent).toBe("bold");
 expect(doc.querySelectorAll("span")).toHaveLength(1);
 expect(doc.body.textContent).toContain("==code== and a == b and === and ==literal==");
 expect([...doc.querySelectorAll("li")].map(li=>li.textContent)).toEqual(["☐ Todo","☑ Done","Regular"]);
 expect(doc.querySelector("pre")?.textContent).toContain("- [x] sample");
});
it("uses the configured code font while reading formatted text",()=>{
 const xml=wrapPackage('<w:p><w:r><w:rPr><w:rFonts w:ascii="Courier New"/></w:rPr><w:t>sample</w:t></w:r></w:p>');
 expect(readNativeSelection(xml,"sample","Courier New")).toBe("`sample`");
 expect(readNativeSelection(xml,"sample","")).toBe("sample");
});

it("keeps a single Enter, paragraph breaks and callout breaks distinct",async()=>{
 const {html}=await renderNativeRich("가\n나\n\n다\n\n> [!note]\n> A\n> B","hybrid",{sizePt:11,color:"#000000"});
 const doc=new DOMParser().parseFromString(html,"text/html");
 expect(doc.querySelector("p")?.innerHTML).toBe("가<br>나");
 expect(doc.querySelectorAll("blockquote br")).toHaveLength(2);
 expect(doc.querySelectorAll("body > p")).toHaveLength(2);
});
it("resolves aliases and footnotes without consuming code or orphan notes",async()=>{
 const {html,objects}=await renderNativeRich("See [[강의 자료|notes]] [^a] $x$\n\n`[[literal]] [^a]`\n\n[^a]: 설명\n[^b]: keep","hybrid",{sizePt:11,color:"#000000"});
 expect(html).toContain("obsidian://open?file="+encodeURIComponent("강의 자료"));
 expect(html).toContain(">notes</a>");
 expect(html).toContain("[[literal]] [^a]");
 expect(html).toContain("[^b]: keep");
 expect(objects[0]).toMatchObject({footnote:"설명"});
 expect(objects[1].xml).toContain("oMath");
});

it("preserves explicit line breaks, equations and unresolved references",async()=>{
 const {html,objects}=await renderNativeRich("a  \nb\nc<br>d\n$x$\nend [^missing]","hybrid",{sizePt:11,color:"#000000"});
 expect(html).toContain("a<br>b<br>c<br>d<br>"+objects[0].marker+"<br>end [^missing]");
});

it("isolates display math without centering surrounding soft lines or inline math",async()=>{
 const {html,objects}=await renderNativeRich("Intro\n**Before**\n$$\nx^2\n$$\nAfter\nTail\n\nLeft\n$$y$$\n$$z$$\nRight\n\nInline $w$ end","hybrid",{sizePt:11,color:"#000000"});
 const doc=new DOMParser().parseFromString(html,"text/html");
 const rows=[...doc.querySelectorAll("p")];
 expect(rows.map(p=>p.innerHTML)).toEqual(["Intro<br><strong>Before</strong>",objects[0].marker,"After<br>Tail","Left",objects[1].marker,objects[2].marker,"Right","Inline "+objects[3].marker+" end"]);
 expect(rows.map(p=>p.style.textAlign)).toEqual(["","center","","","center","center","",""]);
});
it("keeps block math in its own container in lists, cells and quotes",async()=>{
 const {html,objects}=await renderNativeRich("- item\n  $$a$$\n  tail\n\n| h |\n|---|\n| $$b$$ |\n\n> quote\n> $$c$$\n> tail","hybrid",{sizePt:11,color:"#000000"});
 const doc=new DOMParser().parseFromString(html,"text/html");
 for(const [i,selector] of ["li","td","blockquote"].entries())
   expect(doc.querySelector(selector+" p[style*='center']")?.textContent).toBe(objects[i].marker);
});

it("keeps consecutive display math in a cell separate and leaves no empty boundary paragraphs",async()=>{
 const {html,objects}=await renderNativeRich("$$x$$\n\n| A |\n|---|\n| left $$a$$ middle $$b$$ right |\n\n$$y$$","hybrid",{sizePt:11,color:"#000000"});
 const doc=new DOMParser().parseFromString(html,"text/html");
 expect([...doc.querySelectorAll("body > p")].map(p=>p.textContent)).toEqual([objects[0].marker,objects[3].marker]);
 expect([...doc.querySelectorAll("td p")].map(p=>p.textContent)).toEqual([objects[1].marker,objects[2].marker]);
 expect(doc.querySelector("td")?.textContent).toBe("left "+objects[1].marker+" middle "+objects[2].marker+" right");
});

const render=(source:string)=>renderNativeRich(source,"hybrid",{sizePt:11,color:"#000000"});
it("skips metadata and comments before resolving objects, while keeping literal examples",async()=>{
 const {html,objects}=await render("---\ntitle: Private\n---\nText %%hide ![[secret.png]] $q$%%shown\n%%multi\nline%%\nEnd\n\n`%%code%%`\n\n- Main\n  - Nested\n\n    ~~~txt\n    %%example%% $a$ #tag ^[literal]\n    ~~~");
 expect(objects).toHaveLength(0);
 expect(html).not.toMatch(/Private|secret|multi|hide/);
 expect(html).toContain("Text shown<br>End");
 expect(html).toContain("%%code%%");
 expect(html).toContain("%%example%% $a$ #tag ^[literal]");
 await expect(render("start %%unfinished")).rejects.toThrow("%%");
 await expect(render("%%private%%")).rejects.toThrow();
});
it("renders tags, inline footnotes, section links, extra blank lines and horizontal rules",async()=>{
 const {html,objects}=await render("# 제목\n\n#연구/분류 #123 C# `#literal` 설명^[추가 설명]\n\n---\n\n[[강의#개요|링크]]\n\n\nNext");
 expect(html).toContain('>#연구/분류</span> #123 C#');
 expect(html).toContain("<code");
 expect(html).toContain("border-bottom");
 expect(html).toContain(encodeURIComponent("강의#개요"));
 expect(html).toMatch(/class="MsoNormal"[^>]*>&nbsp;<\/p>/);
 expect(objects).toMatchObject([{footnote:"추가 설명"}]);
});
it("keeps nested style runs stable through repeated Word reads and writes",async()=>{
 const run=(value:string)=>'<w:r><w:rPr><w:b/><w:i/><w:shd w:fill="ffeeaa"/></w:rPr><w:t>'+value+'</w:t></w:r>';
 const xml=wrapPackage("<w:p>"+run("alpha")+run("beta")+"</w:p>");
 const md=readNativeSelection(xml,"alphabeta");
 expect(md.match(/<mark /g)).toHaveLength(1);
 const {html}=await render(md);
 expect(html).toContain("background-color:#ffeeaa");
 expect(html).toMatch(/<(strong|em)><(em|strong)>alphabeta/);
});
it("preserves a title and bounds a foldable callout before the next paragraph",async()=>{
 const {html,objects}=await render("> [!note]- 제목\n> 내용\n\n다음");
 expect(objects).toMatchObject([{fold:"-"},{fold:"end"}]);
 expect(html.indexOf(objects[1].marker)).toBeLessThan(html.indexOf("다음"));
 expect(html).toContain("제목");
});
it("separates aligned image lines without splitting embedded pictures",async()=>{
 const {html}=await render("Before\n![[a.png|center]]\nAfter\n\nleft ![[b.png|center]] right");
 const doc=new DOMParser().parseFromString(html,"text/html");
 expect([...doc.querySelectorAll("p")].map(p=>p.style.textAlign)).toEqual(["","center","",""]);
});

it("keeps empty Word paragraphs between rich blocks without printing the marker",async()=>{
 const {html}=await render("==one==\n\n<!-- word:blank -->\n\nend");
 expect(html).not.toContain("word:blank");
 expect(html.match(/&nbsp;/g)).toHaveLength(1);
});
it("does not leave an extra separator between two regular paragraphs",async()=>{
 expect((await render("A\n\nB")).html).not.toContain("&nbsp;");
});

it("keeps prose between horizontal rules and ignores delimiters in code",async()=>{
 const {html}=await render("---\nOrdinary text\nExample: keep\n---\n\n`#tag ^[note] %%literal%%`");
 expect(html).toContain("Ordinary text");
 expect(html).toContain("Example: keep");
 expect(html).toContain("#tag ^[note] %%literal%%");
});

it("shares a named note across references and keeps inline notes independent",async()=>{
 const source="첫째[^한글] ^[같은 설명] 둘째[^한글] 셋째[^한글]\n\n[^한글]: 같은 설명\n    다음 줄\n\n\t두 번째 문단\n\n본문";
 const {html,objects}=await renderNativeRich(source,"hybrid",{sizePt:11,color:"#000000"});
 expect(objects).toMatchObject([{footnote:"같은 설명\n다음 줄\n\n두 번째 문단"},{footnote:"같은 설명"},{noteRef:objects[0].marker},{noteRef:objects[0].marker}]);
 expect(html).toContain("본문");
 expect(html).not.toContain("다음 줄");
 expect(html).not.toContain("&nbsp;");
});

it("supports an indented definition after a colon and preserves unused lines",async()=>{
 const {html,objects}=await renderNativeRich("A[^a]\r\n\r\n[^a]:\r\n    first\r\n    second\r\n[^unused]: keep\r\n    more\r\nnext","hybrid",{sizePt:11,color:"#000000"});
 expect(objects).toMatchObject([{footnote:"first\nsecond"}]);
 expect(html).toContain("[^unused]: keep<br>    more");
 expect(html).toContain("next");
});

it("keeps code literal and rejects duplicate definitions or math in continuations",async()=>{
 const render=(s:string)=>renderNativeRich(s,"hybrid",{sizePt:11,color:"#000000"});
 expect((await render("    [^code]: sample\n\nsee [^code]")).objects).toEqual([]);
 await expect(render("a[^x]\n\n[^x]: a\n    b\n[^x]: c")).rejects.toThrow("중복");
 await expect(render("a[^x]\n\n[^x]: a\n    $x$")).rejects.toThrow("각주 안");
});

it("sends each distinct equation once while keeping display math and attachments ordered",async()=>{
 const source="Start ![[a.png]]\n\n"+Array(24).fill("a $x$ and $y$").join("\n")+"\n\n$$x$$\n\nEnd^[note]";
 const {objects,html}=await renderNativeRich(source,"hybrid",{sizePt:11,color:"#000000"});
 expect(objects).toHaveLength(51);
 expect(objects.filter(o=>o.xml)).toHaveLength(3);
 expect(objects[3]).toMatchObject({equationRef:objects[1].marker,xml:""});
 expect(objects[49].xml).toContain("oMathPara");
 expect(objects[50]).toMatchObject({footnote:"note"});
 const positions=objects.map(o=>html.indexOf(o.marker));
 expect(positions.every((p,i)=>p>=0 && (!i || p>positions[i-1]))).toBe(true);
});

it("keeps small equation plans self-contained",async()=>{
 const {objects}=await renderNativeRich(Array(23).fill("$x$").join(" "),"hybrid",{sizePt:11,color:"#000000"});
 expect(objects).toHaveLength(23);
 expect(objects.every(o=>o.xml.includes("oMath"))).toBe(true);
});

it("uses Word Normal on generated native paragraphs, including the fast path",async()=>{
 for(const source of ["Body\n\n---\n\n[^unused]: Text",
   "Before\n$$x^2$$\nAfter\n\n> [!note]- Title\n> Body\n\n![[figure.png|center|80]]"]) {
   const {html}=await renderNativeRich(source,"hybrid",{sizePt:11,color:"#000000"});
   const doc=new DOMParser().parseFromString(html,"text/html");
   expect(doc.querySelectorAll("p").length).toBeGreaterThan(1);
   expect(doc.querySelectorAll("p:not(.MsoNormal)")).toHaveLength(0);
 }
});

it.each([6,9,11,12.5,13,36])("sizes Word paragraphs and six heading levels from %ipt",async sizePt=>{
 const fonts={body:"",code:"Consolas",sizePt};
 const headings=Array.from({length:6},(_,i)=>"#".repeat(i+1)+" Heading");
 for(const source of ["Plain",["Body",...headings,"- List","| A | B |\n|---|---|\n| a | b |"].join("\n\n")]) {
   const {html}=await renderNativeRich(source,"hybrid",{sizePt:11,color:"#000000"},fonts);
   const doc=new DOMParser().parseFromString(html,"text/html");
   for(const el of doc.querySelectorAll<HTMLElement>("p,li,td,th")) expect(el.style.fontSize).toBe(sizePt+"pt");
   if(source!=="Plain") [9,6,4,2,1,0].forEach((n,i)=>
     expect(doc.querySelector<HTMLElement>("h"+(i+1))?.style.fontSize).toBe((sizePt+n)+"pt"));
 }
});

it("maps dedicated paragraphs and code to Word styles without inline font overrides",async()=>{
 const fonts={body:"Arial",code:"Consolas",sizePt:12.5,style:"dedicated"};
 const source="# Header\n\nText **bold** `inline`\n\n- List\n\n> Quote\n\n> [!tip] Tip\n\n~~~\ncode\n  indent\n~~~";
 const {html}=await renderNativeRich(source,"hybrid",{sizePt:11,color:"#000000"},fonts);
 const doc=new DOMParser().parseFromString(html,"text/html");
 for(const selector of ["p.OiwHeading1","p.OiwBody strong","li.OiwBody","span.OiwCode","p.OiwQuote","p.OiwCallout","p.OiwCodeBlock br"])
   expect(doc.querySelector(selector),selector).toBeTruthy();
 expect(html).not.toMatch(/font-(size|family)/);
 expect((await renderNativeRich("Plain","hybrid",{sizePt:11,color:"#000000"},{...fonts,body:""})).html).toContain("OiwBody");
});

it("leaves document body and headings to the built-in styles",async()=>{
 const {html}=await renderNativeRich("# Title\n\nBody","hybrid",{sizePt:11,color:"#000000"},{body:"Arial",code:"Consolas",style:"document"});
 expect(html).toContain("<h1>");
 expect(html).toContain('class="MsoNormal"');
 expect(html).not.toMatch(/font-(size|family)|OiwBody/);
});

it("keeps malformed style metadata visible",async()=>{
 const {html}=await renderNativeRich("<!-- word:style class=a3 name=100% -->\nhello","hybrid",{sizePt:11,color:"#000000"});
 expect(html).toContain("100%");
 expect(html).toContain("hello");
});

it("counts repeated equations and attachments once per occurrence",async()=>{
 const source=Array(30).fill("$x$ ![[pic.png]]").join("\n\n");
 const result=await renderNativeRich(source,"hybrid",{sizePt:11,color:"#000000"});
 expect(result.stats).toEqual({nativeCount:30,imageCount:0,attachments:30});
});

it("omits native style markers outside code without shifting warnings",async()=>{
 const marker="<!-- word:style class=a3 name=Quote -->";
 const bad=String.raw`$\nosuchcmd$`;
 const source="First\n"+marker+"\n"+bad+"\n\n~~~\n"+marker+"\n~~~";
 const {html,warnings}=await render(source);
 const body=new DOMParser().parseFromString(html,"text/html").body;
 expect(body.textContent?.split(marker)).toHaveLength(2);
 expect(body.querySelector("code")?.textContent).toContain(marker);
 expect(source.slice(warnings[0].from,warnings[0].to)).toBe(bad);
 await expect(render(marker)).rejects.toThrow("출력할 본문");
});
it("keeps image descriptions with equations recoverable",async()=>{
 const bad=String.raw`$\nosuchcmd$`;
 const source="Before ![part "+bad+" and $x$](url) after $y$";
 const {objects,html,warnings}=await render(source);
 const body=new DOMParser().parseFromString(html,"text/html").body;
 expect(body.querySelector("img")?.getAttribute("alt")).toBe("part "+bad+" and $x$");
 expect(body.textContent).toContain(bad);
 expect(body.textContent).toContain("after");
 expect(objects.map(o=>body.textContent?.split(o.marker).length)).toEqual([2]);
 expect(warnings.map(w=>source.slice(w.from,w.to))).toEqual([bad,"$x$"]);
});
it("treats a selected list subtree as a list but preserves indented code",async()=>{
 const source="    - [ ] Task $x$\n\n        - Child\n\n    - Last";
 const {html,objects}=await render(source);
 const body=new DOMParser().parseFromString(html,"text/html").body;
 expect(body.querySelectorAll("li")).toHaveLength(3);
 expect(body.querySelector("li li")?.textContent).toContain("Child");
 expect(body.textContent).toContain("☐ Task");
 expect(objects).toHaveLength(1);
 expect((await render("    3. Three")).html).toContain("<ol");
 const label=await render("    4.1. Child");
 expect(label.html).toContain("4.1. Child");
 expect(label.html).not.toContain("<code");
 for(const code of ["    a = 2\n    - b","~~~\n    - example\n~~~","Body\n\n    - example"])
   expect((await render(code)).html).toContain("<code");
});

it("does not reuse picture descriptions as repeated equation targets",async()=>{
 const source="![$x$](url) "+Array(25).fill("$x$").join(" ");
 const result=await render(source);
 expect(result.stats).toMatchObject({nativeCount:25,imageCount:0});
 expect(result.objects[0].xml).toContain("<m:oMath>");
 expect(result.objects[1].equationRef).toBe(result.objects[0].marker);
 expect(result.warnings).toEqual([{kind:"alt",from:2,to:5}]);
});
