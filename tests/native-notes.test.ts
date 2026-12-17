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
     expect(doc.querySelector("blockquote br")).toBeTruthy();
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
