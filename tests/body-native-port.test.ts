import {expect,it} from "vitest";
import {parseSidecars,upgradePictures,blockMarkdown,protectedPreview,nativeBlockChanges,nativeCellChange,previewReader,splitNativeObjects,stripEquationLabels,readNativeObjects,readNativeTable,readNativeSelection,nativeTextEdit} from "../src/body/native-port";
import {wrapPackage} from "../src/convert/equations";
const W="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const escape=(s:string)=>s.replace(/&/g,'&amp;').replace(/</g,'&lt;');
const plain=(s:string)=>wrapPackage(`<w:p><w:r><w:t xml:space="preserve">${escape(s)}</w:t></w:r></w:p>`);
it.each(['[link](https://example.com)','$x$','a\nb','- list','![x](image.png)','a\0b','a\tb','a\vb'])('refuses unsupported native rendering before dispatch: %s',md=>expect(()=>nativeTextEdit(md)).toThrow());
it('resolves character styles and honors a direct off override',()=>{
 const xml=wrapPackage('<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>bold</w:t></w:r></w:p>').replace('<w:b/>','<w:rStyle w:val="strong"/><w:b w:val="0"/>').replace('</pkg:package>',`<pkg:part pkg:name="/word/styles.xml" pkg:contentType="x"><pkg:xmlData><w:styles xmlns:w="${W}"><w:style w:styleId="strong"><w:rPr><w:b/></w:rPr></w:style></w:styles></pkg:xmlData></pkg:part></pkg:package>`);
 expect(readNativeSelection(xml,'bold')).toBe('bold');
});
it.each(['<br>','`<br>`'])('keeps literal HTML-looking text in native paragraph runs: %s',md=>{
 expect(nativeTextEdit(md)[0].map(r=>r.text).join('')).toContain('<br>');
});
it('preserves selected empty paragraphs including the last one',()=>{
 const xml=wrapPackage('<w:p><w:r><w:t>A</w:t></w:r></w:p><w:p/><w:p/>');
 expect(readNativeSelection(xml,'A\r\r\r')).toBe('A\n\n<!-- word:blank -->\n\n<!-- word:blank -->');
 expect(()=>readNativeSelection(xml,'B\r\r')).toThrow();
});

it('rejects an entire selection containing a nested table',()=>{
 const xml=wrapPackage('<w:p/><w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>');
 expect(()=>readNativeSelection(xml,'\r')).toThrow();
});

it('keeps original packages for both editable and opaque tables',()=>{
 const source=(extra:string)=>wrapPackage('<w:tbl><w:tr><w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>A|B</w:t></w:r>'+extra+'</w:p></w:tc></w:tr></w:tbl>');
 const simple=readNativeTable(source(''));
 expect(simple.markdown).toContain('**A\\|B**');
 for(const extra of ['<w:r><w:drawing/></w:r>','<w:r><w:object/></w:r>','<w:fldSimple/>']){
   const xml=source(extra), result=readNativeTable(xml);
   expect(result.xml).toBe(xml);
   expect(result.markdown).toContain('kind=table');
   expect(result.copies[0].markdown).toBe('| A\\|B |\n| --- |');
 }
});

it("edits only addressed plain cells of an opaque table",()=>{
 const cell=(body:string)=>"<w:tc><w:p>"+body+"</w:p></w:tc>";
 const value=cell("<w:r><w:t>same</w:t></w:r>");
 const image=cell("<w:r><w:drawing/></w:r>");
 const tbl=(row:string)=>wrapPackage("<w:tbl><w:tr>"+row+"</w:tr></w:tbl>");
 const {markdown,planPlain}=readNativeTable(tbl(value+image+value));
 expect(markdown.split("\n").slice(1)).toEqual(["[1행 1열] same","[1행 3열] same"]);
 expect(planPlain!(markdown.replace("3열] same","3열] **literal**"))).toEqual([{row:1,column:3,oldText:"same",text:"**literal**"}]);
 for(const draft of [markdown.replace("3열","2열"),markdown+"\nextra",markdown.slice(1),markdown]) expect(()=>planPlain!(draft)).toThrow();
 expect(readNativeTable(tbl(value+image.replace("<w:p>","<w:tcPr><w:vMerge/></w:tcPr><w:p>"))).planPlain).toBeUndefined();
});

it("maps visible columns beside horizontal merges to Word cell addresses",()=>{
 const plain="<w:tc><w:p><w:r><w:t>same</w:t></w:r></w:p></w:tc>";
 const merged=plain.replace("<w:p>",'<w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p>');
 const xml=wrapPackage("<w:tbl><w:tr>"+plain+merged+plain+merged+plain+"</w:tr></w:tbl>");
 const {markdown,planPlain}=readNativeTable(xml);
 expect(markdown.split("\n").slice(1)).toEqual(["[1행 1열] same","[1행 4열] same","[1행 7열] same"]);
 expect(planPlain!(markdown.replace("7열] same","7열] updated"))).toEqual([{row:1,column:5,oldText:"same",text:"updated"}]);
 for(const value of ["0","-1","1.5","bad","99"])
   expect(readNativeTable(xml.replace('val="2"',`val="${value}"`)).planPlain).toBeUndefined();
});

it("keeps grid positions in the text copy and edits formatted neighbors across vertical continuations",()=>{
 const cell=(props:string,text:string)=>`<w:tc><w:tcPr>${props}</w:tcPr><w:p><w:pPr><w:rPr><w:color w:val="112233"/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Arial"/><w:color w:val="112233"/><w:sz w:val="28"/></w:rPr><w:t>${text}</w:t></w:r></w:p></w:tc>`;
 const merged='<w:gridSpan w:val="2"/>';
 const row=(props:string,text:string)=>"<w:tr>"+cell("", "same")+cell(merged+props,text)+cell("", "same")+"</w:tr>";
 const xml=wrapPackage("<w:tbl>"+row('<w:vMerge w:val="restart"/>',"top")+row("<w:vMerge/>","")+row('<w:vMerge w:val="continue"/>',"")+"</w:tbl>");
 const {markdown,planPlain,copies}=readNativeTable(xml);
 expect(markdown.split("\n").slice(1)).toEqual([1,2,3].flatMap(r=>[`[${r}행 1열] same`,`[${r}행 4열] same`]));
 expect(copies[0].markdown.split("\n").map(line=>line.split("|").slice(1,-1).map(cell=>cell.trim()))).toEqual([
   ["same","top","","same"],["---","---","---","---"],["same","","","same"],["same","","","same"]]);
 expect(planPlain!(markdown.replace("[1행 1열] same","[1행 1열] ").replace("[3행 4열] same","[3행 4열] edited"))).toEqual([
   {row:1,column:1,oldText:"same",text:""},{row:3,column:3,oldText:"same",text:"edited"}]);
 for(const invalid of [xml.replace("restart","continue"),xml.replace('val="2"','val="1"'),xml.replace("continue","unknown")])
   expect(readNativeTable(invalid).planPlain).toBeUndefined();
});

it("keeps nested tables inside one protected outer cell and copies their text into that column",()=>{
 const p=(value:string)=>`<w:p><w:r><w:t>${value}</w:t></w:r></w:p>`;
 const cell=(content:string)=>`<w:tc>${content}</w:tc>`;
 const table=(row:string)=>`<w:tbl><w:tr>${row}</w:tr></w:tbl>`;
 const inner=table(cell('<w:tcPr><w:hMerge/></w:tcPr>'+p("same"))+cell(table(cell(p("deep")))+p("end")));
 const container=cell(p("before")+inner+p("after"));
 const {markdown,planPlain,copies,nestedCells}=readNativeTable(wrapPackage(table(cell(p("same"))+container+cell(p("same")))));
 expect(nestedCells).toBe(1);
 expect(markdown.split("\n").slice(1)).toEqual(["[1행 1열] same","[1행 3열] same"]);
 expect(planPlain!(markdown.replace("3열] same","3열] new"))).toEqual([{row:1,column:3,oldText:"same",text:"new"}]);
 expect(copies[0].markdown.split("\n")[0]).toBe("| same | before same deep end after | same |");
 const protectedOnly=readNativeTable(wrapPackage(table(container+container)));
 expect(protectedOnly.nestedCells).toBe(2);
 expect(protectedOnly.planPlain).toBeUndefined();
});

it('plans one inline cell change and rejects edits outside it',()=>{
 const source="<!-- word:table id=abcd1234 -->\n| A | B |\n| --- | --- |\n| C | D |";
 expect(nativeCellChange(source,source.replace("D |","delta |"))).toMatchObject([{row:2,column:2,oldText:"D",text:"delta"}]);
 const [formatted]=nativeCellChange(source,source.replace("D |","**bold** *italic* ~~strike~~ `code` [link](https://example.com) |"));
 expect(formatted.text).toBe("bold italic strike code link");
 for(const tag of ["<w:b/>","<w:i/>","<w:strike/>","Consolas","HYPERLINK"]) expect(formatted.xml).toContain(tag);
 expect(nativeCellChange(source,source.replace("A | B","X | Y"))).toHaveLength(2);
 for(const draft of [source,source+"\noutside",source.replace("---","---:")])
   expect(()=>nativeCellChange(source,draft)).toThrow();
});

it("maps paragraph insertion and deletion without crossing an object",()=>{
 const blocks=[{kind:null,text:"A"},{kind:null,text:"B"},{kind:"표",text:""}];
 const original="A\n\nB\n\n[표]";
 expect(nativeBlockChanges(blocks,original,"A\n\nNew\n\nB\n\n[표]")).toEqual([{first:0,last:0,text:"A\rNew"}]);
 expect(nativeBlockChanges(blocks,original,"B\n\n[표]")).toEqual([{first:0,last:0,text:"",remove:true}]);
 expect(nativeBlockChanges(blocks,original,"[표]")).toEqual([{first:0,last:1,text:"",remove:true}]);
 expect(nativeBlockChanges(blocks,original,"A\n\n[표]")).toEqual([{first:1,last:1,text:"",remove:true}]);
 expect(()=>nativeBlockChanges(blocks,original,"B")).toThrow();
});

it("keeps unchanged paragraphs outside disjoint replacements in a protected selection",()=>{
 const blocks=["Before","Styled","After","[표]"].map((text,i)=>({text,kind:i===3?"표":null}));
 const original=blocks.map(b=>b.text).join("\n\n");
 expect(nativeBlockChanges(blocks,original,"First\n\nStyled\n\nLast\n\n[표]")).toEqual([
   {first:0,last:0,text:"First"},{first:2,last:2,text:"Last"}
 ]);
});

it("retains Word tabs in changed or inserted paragraphs without accepting raw paragraph marks",()=>{
 const blocks=[{kind:null,text:"A\tB"},{kind:"표",text:""}];
 const original="A\tB\n\n[표]";
 expect(nativeBlockChanges(blocks,original,"A\tC\n\n[표]")[0].text).toBe("A\tC");
 expect(nativeBlockChanges(blocks,original,"A\tB\n\nC\tD\n\n[표]")[0].text).toBe("A\tB\rC\tD");
 expect(()=>nativeBlockChanges(blocks,original,"A\tB\n\nC\rD\n\n[표]")).toThrow();
});

it("keeps unsupported Word equations distinct and refuses removal of an original",()=>{
 const math='<m:oMath><m:phant><m:e><m:r><m:t>x</m:t></m:r></m:e></m:phant></m:oMath>';
 const xml=wrapPackage('<w:p>'+math+'<w:r><w:t> and </w:t></w:r>'+math+'</w:p>');
 const preserved:string[]=[];
 const md=readNativeObjects({xml,text:"x and x",start:0,objects:[{math:true,start:0,end:1},{math:true,start:6,end:7}],sidecars:[]},preserved);
 expect(preserved).toHaveLength(2);
 expect(preserved[0]).toContain("[Word 수식 · 원본 유지]");
 expect(preserved[0]).not.toBe(preserved[1]);
 expect(splitNativeObjects(md.replace(" and "," or "),preserved)).toEqual([""," or ",""]);
 expect(splitNativeObjects(md.replace(preserved[1],""),preserved)).toBeUndefined();
});

it("rejects protected anchors duplicated before their expected position",()=>{
 const blocks=[{kind:"table",text:""},{kind:null,text:"text"},{kind:"drawing",text:""}];
 const original="[A]\n\ntext\n\n[B]";
 for (const draft of ["[B]\n\n"+original,"[B]\n\ntext\n\n[A]","[A]\n\ntext",original+"\n\n[B]"])
   expect(()=>nativeBlockChanges(blocks,original,draft)).toThrow();
 expect(nativeBlockChanges(blocks,original,"[A]\n\nnew\n\n[B]")).toEqual([{first:1,last:1,text:"new"}]);
});

it("keeps protected previews on one line and rejects changed or moved previews",()=>{
 const a=protectedPreview("각주",1,"Note\x02\r\nbody");
 const b=protectedPreview("필드",3,"Page 2");
 expect(a).toBe("[Word 원본 각주 2] Note body");
 expect(protectedPreview("변경 추적",0,"deleted")).toBe("[Word 원본 변경 추적 1]");
 const blocks=[null,"각주",null,"필드",null].map(kind=>({kind,text:""}));
 const original=["start",a,"middle",b,"end"].join("\n\n");
 expect(nativeBlockChanges(blocks,original,original.replace("start","A").replace("end","B"))).toEqual([
   {first:0,last:0,text:"A"},{first:4,last:4,text:"B"}]);
 for(const draft of [original.replace("body","new"),original.replace(a,b),original.replace(a,""),original+"\n\n"+a])
   expect(()=>nativeBlockChanges(blocks,original,draft)).toThrow();
});

it("updates native list text without duplicating labels or rewriting protected items",()=>{
 const blocks=[{kind:null,text:"Top",prefix:"- "},{kind:"목록",text:"Nested"},{kind:null,text:"Three",prefix:"3. "}];
 const original="- Top\n\n[Word 원본 목록 2] Nested\n\n3. Three";
 expect(nativeBlockChanges(blocks,original,original.replace("Top","New").replace("Three","Edited"))).toEqual([
   {first:0,last:0,text:"New"},{first:2,last:2,text:"Edited"}]);
 for(const replacement of ["4. Three","Three","3. ","3. Three\n\n4. Added","3. Three\nNext","3. A\tB"])
   expect(()=>nativeBlockChanges(blocks,original,original.replace("3. Three",replacement))).toThrow();
 expect(()=>nativeBlockChanges(blocks,original,original.replace("- Top\n\n",""))).toThrow();
 expect(()=>nativeBlockChanges(blocks,original,original.replace("Nested","rewrite"))).toThrow();
});

it("keeps literal prefixes in list text and permits independent plain edits",()=>{
 const blocks=[{kind:null,text:"plain"},{kind:null,text:"- literal",prefix:"- "},{kind:null,text:"next",prefix:"5) "}];
 expect(nativeBlockChanges(blocks,"plain\n\n- - literal\n\n5) next","edited\n\n- - kept\n\n5) next")).toEqual([
  {first:0,last:0,text:"edited"},{first:1,last:1,text:"- kept"}]);
});

it("drops only generated duplicate labels when regenerating edited equations",()=>{
 const labels=["<!-- Word 개체 1 -->","<!-- Word 개체 2 -->"];
 const objects=labels.map(label=>"$x$"+label);
 const draft="$z$"+labels[0]+" and "+objects[1]+" <!-- Word 개체 3 -->";
 expect(splitNativeObjects(draft,objects)).toBeUndefined();
 expect(stripEquationLabels(draft,objects)).toBe("$z$ and $x$ <!-- Word 개체 3 -->");
 expect(()=>splitNativeObjects([...objects].reverse().join(" "),objects)).toThrow("순서");
 expect(splitNativeObjects(objects.join(" ")+objects[1],objects)).toBeUndefined();
});

it("shares decoded sidecars only for previews of the same selection",()=>{
 const part=(latex:string)=>"<sidecar>"+encodeURIComponent(JSON.stringify({abcdef12:{kind:"mathimg",html:"",latex}}))+"</sidecar>";
 const data={xml:"",text:"",start:0,objects:[],pictureAlt:"owb:math:abcdef12"};
 const parts=[part("x")];
 const read=previewReader(parts,"Consolas");
 expect(read(data)).toBe("$x$");
 parts[0]=part("y");
 expect(read(data)).toBe("$x$");
 expect(previewReader(parts,"Consolas")(data)).toBe("$y$");
 const invalid=previewReader([part("x"),part("y")],"Consolas");
 expect(()=>invalid(data)).toThrow();
 expect(()=>invalid(data)).toThrow();
});

it("recognizes a named code style after a font change and rejects cycles",()=>{
 const xml=plain("text").replace("<w:r>",'<w:r><w:rPr><w:rStyle w:val="custom"/></w:rPr>')
   .replace("</pkg:package>",'<pkg:part pkg:name="/word/styles.xml"><pkg:xmlData><w:styles xmlns:w="'+W+'"><w:style w:styleId="custom"><w:name w:val="OIW Code"/></w:style></w:styles></pkg:xmlData></pkg:part></pkg:package>');
 expect(readNativeSelection(xml,"text","")).toBe("`text`");
 expect(()=>readNativeSelection(xml.replace("</w:style>",'<w:basedOn w:val="custom"/></w:style>'),"text")).toThrow("순환");
});

it("keeps nested Word labels and writes only task state and text",()=>{
 const blocks=[{kind:null,prefix:"    3.2. ",text:"Body\r"},{kind:null,prefix:"        - ",text:"☐ Task\r"},{kind:null,text:"☑ Done\r"}];
 const old=blocks.map(blockMarkdown).join("\n\n");
 expect(old).toBe("    3.2. Body\n\n        - [ ] Task\n\n- [x] Done");
 expect(nativeBlockChanges(blocks,old,old.replace("[ ]","[X]").replace("[x]","[ ]"))).toEqual([
   {first:1,last:1,text:"☑ Task"},{first:2,last:2,text:"☐ Done"}]);
 expect(()=>nativeBlockChanges(blocks,old,old.trim())).toThrow();
 expect(()=>nativeBlockChanges(blocks,old,old.replace("[ ]","[?]"))).toThrow();
});

it("only upgrades identified, complete, supported picture equations in document order",()=>{
 const pictures=["owb:math:deadbeef x^2","owb:math:00000001 \\boxed{x}","ordinary","owb:math:00000002 a…","owb:math:00000003:d _{p}"];
 const edits=upgradePictures(pictures.map((alt,start)=>({start,end:start+1,alt})).reverse(),parseSidecars([]));
 expect(edits.map(e=>e.start)).toEqual([0,4]);
 expect(edits[1].omml).toContain("<m:oMathPara>");
 expect(edits[1].omml).toContain("<m:sSub>");
});

it("emits native edits directly without table fields or escaped XML",()=>{
 const runs=nativeTextEdit("**A & B** *기울임* ~~취소~~ `<x>`\n\n<!-- word:blank -->\n\n끝");
 expect(runs[0].filter(r=>r.text.trim())).toEqual([
   {text:"A & B",bold:true,italic:false,strike:false,code:false},
   {text:"기울임",bold:false,italic:true,strike:false,code:false},
   {text:"취소",bold:false,italic:false,strike:true,code:false},
   {text:"<x>",bold:false,italic:false,strike:false,code:true}
 ]);
 expect(runs[1]).toEqual([]);
 expect(runs[2][0].text).toBe("끝");
});

it("keeps each repeated picture range and separates its conversion by selection",()=>{
 const objects=[5,2].map(start=>({start,end:start+1,alt:"owb:math:abcdef12"}));
 const convert=(latex:string)=>upgradePictures(objects,parseSidecars(["<sidecar>"+encodeURIComponent(JSON.stringify({abcdef12:{kind:"mathimg",html:"",latex}}))+"</sidecar>"]));
 const edits=convert("x");
 expect(edits.map(e=>e.start)).toEqual([2,5]);
 expect(edits[0].omml).toBe(edits[1].omml);
 expect(convert("y")[0].omml).not.toBe(edits[0].omml);
});

it("splits prose changes at Word list boundaries even when the total count stays equal",()=>{
 const blocks=[{kind:null,text:"Intro"},{kind:null,text:"Entry",prefix:"3. "},{kind:null,text:"Old"},{kind:null,text:"End"},{kind:null,text:"☐ Test"}];
 const source=blocks.map(blockMarkdown).join("\n\n");
 const next="Intro\n\nMore\n\n3. Revised\n\nEnd\n\n- [x] Test";
 expect(nativeBlockChanges(blocks,source,next)).toEqual([
  {first:0,last:0,text:"Intro\rMore"},{first:1,last:1,text:"Revised"},
  {first:2,last:2,text:"",remove:true},{first:4,last:4,text:"☑ Test"}
 ]);
 for(const bad of ["4. Revised","Revised","3. Revised\n\n4. New"])
   expect(()=>nativeBlockChanges(blocks,source,next.replace("3. Revised",bad))).toThrow();
});
it("never uses a list item to insert plain text between adjacent list rows",()=>{
 const blocks=[{kind:null,text:"One",prefix:"- "},{kind:null,text:"Two",prefix:"- "},{kind:null,text:"Tail"}];
 const source=blocks.map(blockMarkdown).join("\n\n");
 expect(()=>nativeBlockChanges(blocks,source,source.replace("- Two","Middle\n\n- Two"))).toThrow();
 expect(nativeBlockChanges(blocks,source,source.replace("Tail","Extra\n\nTail"))).toEqual([{first:2,last:2,text:"Extra\rTail"}]);
});

it("allows list-like prose when actual Word list rows stay in place",()=>{
 const blocks=[{kind:null,text:"Intro"},{kind:null,text:"Item",prefix:"1. "}];
 const old=blocks.map(blockMarkdown).join("\n\n");
 for(const text of ["A. Introduction","+ more"]) {
   expect(nativeBlockChanges(blocks,old,text+"\n\n1. Item")).toEqual([{first:0,last:0,text}]);
   expect(()=>nativeBlockChanges(blocks,old,text+"\n\n2. Item")).toThrow();
 }
});

it.each(["a &copy; b","a &#36; b","a <https://example.com> b","    indented"," leading","trailing ","Keep %% important %% text","Info ==lot== end","<u>literal</u>","![[file.png]]","[[Topic|Alias]]","Keep <br> text"])("preserves Word literals through a rich edit: %s",async original=>{
 const {renderNativeRich}=await import("../src/body/native-rich");
 const source=readNativeSelection(plain(original),original)+" edited";
 const {html,objects}=await renderNativeRich(source,"hybrid",{sizePt:11,color:"#000000"});
 const doc=new DOMParser().parseFromString(html,"text/html");
 expect(doc.querySelector("p")?.textContent).toBe(original+" edited");
 expect(objects).toHaveLength(0);
});

it.each(["a &copy; b","a &#36; b","a <https://example.com> b","    indented"," leading ","a  b"])("retains plain Word characters in run edits: %s",original=>{
 const source=readNativeSelection(plain(original),original);
 expect(nativeTextEdit(source)[0].map(r=>r.text).join("")).toBe(original);
});

it("recovers only edge spaces omitted by Word selection XML",()=>{
 const md=readNativeSelection(plain("word"),"    word  ");
 expect(nativeTextEdit(md)[0].map(r=>r.text).join("")).toBe("    word  ");
 expect(()=>readNativeSelection(plain("word"),"  w ord  ")).toThrow();
 expect(()=>readNativeSelection(plain("word"),"\tword")).toThrow();
});

it("reuses a unique unchanged native equation but never assigns its layout to duplicates",async()=>{
 const {renderNativeRich}=await import("../src/body/native-rich");
 const math=(s:string)=>'<m:oMath><m:r><w:rPr><w:color w:val="FA1234"/></w:rPr><m:t>'+s+'</m:t></m:r></m:oMath>';
 const xml=wrapPackage('<w:p>'+math("x")+'<w:r><w:t> and </w:t></w:r>'+math("z")+'</w:p>');
 const originals=new Map<string,string>();
 const md=readNativeObjects({xml,text:"x and z",start:0,objects:[{math:true,start:0,end:1},{math:true,start:6,end:7}],sidecars:[]},[],"Consolas",originals);
 const render=(s:string)=>renderNativeRich(s,"hybrid",{sizePt:11,color:"#000000"},undefined,undefined,originals);
 const edited=await render(md.replace("$z$","$u$"));
 expect(edited.objects[0].xml).toContain("FA1234");
 expect(edited.objects[1].xml).not.toContain("FA1234");
 const duplicated=await render("$x$ and $x$");
 expect(duplicated.objects.every(item=>!item.xml.includes("FA1234"))).toBe(true);
});
