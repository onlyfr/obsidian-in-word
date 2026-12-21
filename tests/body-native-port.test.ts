import {expect,it} from "vitest";
import {protectedPreview,NativeBodyPort,NativeOutcomeUnknown,nativeBodyBlock,nativeBlockChanges,nativeCellChange,previewReader,splitNativeObjects,stripEquationLabels,readNativeObjects,readNativeTable,readNativeSelection,nativeParagraph,type NativeBodyHost,type NativeBodySnapshot,type NativeTransition} from "../src/body/native-port";
import {BodyEditSession,SelectionMoved,type BodyJournal} from "../src/body/session";
import {inlineBodyCodec} from "../src/body/inline-codec";
import {wrapPackage} from "../src/convert/equations";
const W="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const escape=(s:string)=>s.replace(/&/g,'&amp;').replace(/</g,'&lt;');
const plain=(s:string)=>wrapPackage(`<w:p><w:r><w:t xml:space="preserve">${escape(s)}</w:t></w:r></w:p>`);
function snapshot(markdown='Alpha **bold** tail'):NativeBodySnapshot {
 const xml=nativeParagraph(markdown);const doc=new DOMParser().parseFromString(xml,'application/xml');
 return {key:'a',epoch:'epoch-a',id:'42',mode:'rendered',style:'Normal',xml,text:Array.from(doc.getElementsByTagNameNS(W,'t')).map(t=>t.textContent).join(''),start:1,selectionStart:9,selectionEnd:9};
}
function journal(xml:string):BodyJournal {
 const root=new DOMParser().parseFromString(xml,'application/xml').documentElement;
 return JSON.parse(decodeURIComponent(root.textContent!));
}
class Host implements NativeBodyHost {
 current=snapshot();records:BodyJournal[]=[];calls:NativeTransition[]=[];failure=0;
 async read(){return {...this.current};}
 async journals(){return this.records.map(r=>({...r}));}
 async transition(change:NativeTransition){
  this.calls.push(change);if(this.failure && this.failure!==9)return {code:this.failure};
  this.records=[journal(change.pending)];
  if(change.mode!=='journal'){
   this.current.xml=change.mode==='source'?plain(change.text):change.xml;
   this.current.text=change.mode==='source'?change.text:Array.from(new DOMParser().parseFromString(change.xml,'application/xml').getElementsByTagNameNS(W,'t')).map(t=>t.textContent).join('');
   if(this.failure===9){this.records[0].nativeStage='content';return {code:9};}
   this.current.mode=change.mode;
   this.current.selectionStart=this.current.start+change.caretStart;this.current.selectionEnd=this.current.start+change.caretEnd;
  }
  this.records=[journal(change.complete)];return {code:0};
 }
}
it('runs the full session through native commits with mapped selection and journals',async()=>{
 const host=new Host(),port=new NativeBodyPort(host),session=new BodyEditSession(port,inlineBodyCodec);
 await session.select('a');expect(host.current.text).toBe('Alpha **bold** tail');expect(host.current.selectionStart-host.current.start).toBe(10);
 expect(host.records[0].phase).toBe('editing');host.current.xml=plain('Alpha **edited** tail');host.current.text='Alpha **edited** tail';
 await session.select(null);expect(host.current.mode).toBe('rendered');expect(host.current.text).toBe('Alpha edited tail');expect(host.records[0].phase).toBe('closed');
 expect(host.calls.map(c=>c.mode)).toEqual(['source','rendered']);
});
it('preserves a noncollapsed rendered selection in source coordinates',async()=>{
 const host=new Host();host.current.selectionEnd=10;const port=new NativeBodyPort(host);const block=(await port.read('a'))!;
 await port.commit(block,{mode:'source',markdown:'Alpha **bold** tail',style:'Normal',journal:{version:1,key:'a',originalMarkdown:'Alpha **bold** tail',originalStyle:'Normal',originalRevision:block.revision,phase:'opening'}});
 expect(host.calls[0].caretStart).toBe(10);expect(host.calls[0].caretEnd).toBe(11);
});
it('refuses outside selection before submitting a native mutation',async()=>{
 const host=new Host();host.current.selectionStart=100;host.current.selectionEnd=100;const port=new NativeBodyPort(host);
 const block=(await port.read('a'))!;
 await expect(port.commit(block,{mode:'source',markdown:'Alpha **bold** tail',style:'Normal',journal:{version:1,key:'a',originalMarkdown:'Alpha **bold** tail',originalStyle:'Normal',originalRevision:block.revision,phase:'opening'}})).rejects.toBeInstanceOf(SelectionMoved);
 expect(host.calls).toHaveLength(0);
});
it('keeps the recovery record on interrupted native mutation and rejects ambiguous current recovery',async()=>{
 const host=new Host(),port=new NativeBodyPort(host),session=new BodyEditSession(port,inlineBodyCodec);host.failure=9;
 await expect(session.select('a')).rejects.toThrow('(9)');expect(await session.pendingRecovery()).toEqual(['a']);
 await expect(session.recover('a','current')).rejects.toThrow('원본 복구');host.failure=0;
 await session.recover('a','original');expect(host.current.mode).toBe('rendered');expect(host.current.text).toBe('Alpha bold tail');expect(host.records[0].phase).toBe('closed');
});
it('does not replay rejected or indeterminate native requests',async()=>{
 for(const code of [1,2,3,5,8,24]){
  const host=new Host();host.failure=code;const session=new BodyEditSession(new NativeBodyPort(host),inlineBodyCodec);
  await expect(session.select('a')).rejects.toThrow(`(${code})`);expect(host.calls).toHaveLength(1);expect(session.pausedReason).toBeTruthy();expect(host.current.mode).toBe('rendered');
 }
});
it('requires journaling with transitions rather than standalone source/render writes',async()=>{
 const port=new NativeBodyPort(new Host());await expect(port.source()).rejects.toThrow('commit');await expect(port.render()).rejects.toThrow('commit');
});
it.each(['[link](https://example.com)','$x$','a\n\nb','- list','![x](image.png)','a\0b','a\tb','a\vb'])('refuses unsupported native rendering before dispatch: %s',md=>expect(()=>nativeParagraph(md)).toThrow());
it('refuses mismatched snapshots and unsupported run content',()=>{
 const original=snapshot();expect(()=>nativeBodyBlock({...original,text:'wrong'})).toThrow('일치');
 expect(()=>nativeBodyBlock({...original,xml:original.xml.replace('<w:b/>','<w:u w:val="single"/>')})).toThrow('서식');
});
it('resolves character styles and honors a direct off override',()=>{
 const source=snapshot();source.xml=source.xml.replace('<w:b/>','<w:rStyle w:val="strong"/><w:b w:val="0"/>').replace('</pkg:package>',`<pkg:part pkg:name="/word/styles.xml" pkg:contentType="x"><pkg:xmlData><w:styles xmlns:w="${W}"><w:style w:styleId="strong"><w:rPr><w:b/></w:rPr></w:style></w:styles></pkg:xmlData></pkg:part></pkg:package>`);
 expect(nativeBodyBlock(source).html).not.toContain('<strong>');
});
it('does not accept a different block identity from the host',async()=>{
 const host=new Host();host.current.key='other';await expect(new NativeBodyPort(host).read('a')).rejects.toThrow('다른 문단');
});
it('refuses modified HTML on an otherwise unchanged native snapshot before dispatch',async()=>{
 const host=new Host(),port=new NativeBodyPort(host),block=(await port.read('a'))!;
 block.html='<p>Alpha <em>bold</em> tail</p>';
 await expect(port.commit(block,{mode:'source',markdown:'Alpha _bold_ tail',style:block.style,journal:{version:1,key:'a',originalMarkdown:'Alpha _bold_ tail',originalStyle:block.style,originalRevision:block.revision,phase:'opening'}})).rejects.toThrow('스냅샷');
 expect(host.calls).toHaveLength(0);
});
it('finds a prepared native record even if content has not changed',async()=>{
 const host=new Host(),port=new NativeBodyPort(host),block=(await port.read('a'))!;
 host.records=[{version:1,key:'a',originalMarkdown:'Alpha **bold** tail',originalStyle:'Normal',originalRevision:block.revision,phase:'opening',nativeStage:'prepared'}];
 const session=new BodyEditSession(port,inlineBodyCodec);expect(await session.pendingRecovery()).toEqual(['a']);
 await expect(session.recover('a','current')).rejects.toThrow('원본 복구');
 await session.recover('a','original');expect(host.records[0].phase).toBe('closed');
});
it('finalizes a tagged native render without rewriting the already restored content',async()=>{
 const host=new Host(),port=new NativeBodyPort(host),block=(await port.read('a'))!;
 host.records=[{version:1,key:'a',originalMarkdown:'Alpha **bold** tail',originalStyle:'Normal',originalRevision:block.revision,phase:'closing',nativeStage:'tagged'}];
 const xml=host.current.xml;await new BodyEditSession(port,inlineBodyCodec).recover('a','current');
 expect(host.calls.map(c=>c.mode)).toEqual(['journal']);expect(host.current.xml).toBe(xml);expect(host.records[0].phase).toBe('closed');
});
it.each(['<br>','`<br>`'])('keeps literal HTML-looking text in native paragraph runs: %s',md=>{
 const source=snapshot(md);expect(source.text).toBe('<br>');expect(nativeBodyBlock(source).text).toBe('<br>');
});
it('can inspect unsupported source edits for explicit original recovery',()=>{
 const source=snapshot();source.mode='source';source.text='a\tb\vc';source.xml=wrapPackage('<w:p><w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t>a</w:t><w:tab/><w:t>b</w:t><w:br/><w:t>c</w:t></w:r></w:p>');
 expect(nativeBodyBlock(source).text).toBe('a\tb\vc');
});
it('pauses and preserves durable typography after a committed source reply is lost without replaying entry',async()=>{
 const host=new Host();host.current.xml=host.current.xml.replace('<w:b/>','<w:b/><w:color w:val="AA5500"/><w:sz w:val="25"/>');
 const original=host.transition.bind(host);let lost=true;host.transition=async change=>{const result=await original(change);if(lost){lost=false;throw new TypeError('network lost after commit');}return result;};
 const session=new BodyEditSession(new NativeBodyPort(host),inlineBodyCodec);
 await expect(session.select('a')).rejects.toBeInstanceOf(NativeOutcomeUnknown);expect(host.calls).toHaveLength(1);expect(session.pausedReason).toBeTruthy();
 expect(host.records[0].nativeFormat?.spans.some(s=>s.format.color==='AA5500' && s.format.size===25)).toBe(true);
 await session.select(null);await session.composition(false);expect(host.calls).toHaveLength(1);expect(host.current.mode).toBe('source');
});
it('does not replay an applied render when its reply is lost',async()=>{
 const host=new Host(),session=new BodyEditSession(new NativeBodyPort(host),inlineBodyCodec);await session.select('a');
 const original=host.transition.bind(host);host.transition=async change=>{await original(change);throw new TypeError('lost reply');};
 await expect(session.select(null)).rejects.toBeInstanceOf(NativeOutcomeUnknown);
 const fresh=new BodyEditSession(new NativeBodyPort(host),inlineBodyCodec);expect(await fresh.pendingRecovery()).toEqual([]);expect(host.calls.map(c=>c.mode)).toEqual(['source','rendered']);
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
