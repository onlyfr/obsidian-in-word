import {latexToOmml,ommlToLatex} from "../convert/math";
import {MemorySidecar,sidecarFromXml} from "../convert/sidecar";
import {inlineRuns,inlineToRuns,findTableBlocks,tableTextCopy,modelToLines,tableId,tableMarker,MAX_ROWS,MAX_COLS,MAX_CELL} from "../convert/tables";
import {parseMathImgAlt} from "../convert/math-marker";
import {findMath,wrapPackage} from "../convert/equations";
import {inlineBodyCodec} from "./inline-codec";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const escape = (s: string) => s.replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;").replace(/"/g,"&quot;");

function pictureSource(alt:string, sidecar:MemorySidecar) {
  const marker = parseMathImgAlt(alt);
  if (!marker) throw new Error("일반 그림은 Word 원본으로 유지합니다.");
  const entry = sidecar.get(marker.id);
  if (entry && (entry.kind !== "mathimg" || !!entry.display !== marker.display)) throw new Error("수식 그림의 원본 정보가 일치하지 않습니다.");
  const latex = entry?.latex ?? marker.latex;
  if (!latex) throw new Error("그림 설명에 전체 수식이 없어 원본을 유지합니다.");
  const markdown = marker.display ? "$$\n"+latex+"\n$$" : "$"+latex+"$";
  const spans = findMath(markdown);
  if (spans.length !== 1 || spans[0].latex !== latex || spans[0].display !== marker.display)
    throw new Error("그림 설명에서 수식을 복원할 수 없습니다.");
  return {markdown,latex,display:marker.display};
}

interface NativeObject {start:number;end:number;math?:boolean;alt?:string}

interface ObjectSelection {xml:string;text:string;start:number;pictureAlt?:string;objects:NativeObject[]}
export function parseSidecars(parts:string[]) {
  const sidecar = new MemorySidecar();
  for (const xml of parts) sidecarFromXml(xml,sidecar);
  return sidecar;
}

export function upgradePictures(objects:NativeObject[],sidecar:MemorySidecar) {
  const edits=[];
  // A repeated picture can have a distinct Word range. Reuse only its conversion.
  const cache=new Map<string,string|null>();
  for(const {start,end,alt} of objects) {
    if(!alt?.startsWith("owb:math:") || end!==start+1) continue;
    let xml=cache.get(alt);
    if(xml===undefined) {
      let source;
      try { source=pictureSource(alt,sidecar); } catch { continue; }
      xml=latexToOmml(source.latex,source.display);
      cache.set(alt,xml);
    }
    if(xml) edits.push({start,alt,omml:xml});
  }
  return edits.sort((a,b)=>a.start-b.start);
}

// Each preview in a selection shares the same image metadata. Never share across documents.
export function previewReader(parts:string[],codeFont:string) {
  let sidecar:MemorySidecar|undefined;
  let failed=false;
  return (data:ObjectSelection)=>{
    if(failed) throw new Error("수식 원본 정보를 읽을 수 없습니다.");
    if(!sidecar) {
      try { sidecar=parseSidecars(parts); }
      catch(error) { failed=true; throw error; }
    }
    return readNativeObjects({...data,sidecars:sidecar},undefined,codeFont);
  };
}

export function readNativeObjects(data:ObjectSelection & {sidecars:string[]|MemorySidecar}, preserved?: string[],codeFont="Consolas",originals?:Map<string,string>) {
  const sidecar=Array.isArray(data.sidecars) ? parseSidecars(data.sidecars) : data.sidecars;
  const attachment=(alt:string)=>/^owb:attachment:(!\[\[[^\]\r\n]+\]\])$/.exec(alt)?.[1];
  if (typeof data.pictureAlt === "string") return attachment(data.pictureAlt) ?? pictureSource(data.pictureAlt,sidecar).markdown;
  const doc = new DOMParser().parseFromString(data.xml,"application/xml");
  const body = doc.getElementsByTagNameNS(W,"body")[0];
  const M = "http://schemas.openxmlformats.org/officeDocument/2006/math";
  const nodes = Array.from(body?.querySelectorAll("*") ?? []).filter(el =>
    (el.namespaceURI === W && el.localName === "drawing") ||
    (el.namespaceURI === M && (el.localName === "oMathPara" || (el.localName === "oMath" && el.parentElement?.localName !== "oMathPara"))));
  const objects = [...data.objects].sort((a,b)=>a.start-b.start);
  if (!nodes.length || objects.length !== nodes.length) throw new Error("선택한 개체와 문서 원본이 일치하지 않습니다.");
  const nativeXml:string[]=[];
  const replacements:string[] = [];
  const segments:string[] = [];
  let right=data.text.length;
  let prefix = "OWBNATIVEOBJECT";
  while (data.xml.includes(prefix) || data.text.includes(prefix)) prefix += "X";
  for (let i=nodes.length-1;i>=0;i--) {
    const node = nodes[i], obj = objects[i];
    const from = obj.start-data.start, to = obj.end-data.start;
    if (from<0 || to<=from || to>data.text.length || (i+1<objects.length && obj.end>objects[i+1].start) ||
        !!obj.math !== (node.namespaceURI===M)) throw new Error("개체 전체를 선택하세요.");
    const marker = prefix+i+"END";
    const token = doc.createElementNS(W,"w:t");
    token.textContent = marker;
    if (obj.math) {
      const xml=new XMLSerializer().serializeToString(node);
      const equation = ommlToLatex(xml);
      // Only self-contained equations can move to a new Flat OPC package.
      if(originals && equation && !node.querySelector("drawing,object,pict,hyperlink,fldChar,bookmarkStart,bookmarkEnd") &&
         !xml.includes("officeDocument/2006/relationships")) nativeXml[i]=xml;
      replacements[i] = !equation?.latex ? "[Word 수식 · 원본 유지]"
        : equation.display ? "$$\n"+equation.latex+"\n$$" : "$"+equation.latex+"$";
      const run = doc.createElementNS(W,"w:r");run.append(token);node.replaceWith(run);
    } else {
      // This pane reads mixed paragraphs without a write path. Keep ordinary pictures in Word.
      replacements[i] = attachment(obj.alt ?? "") ?? (parseMathImgAlt(obj.alt ?? "") ? pictureSource(obj.alt ?? "",sidecar).markdown : "[그림 · Word 원본 유지]");
      node.replaceWith(token);
    }
    segments.push(data.text.slice(to,right),marker);
    right=from;
  }
  // Equal-looking objects can have distinct Word formatting, dimensions and image data.
  const seen=new Set<string>(), duplicates=new Set<string>();
  for (const source of replacements) {
    if (seen.has(source)) duplicates.add(source);
    seen.add(source);
  }
  replacements.forEach((source,i)=>{
    if(originals && nativeXml[i] && !duplicates.has(source)) originals.set(source,nativeXml[i]);
    if(duplicates.has(source)) replacements[i]=source+`<!-- Word 개체 ${i+1} -->`;
  });
  preserved?.push(...replacements);
  segments.push(data.text.slice(0,right));
  const md = readNativeSelection(doc,segments.reverse().join(""),codeFont);
  return md.replace(new RegExp(prefix+"(\\d+)END","g"),(_,index)=>replacements[Number(index)]);
}

/** Missing or ambiguous markers require regeneration for editable equations only.
 * A reordered original must never be associated with another Word range. */
export function splitNativeObjects(markdown:string, objects:string[]) {
  let start=0;
  const pieces=[];
  for(const object of objects) {
    const at=markdown.indexOf(object);
    if(!object || at<0 || markdown.indexOf(object,at+object.length)!==-1) return;
    if(at<start) throw new Error("원본 개체의 순서를 유지하세요.");
    pieces.push(markdown.slice(start,at));
    start=at+object.length;
  }
  pieces.push(markdown.slice(start));
  return pieces;
}

// Disambiguators are for in-place edits only. Never print them in regenerated math.
export function stripEquationLabels(source:string,originals:string[],removed?:{at:number;length:number}[]) {
  return source.replace(/<!-- Word 개체 ([1-9]\d*) -->/g,(label,n,at)=>{
    if(!originals[Number(n)-1]?.endsWith(label)) return label;
    removed?.push({at,length:label.length});
    return "";
  });
}

/** Keep each protected paragraph on one line, even when Word returns cell or break codes. */
export function protectedPreview(kind:string,index:number,text:string) {
  const label=`[Word 원본 ${kind} ${index+1}]`;
  if(kind==="표" || kind==="변경 추적" || kind==="특수 서식") return label;
  const value=text.replace(/[\x00-\x1f]+/g," ").trim();
  return !value ? label : label+" "+(value.length>160 ? value.slice(0,159)+"…" : value);
}

type WordBlock={kind:string|null;text:string;prefix?:string|null};
function taskPrefix(block:WordBlock) {
  if(!/^[☐☑] \S/.test(block.text) || (block.prefix && !/^ *- $/.test(block.prefix))) return;
  return block.prefix || "- ";
}
export function blockMarkdown(block:WordBlock) {
  const value=(block.text??"").replace(/\r$/,"");
  const task=taskPrefix(block);
  return task ? task+(value[0]==="☐"?"[ ]":"[x]")+value.slice(1) : (block.prefix??"")+value;
}

export function nativeBlockChanges(blocks:WordBlock[],original:string,draft:string) {
  const previous=original.split("\n\n"), next=draft.split("\n\n");
  const changes:{first:number;last:number;text:string;remove?:true}[]=[];
  // Index only protected lines. A duplicate anywhere in the draft makes the anchor ambiguous.
  if (previous.length!==blocks.length) throw new Error("Word 원본 문단 수가 일치하지 않습니다.");
  const anchors=new Map<string,number>();
  blocks.forEach((block,i)=>{ if(block.kind) anchors.set(previous[i],-1); });
  if (anchors.size) next.forEach((line,i)=>{
    const position=anchors.get(line);
    if(position!==undefined) anchors.set(line,position===-1 ? i : -2);
  });
  // Word owns the labels. Split each editable interval at its list items,
  // even if an insertion and a deletion cancel out in the paragraph count.
  const listPattern=/^ *(?:[-+*]|(?:\d{1,9}\.){0,8}\d{1,9}[.)]|[a-zA-Z][.)])(?:[ \t]|$)/;
  const invalidList=()=>new Error("목록 번호와 글머리표를 유지하고 항목 내용만 수정하세요.");
  function editLine(index:number,line:string) {
    if(previous[index]===line) return;
    const block=blocks[index], task=taskPrefix(block);
    const prefix=task??block.prefix??"";
    let text=line.slice(prefix.length);
    if(task) {
      if(!/^\[[ xX]\] \S/.test(text)) throw new Error("할 일 표시 [ ] 또는 [x]를 유지하세요.");
      text=(text[1]===" "?"☐":"☑")+text.slice(3);
    }
    if(prefix && (!line.startsWith(prefix) || !text.trim() || text.includes("\t"))) throw invalidList();
    if(/[\x00-\x08\x0a-\x1f]/.test(text)) throw new Error("지원하지 않는 문단 문자입니다.");
    changes.push({first:index,last:index,text});
  }
  function editPlain(first:number,limit:number,from:number,end:number) {
    if(limit-first===end-from) {
      for(let j=first;j<limit;j++) editLine(j,next[from+j-first]);
      return;
    }
    if(first===limit) throw new Error("새 문단은 기존 일반 문단 앞뒤에 추가하세요.");
    const plainStart=first;
    while(first<limit && from<end && previous[first]===next[from]) { first++; from++; }
    while(limit>first && end>from && previous[limit-1]===next[end-1]) { limit--; end--; }
    if(from===end) {
      changes.push({first,last:limit-1,text:"",remove:true});
      return;
    }
    // Insert through an existing plain paragraph, never through a list item.
    if(first===limit) {
      if(first>plainStart) {first--;from--;}
      else {limit++;end++;}
    }
    const paragraphs=next.slice(from,end);
    if(paragraphs.some(p=>/[\x00-\x08\x0a-\x1f]/.test(p))) throw new Error("지원하지 않는 문단 문자입니다.");
    changes.push({first,last:limit-1,text:paragraphs.join("\r")});
  }
  let first=0, from=0;
  for(let i=0;i<=blocks.length;i++) {
    if(i<blocks.length && !blocks[i].kind) continue;
    const end=i===blocks.length ? next.length : anchors.get(previous[i])!;
    if(end<from) throw new Error("Word 원본 표식과 순서를 유지하세요.");
    const items:number[]=[];
    let ambiguous=false;
    for(let j=first;j<i;j++) {
      if(blocks[j].prefix || taskPrefix(blocks[j])) items.push(j);
      else if(listPattern.test(previous[j])) ambiguous=true;
    }
    // When the real labels stay put, prose such as "A. Introduction"
    // is ordinary text, even if it happens to resemble a new list item.
    const inPlace=i-first===end-from && items.every(index=>
      next[from+index-first].startsWith(taskPrefix(blocks[index])??blocks[index].prefix!));
    if(items.length && !inPlace) {
      if(ambiguous) throw invalidList();
      let item=0;
      for(let j=from;j<end;j++) {
        if(!listPattern.test(next[j])) continue;
        const index=items[item++];
        if(index===undefined) throw invalidList();
        editPlain(first,index,from,j);
        editLine(index,next[j]);
        first=index+1;
        from=j+1;
      }
      if(item!==items.length) throw new Error("목록이 포함된 구간은 항목 수를 유지하세요.");
    }
    editPlain(first,i,from,end);
    first=i+1;
    from=end+1;
  }
  return changes;
}

export function readNativeSelection(xml:string|Document, expected:string,codeFont="Consolas") {
  const {paragraphs} = parseNativeParagraphs(xml,codeFont);
  // WordOpenXML can trim spaces on the edges of a selected range. Trust COM
  // only for missing ASCII padding, and keep rejecting all other mismatches.
  const lines=expected.split("\r");
  if(lines.length===paragraphs.length+1 && lines.at(-1)==="") lines.pop();
  const mismatch=()=>{throw new Error("선택한 본문과 문단 텍스트가 일치하지 않습니다");};
  if(lines.length!==paragraphs.length) mismatch();
  paragraphs.forEach((p,i)=>{
    const line=lines[i];
    if(line===p.visible) return;
    const pad=line.length-line.trimStart().length-(p.visible.length-p.visible.trimStart().length);
    if(pad<0 || line.slice(pad,pad+p.visible.length)!==p.visible ||
       /[^ ]/.test(line.slice(0,pad)+line.slice(pad+p.visible.length))) mismatch();
    p.html=line.slice(0,pad)+p.html+line.slice(pad+p.visible.length);
    p.visible=line;
  });
  return paragraphs.map(p=>{
    if(!p.visible) return "<!-- word:blank -->";
    // Protect actual Word text before Turndown adds semantic markup. Code is
    // already literal. Preserve significant runs of spaces through HTML parsing.
    let prefix="OIWRAW";
    while(p.html.includes(prefix)) prefix+="X";
    const raw:string[]=[];
    const html=p.html.replace(/<code>[\s\S]*?<\/code>|&lt;|&amp;(?=(?:#(?:x[\da-f]+|\d+)|[a-z][a-z\d]+);)|%{2,}|={2,}|\[\[|(?<!\S)#(?=[\p{L}_])|^ +|(?<! ) +$| {2,}/giu,value=>{
      if(value.startsWith("<code>")) return value;
      // Numeric space entities survive Markdown block indentation and trimming.
      const escaped=value==="&lt;" ? "\\<" : value==="&amp;" ? "\\&" :
        value.startsWith(" ") ? "&#32;".repeat(value.length) : value.replace(/./g,"\\$&");
      return prefix+(raw.push(escaped)-1)+"END";
    });
    const md=inlineBodyCodec.markdown("<p>"+html+"</p>");
    return md.replace(new RegExp(prefix+"(\\d+)END","g"),(_,i)=>raw[Number(i)]);
  }).join("\n\n");
}

type PlainCell = {row:number; column:number; gridColumn:number; text:string};

// Track vertical continuations on the visible grid, independently of Word's per-row cell index.
function nativeTableLayout(table:Element, grid:Element[][]) {
  if (grid.length>MAX_ROWS || Array.from(table.children).some(el=>el.namespaceURI!==W || !["tblPr","tblGrid","tr"].includes(el.localName))) return;
  const rows=[];
  let previous=new Map<number,number>();
  for (const row of grid) {
    if (!row.length || Array.from(row[0].parentElement!.children).some(el=>el.namespaceURI!==W || !["trPr","tblPrEx","tc"].includes(el.localName))) return;
    // Ignore layout properties belonging to tables inside these cells.
    const rowProps=Array.from(row[0].parentElement!.children).find(el=>el.namespaceURI===W && el.localName==="trPr");
    if (Array.from(rowProps?.children ?? []).some(el=>el.namespaceURI===W && ["gridBefore","gridAfter"].includes(el.localName))) return;
    const next=new Map<number,number>();
    const positions=[];
    let column=1;
    for (const cell of row) {
      const props=Array.from(cell.children).find(el=>el.namespaceURI===W && el.localName==="tcPr");
      const prop=(name:string)=>Array.from(props?.children ?? []).find(el=>el.namespaceURI===W && el.localName===name);
      if (prop("hMerge")) return;
      const span=prop("gridSpan"), merge=prop("vMerge");
      const width=span ? Number(span.getAttributeNS(W,"val")) : 1;
      if (!Number.isSafeInteger(width) || width<1 || column+width-1>MAX_COLS) return;
      const mode=merge ? merge.getAttributeNS(W,"val") ?? "continue" : undefined;
      if (mode!==undefined) {
        if (mode!=="restart" && !(mode==="continue" && previous.get(column)===width)) return;
        next.set(column,width);
      }
      positions.push({column,width,merged:width>1 || !!merge,continuation:mode==="continue"});
      column+=width;
    }
    rows.push(positions);
    previous=next;
  }
  return rows;
}

function complexTableDraft(grid:Element[][], layout:ReturnType<typeof nativeTableLayout>, marker:string) {
  const cells:PlainCell[]=[];
  for (const [r,positions] of (layout ?? []).entries()) {
    for (const [c,position] of positions.entries()) {
      if (position.merged) continue;
      const cell=grid[r][c];
      const content=Array.from(cell.children).filter(el=>!(el.namespaceURI===W && el.localName==="tcPr"));
      if (content.length!==1 || content[0].namespaceURI!==W || content[0].localName!=="p") continue;
      if (Array.from(content[0].querySelectorAll("*")).some(el=>el.namespaceURI!==W ||
          !(["pPr","r","t","rPr","proofErr"].includes(el.localName) ||
            (el.parentElement?.localName==="rPr" && ["b","i","strike","rFonts","color","sz","szCs","u","lang","highlight"].includes(el.localName))))) continue;
      const text=Array.from(content[0].getElementsByTagNameNS(W,"t"),el=>el.textContent).join("");
      if (text.length<=MAX_CELL && !/[\x00-\x1f]/.test(text)) cells.push({row:r+1,column:c+1,gridColumn:position.column,text});
    }
  }
  const prefix=(cell:PlainCell)=>`[${cell.row}행 ${cell.gridColumn}열] `;
  const markdown=[marker,...cells.map(cell=>prefix(cell)+cell.text)].join("\n");
  if (!cells.length || markdown.length>200_000) return {markdown:marker};
  return {markdown,planPlain:(draft:string)=>{
    const [head,...lines]=draft.split("\n");
    if (head!==marker || lines.length!==cells.length) throw new Error("표 원본 표식과 셀 목록을 유지하세요.");
    const edits=cells.flatMap((cell,i)=>{
      const label=prefix(cell);
      if (!lines[i].startsWith(label)) throw new Error("셀 주소와 순서를 유지하세요.");
      const text=lines[i].slice(label.length);
      if (text.length>MAX_CELL || /[\x00-\x1f]/.test(text)) throw new Error("한 줄의 일반 텍스트만 입력하세요.");
      return text===cell.text ? [] : [{row:cell.row,column:cell.column,oldText:cell.text,text}];
    });
    if (!edits.length) throw new Error("변경한 셀이 없습니다.");
    return edits;
  }};
}

/** A native snapshot is read-only. Keep its package (including image parts) with the editor draft. */
export function readNativeTable(xml:string,codeFont="Consolas") {
  const doc = new DOMParser().parseFromString(xml,"application/xml");
  const body = doc.getElementsByTagNameNS(W,"body")[0];
  const tables = Array.from(body?.children ?? []).filter(el => el.namespaceURI === W && el.localName === "tbl");
  if (doc.querySelector("parsererror") || tables.length !== 1) throw new Error("표 원본을 읽을 수 없습니다");
  const table = tables[0];
  const children = (el:Element,name:string) => Array.from(el.children).filter(c => c.namespaceURI === W && c.localName === name);
  const grid = children(table,"tr").map(row => children(row,"tc"));
  const raw = new XMLSerializer().serializeToString(table);
  const id = tableId(raw);
  const opaque = () => {
    const layout=nativeTableLayout(table,grid);
    const nestedCells=grid.reduce((count,row)=>count+row.filter(cell=>cell.getElementsByTagNameNS(W,"tbl").length>0).length,0);
    const text = grid.map(row => row.map(cell => Array.from(cell.getElementsByTagNameNS(W,"p"),p =>
      Array.from(p.getElementsByTagNameNS(W,"t"),t => t.textContent ?? "").join("")).join(" ")));
    const rows=layout ? layout.map((row,r)=>row.flatMap((pos,c)=>[
      pos.continuation ? "" : text[r][c], ...Array<string>(pos.width-1).fill("")
    ])) : text;
    return {xml,nestedCells,...complexTableDraft(grid,layout,`<!-- word:obj id=${id} kind=table -->`),copies:[{index:1,markdown:tableTextCopy(rows)}]};
  };
  const width = grid[0]?.length;
  if (!width || width > MAX_COLS || grid.length > MAX_ROWS || grid.some(row => row.length !== width)) return opaque();
  // Whitelist cell content; layout properties are retained in the original table template.
  const allowed = new Set(["tbl","tblPr","tblPrEx","tblGrid","tr","trPr","tc","tcPr","p","pPr","r","rPr","t","b","i","strike","proofErr","rFonts","hyperlink","fldSimple","u","color"]);
  for (const el of table.querySelectorAll("*")) {
    if (["gridSpan","hMerge","vMerge","gridBefore","gridAfter","tbl","numPr","pStyle"].includes(el.localName)) return opaque();
    if (el.localName === "rFonts" && (!codeFont || el.getAttributeNS(W,"ascii") !== codeFont)) return opaque();
    if (["u","color"].includes(el.localName) && !["hyperlink","fldSimple"].includes(el.parentElement?.parentElement?.parentElement?.localName ?? "")) return opaque();
    if (el.namespaceURI !== W) return opaque();
    if (!allowed.has(el.localName)) {
      let parent = el.parentElement;
      while (parent && parent !== table && !["tblPr","tblPrEx","tblGrid","tcPr","trPr"].includes(parent.localName)) parent = parent.parentElement;
      if (!parent || parent === table) return opaque();
    }
  }
  if (grid.some(row => row.some(cell => children(cell,"p").length !== 1))) return opaque();
  const relationships = new Map(Array.from(doc.getElementsByTagNameNS("http://schemas.openxmlformats.org/package/2006/relationships","Relationship"))
    .filter(el => el.getAttribute("Type")?.endsWith("/hyperlink") && el.parentElement?.parentElement?.parentElement?.getAttributeNS("http://schemas.microsoft.com/office/2006/xmlPackage","name")==="/word/_rels/document.xml.rels")
    .map(el => [el.getAttribute("Id"),el.getAttribute("Target")]));
  const href = (el:Element) => el.localName === "fldSimple" ? /^\s*HYPERLINK\s+"([^"]+)"\s*$/i.exec(el.getAttributeNS(W,"instr") ?? "")?.[1] :
    relationships.get(el.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships","id"));
  const links = Array.from(table.getElementsByTagNameNS(W,"hyperlink")).concat(Array.from(table.getElementsByTagNameNS(W,"fldSimple")));
  if (links.some(el => !/^(https?:|mailto:)/i.test(href(el) ?? ""))) return opaque();
  const rows = grid.map(row => row.map(cell => {
    const renderRun = (run:Element) => {
      let value = escape(children(run,"t").map(t => t.textContent).join(""));
      const props = children(run,"rPr")[0];
      if (props && children(props,"rFonts").length) value = `<code>${value}</code>`;
      if (props) for (const [name,tag] of [["b","strong"],["i","em"],["strike","s"]]) {
        const prop = children(props,name)[0];
        if (prop && !["0","false","off"].includes(prop.getAttributeNS(W,"val") ?? "")) value = `<${tag}>${value}</${tag}>`;
      }
      return value;
    };
    const html = Array.from(children(cell,"p")[0].children,el => {
      if (el.localName === "r") return renderRun(el);
      const url = href(el);
      return url ? `<a href="${escape(url)}">${children(el,"r").map(renderRun).join("")}</a>` : "";
    }).join("");
    return inlineBodyCodec.markdown("<p>"+html+"</p>").replace(/(?<!\\)\|/g,"\\|").replace(/(?<!\\)\$/g,"\\$");
  }));
  if (rows.some(row => row.some(cell => cell.length > MAX_CELL || cell.includes("\n")))) return opaque();
  return {xml,nestedCells:0,planPlain:undefined,markdown:[tableMarker(id),...modelToLines({aligns:Array(width).fill(""),rows})].join("\n"),copies:[]};
}

/** Plan changed cells in document order without replacing the surrounding table. */
export function nativeCellChange(original:string,draft:string) {
  const [before] = findTableBlocks(original);
  const [after] = findTableBlocks(draft);
  const invalid = () => new Error("원본 표의 구조를 유지하고 셀의 내용이나 서식만 수정하세요.");
  if (!before?.id || !after || after.id !== before.id || after.error || after.padded ||
      after.start !== 0 || draft.slice(after.end).trim() || before.model.rows.length !== after.model.rows.length ||
      JSON.stringify(before.model.aligns) !== JSON.stringify(after.model.aligns)) throw invalid();
  const changes = [];
  for (const [r,row] of before.model.rows.entries()) {
    for (const [c,oldText] of row.entries()) {
      const text = after.model.rows[r][c];
      if (text === oldText) continue;
      if (text.length > MAX_CELL) throw invalid();
      const rendered = (md:string) => {
        if (!md) return "";
        const paragraph = inlineBodyCodec.parse(md);
        if (paragraph.querySelector("br") || Array.from(paragraph.querySelectorAll("a")).some(link => !/^(https?:|mailto:)/i.test(link.getAttribute("href") ?? ""))) throw invalid();
        return paragraph.firstElementChild?.textContent ?? "";
      };
      const xml = wrapPackage(`<w:p>${inlineToRuns(text,"",false,{htmlBreaks:false})}</w:p>`);
      changes.push({row:r+1,column:c+1,oldText:rendered(oldText),text:rendered(text),xml});

    }
  }
  if (!changes.length) throw new Error("변경한 셀이 없습니다.");
  return changes;
}

function parseNativeParagraphs(xml:string|Document, codeFont="Consolas") {
  const doc = typeof xml==="string" ? new DOMParser().parseFromString(xml, "application/xml") : xml;
  if (doc.querySelector("parsererror")) throw new Error("본문 OOXML을 읽을 수 없습니다");
  const body = doc.getElementsByTagNameNS(W,"body")[0];
  if (!body || Array.from(body.children).some(el => el.namespaceURI !== W || !["p","sectPr"].includes(el.localName)))
    throw new Error("일반 본문 문단만 읽을 수 있습니다");
  const elements = Array.from(body.children).filter(el => el.localName === "p");
  if (!elements.length) throw new Error("읽을 문단이 없습니다");
  const forbidden = new Set(["tbl","drawing","pict","object","fldChar","fldSimple","footnoteReference","endnoteReference","ins","del","commentRangeStart","numPr"]);
  if (Array.from(body.querySelectorAll("*")).some(el => forbidden.has(el.localName) || el.namespaceURI === "http://schemas.openxmlformats.org/officeDocument/2006/math"))
    throw new Error("목록·객체·필드·변경 추적은 네이티브 편집 실험 대상이 아닙니다");
  const child = (el: Element | undefined, name: string) => Array.from(el?.children ?? []).find(c => c.namespaceURI === W && c.localName === name);
  const styles = new Map(Array.from(doc.getElementsByTagNameNS(W,"style")).map(el => [el.getAttributeNS(W,"styleId"),el]));
  const resolved=new Map<string,Element[]>();
  const styleProperties = (id: string, seen = new Set<string>()): Element[] => {
    if (!id) return [];
    const cached=resolved.get(id);
    if(cached) return cached;
    if (seen.has(id)) throw new Error("문단 스타일 상속이 순환합니다");
    seen.add(id);
    const style = styles.get(id); if (!style) return [];
    const base = child(style,"basedOn")?.getAttributeNS(W,"val") ?? "";
    const properties = child(style,"rPr");
    const result=[...styleProperties(base,seen),...(properties ? [properties] : [])];
    resolved.set(id,result);
    return result;
  };
  const defaultStyle=Array.from(styles.values()).find(s=>s.getAttributeNS(W,"type")==="paragraph" && s.getAttributeNS(W,"default")==="1")?.getAttributeNS(W,"styleId") ?? "Normal";
  const on = (properties: Element[], name: string) => {
    let value = false;
    for (const props of properties) {const el = child(props,name); if (el) value = !["0","false","off"].includes(el.getAttributeNS(W,"val") ?? "");}
    return value;
  };
  const paragraphs = elements.map(p => {
    let html = "", visible = "";
    const paragraphProperties = styleProperties(child(child(p,"pPr"),"pStyle")?.getAttributeNS(W,"val") ?? defaultStyle);
    for (const runNode of Array.from(p.children)) {
      if (runNode.namespaceURI !== W) throw new Error("지원하지 않는 본문 객체입니다");
      if (["pPr","proofErr"].includes(runNode.localName)) continue;
      if (runNode.localName !== "r") throw new Error("필드·책갈피·객체가 있는 문단은 아직 편집하지 않습니다");
      const own = child(runNode,"rPr");
      if (own && Array.from(own.children).some(p => ["vertAlign","dstrike","highlight","vanish"].includes(p.localName)))
        throw new Error("이 run의 서식은 네이티브 편집 실험에서 아직 보존하지 못합니다");
      const characterStyle=child(own,"rStyle")?.getAttributeNS(W,"val") ?? "";
      const props = own ? [...paragraphProperties,...styleProperties(characterStyle),own] : paragraphProperties;
      let text = "";
      for (const part of Array.from(runNode.children)) {
        if (part.localName === "rPr") continue;
        if (part.namespaceURI===W && part.localName==="br" && (!part.hasAttributeNS(W,"type") || part.getAttributeNS(W,"type")==="textWrapping")) {text+="\v";continue;}
        if (part.namespaceURI !== W || part.localName !== "t") throw new Error("여러 줄·특수 run은 아직 편집하지 않습니다");
        text += part.textContent ?? "";
      }
      visible += text;
      let run = escape(text);
      const fonts = props.map(p => child(p,"rFonts")).filter(p => !!p).at(-1);
      const dedicatedCode=characterStyle && child(styles.get(characterStyle),"name")?.getAttributeNS(W,"val")==="OIW Code";
      if (dedicatedCode || (codeFont && fonts?.getAttributeNS(W,"ascii") === codeFont)) run = `<code>${run}</code>`;
      if (on(props,"strike")) run = `<s>${run}</s>`;
      if (on(props,"i")) run = `<em>${run}</em>`;
      if (on(props,"b")) run = `<strong>${run}</strong>`;
      {
        run=run.replaceAll("\v","<oiw-note data-note-break='1'>BR</oiw-note>");
        const color=child(own,"color")?.getAttributeNS(W,"val");
        const fill=child(own,"shd")?.getAttributeNS(W,"fill");
        if(on(props,"u") && child(own,"u")?.getAttributeNS(W,"val")!=="none") run=`<oiw-note data-note="u">${run}</oiw-note>`;
        if(color && /^[a-f0-9]{6}$/i.test(color)) run=`<oiw-note data-note="font" data-color="${color}">${run}</oiw-note>`;
        if(fill && /^[a-f0-9]{6}$/i.test(fill)) run=`<oiw-note data-note="mark" data-color="${fill}">${run}</oiw-note>`;
      }
      html += run;
    }
    return {visible,html};
  });
  return {body,paragraphs};
}

function paragraphRuns(markdown:string) {
  if (/[\0\t\v\f]/.test(markdown)) throw new Error("네이티브 문단 전환에는 탭/제어 문자를 사용할 수 없습니다");
  if (inlineBodyCodec.parse(markdown).querySelector("a,br")) throw new Error("네이티브 단계에서는 링크·줄바꿈을 아직 편집하지 않습니다");
  return inlineRuns(markdown).map(({href,breakLine,...run})=>{
    if(href || breakLine) throw new Error("네이티브 단계에서는 링크·줄바꿈을 아직 편집하지 않습니다");
    return run;
  });
}
/** Render an edited selection of ordinary paragraphs, keeping paragraph boundaries explicit. */
export function nativeTextEdit(markdown:string) {
  if (markdown.length > 200_000) throw new Error("선택 영역이 너무 큽니다.");
  return markdown.split(/\n\n/).map(line => {
    if (!line || line === "<!-- word:blank -->") return [];
    return paragraphRuns(line);
  });
}
