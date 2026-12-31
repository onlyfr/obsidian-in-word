import {findMath,type ScanDiagnostics} from "../convert/equations";
import {markdownToHtml,noteCodeRanges} from "../convert/obsidian";
import {frontMatterLength,parseAttachment} from "./note-syntax";

export type IssueKind="overflow"|"lost"|"literal"|"alt"|"math"|"embed"|"missing"|"reference"|"diagram";
export interface Issue {from:number;to:number;kind:IssueKind}
export function checkNote(source:string,wordEquations=false) {
  const offset=frontMatterLength(source);
  const body=source.slice(offset);
  const blocks=noteCodeRanges(body);
  const code=blocks.ranges;
  const comments:{start:number;end:number}[]=[];
  const diagnostics:ScanDiagnostics={unclosed:[],literal:[],wordEquations};
  const equations=body.includes("$") || body.includes("%%") || body.includes("<!-- word:style ") || body.includes("[") || body.includes("\\<") ? findMath(body,comments,blocks,diagnostics) : [];
  const excluded=body.includes("[") ? [...code,...comments,...equations,...diagnostics.literal].sort((a,b)=>a.start-b.start) : [];
  const issues:Issue[]=[];
  const candidates:{file:string;from:number;to:number;align:string;size?:number[]}[]=[];
  const definitions=new Set<string>();
  const references:(Issue & {id:string})[]=[];
  for (const pos of diagnostics.unclosed) {
    const from=offset+pos;
    issues.push({from,to:from+(body.startsWith("$$",pos)?2:1),kind:"math"});
  }
  let skip=0;
  for (const match of body.matchAll(/!\[\[([^\[\]\r\n]+)\]\]|\[\^([^\s\[\]]+)\]/g)) {
    const pos=match.index!;
    while(skip<excluded.length && excluded[skip].end<=pos) skip++;
    if(excluded[skip]?.start<=pos) continue;
    const from=offset+pos,to=from+match[0].length;
    if(match[1]) {
      const attachment=parseAttachment(match[1]);
      if(attachment) candidates.push({from,to,...attachment});
      else issues.push({from,to,kind:"embed"});
    } else if (/^:(?:[ \t]+\S|[ \t]*\r?\n(?:[ \t]*\r?\n)*(?: {4}| {0,3}\t)[ \t]*\S)/.test(body.slice(to-offset)) && (pos<4 ? /^ *$/.test(body.slice(0,pos)) : /\n {0,3}$/.test(body.slice(pos-4,pos)))) {
      definitions.add(match[2]);
    } else references.push({from,to,kind:"reference",id:match[2]});
  }
  for(const ref of references) if(!definitions.has(ref.id)) issues.push(ref);
  let comment=0;
  for (const block of code) {
    while (comment<comments.length && comments[comment].end<=block.start) comment++;
    if (comments[comment]?.start<=block.start) continue;
    if (/^ {0,3}(?:`{3,}|~{3,})[ \t]*(?:mermaid|dataview(?:js)?|excalidraw)\b/i.test(body.slice(block.start,block.end)))
      issues.push({from:offset+block.start,to:offset+block.end,kind:"diagram"});
  }
  let prefix="OWBNATIVEMATH";
  while(source.includes(prefix)) prefix+="X";
  // Tokenize all three in original coordinates. Never re-interpret Markdown
  // produced by unescaping text or by joining across an omitted comment.
  const marked=equations.map((eq,i)=>({...eq,marker:prefix+i+"END"}));
  const embeds=candidates.map(({from,to,...data},i)=>({
    ...data,from,to,source:source.slice(from,to),marker:prefix+"IMG"+i+"END"
  }));
  const replacements=[
    ...marked,
    ...diagnostics.literal.filter(({start,end})=>end===start+2 && body.startsWith("\\<",start))
      .map(({start,end})=>({start,end,marker:prefix+"LTEND"})),
    ...embeds.map(({from,to,marker})=>({start:from-offset,end:to-offset,marker})),
    ...comments.map(({start,end})=>{
      const ownLine=(start===0 || body[start-1]==="\n") && (end===body.length || body[end]==="\n");
      return {start,end:end+(ownLine?1:0),marker:""};
    })
  ].sort((a,b)=>a.start-b.start);
  let start=0,markdown="";
  const lineStarts=[offset];
  function append(end:number) {
    const chunk=body.slice(start,end);
    for(const match of chunk.matchAll(/\n/g)) lineStarts.push(offset+start+match.index!+1);
    markdown+=chunk;
  }
  for(const part of replacements) {
    append(part.start);
    markdown+=part.marker;
    start=part.end;
    if(!part.marker && body[start-1]==="\n") lineStarts[lineStarts.length-1]=offset+start;
  }
  append(body.length);
  // Only table rows consume a backslash before |. Leave normal links alone.
  if(markdown.includes("[[") && markdown.includes("|")) {
    const lines=markdown.split("\n");
    const separator=/^(?:[ \t]*>[ \t]*)*[ \t]*\|?[ \t]*:?-+:?[ \t]*(?:\|[ \t]*:?-+:?[ \t]*)*\|?[ \t]*$/;
    let block=0;
    for(let i=1;i<lines.length;i++) {
      if(!lines[i-1].includes("|") || !separator.test(lines[i])) continue;
      while(block<code.length && code[block].end<=lineStarts[i]-offset) block++;
      if(code[block]?.start<=lineStarts[i]-offset) continue;
      let j=i-1;
      for(;j<lines.length && (j===i || lines[j].includes("|"));j++) {
        if(lines[j].includes("[["))
          lines[j]=lines[j].replace(/\[\[([^\[\]\n|]+)(?<!\\)\|([^\[\]\n]+)\]\]/g,"[[$1\\|$2]]");
      }
      i=j;
    }
    markdown=lines.join("\n");
  }
  const footnotes:{marker:string;xml:string;footnote?:string;noteRef?:string}[]=[];
  const named=new Map<string,string>();
  const embedPattern=new RegExp(prefix+"IMG([0-9]+)END","g");
  const seenImages=new Set<string>();
  const restore=(text:string)=>text.replace(embedPattern,(marker,i)=>{
    seenImages.add(marker);
    return embeds[Number(i)]?.source??marker;
  });
  const html=markdownToHtml(markdown,undefined,true,(text,id)=>{
    text=restore(text).replaceAll(prefix+"LTEND","<");
    if(text.includes(prefix)) throw new Error("각주 안의 수식은 본문으로 옮겨 주세요.");
    const marker=prefix+"NOTE"+footnotes.length+"END";
    const first=id && named.get(id);
    if(id && !first) named.set(id,marker);
    footnotes.push(first ? {marker,xml:"",noteRef:first} : {marker,xml:"",footnote:text});
    return marker;
  },line=>{
    const from=lineStarts[line],end=source.indexOf("\n",from);
    issues.push({from,to:end<0?source.length:end,kind:"overflow"});
  });
  const images:typeof embeds=[];
  let rendered=html;
  const attributeMath=new Set<string>();
  if(embeds.length || (marked.length && /<(?:img|a) /i.test(html))) {
    const doc=new DOMParser().parseFromString("<body>"+html,"text/html");
    const walker=doc.createTreeWalker(doc.body,NodeFilter.SHOW_TEXT);
    while(walker.nextNode()) {
      const node=walker.currentNode as Text;
      if(!node.data.includes(prefix+"IMG")) continue;
      if(node.parentElement?.closest("pre,code,style,a")) node.data=restore(node.data);
      else for(const m of node.data.matchAll(embedPattern)) {
        const image=embeds[Number(m[1])];
        if(image?.marker===m[0]) { images.push(image); seenImages.add(m[0]); }
      }
    }
    const equationPattern=new RegExp(prefix+"([0-9]+)END","g");
    for(const element of doc.body.querySelectorAll("[alt],[title],[href],[src]"))
      for(const attr of element.attributes) {
        if(!attr.value.includes(prefix)) continue;
        attr.value=restore(attr.value);
        if(attr.name==="alt") continue;
        attr.value=attr.value.replace(equationPattern,(marker,i)=>{
          const eq=marked[Number(i)];
          if(eq?.marker!==marker) return marker;
          attributeMath.add(marker);
          return body.slice(eq.start,eq.end);
        });
      }
    rendered=doc.body.innerHTML;
  }
  const visible=marked.filter(eq=>!attributeMath.has(eq.marker));
  const seen=new Set(Array.from(rendered.matchAll(new RegExp(prefix+"[0-9]+END","g")),m=>m[0]));
  for(const eq of visible) if(!seen.has(eq.marker))
    issues.push({kind:"lost",from:offset+eq.start,to:offset+eq.end});
  for(const {marker,from,to} of embeds) if(!seenImages.has(marker)) issues.push({kind:"lost",from,to});
  const blocked=issues.some(issue=>issue.kind==="overflow" || issue.kind==="lost");
  const files=[...new Set(images.map(image=>image.file))];
  return {files,issues,images,equations:visible.length,
    scan:{source,offset,comments,blocked,equations:visible,prefix,html:rendered,footnotes,images,empty:!markdown.trim()}};
}

export function reviewIssues(note:ReturnType<typeof checkNote>,missing:string[]) {
  const absent=new Set(missing);
  const issues=note.issues.slice();
  for(const {file,from,to} of note.images) if(absent.has(file)) issues.push({from,to,kind:"missing"});
  return issues.sort((a,b)=>a.from-b.from);
}
