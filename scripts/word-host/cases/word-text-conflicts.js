const change=async(index,value)=>Word.run(async c=>{
 const ps=c.document.body.paragraphs;ps.load('items');await c.sync();
 ps.items[index].getRange('Content').insertText(value,'Replace');
 c.document.body.getRange('Whole').select();await c.sync();
});
const texts=async()=>Word.run(async c=>{const ps=c.document.body.paragraphs;ps.load('items/text');await c.sync();return ps.items.map(p=>p.text);});
await reset('<p>First sentence</p><p>Second sentence</p>');
const base=await word.readSelectionAsMarkdown();
const draft=base.markdown.replace('First sentence','Pane edit');
await change(1,'Second  sentence');
let blocked=false;
try{await word.replaceSelectionWithMarkdown(draft,async message=>{blocked=message.includes('2번째 문단');return false;});}catch{}
must(blocked,'full apply refuses even a whitespace-only Word change');
await word.applyParagraphEdit(draft);
must((await texts()).slice(0,2).join('|')==='Pane edit|Second  sentence','partial apply preserves independent Word text after refused full apply');
await change(0,'Word edit');
blocked=false;
try{await word.applyParagraphEdit(draft.replace('Pane edit','Another edit'));}
catch(e){blocked=String(e).includes('바뀌었습니다');}
must(blocked && (await texts())[0]==='Word edit','same paragraph conflict preserves Word edit');
await word.readSelectionAsMarkdown();
await reset('<p>Word edit</p><p>Second  sentence</p>');
let prompted=false;
try{await word.replaceSelectionWithMarkdown(draft,async()=>{prompted=true;return false;});}catch{}
must(prompted && (await texts())[0]==='Word edit','same text in a different set of paragraphs asks before replacement');
let refusedLateEdit=false;
try{
 await word.replaceSelectionWithMarkdown(draft,async()=>{await change(1,'Edited during confirmation');return true;});
}catch(e){refusedLateEdit=String(e).includes('준비하는 동안');}
must(refusedLateEdit && (await texts())[1]==='Edited during confirmation','late Word edit survives confirmation');
await reset('<p>First sentence</p><p>Second sentence</p>');
const formatBase=await word.readSelectionAsMarkdown();
const formatDraft=formatBase.markdown.replace('First sentence','Pane edit');
const formatSecond=async(color)=>Word.run(async c=>{
 const matches=c.document.body.search('Second');matches.load('items');await c.sync();
 matches.items[0].font.color=color;await c.sync();
});
await formatSecond('#FF0000');
let stylePrompt=false;
try{await word.replaceSelectionWithMarkdown(formatDraft,async msg=>{stylePrompt=msg.includes('2번째 문단');return false;});}catch{}
must(stylePrompt,'format-only change prompts on the correct paragraph');
await word.applyParagraphEdit(formatDraft);
await selectAll();
let lateStyle=false,lateError='';
try{await word.replaceSelectionWithMarkdown(formatDraft,async()=>{await formatSecond('#0000FF');return true;});}
catch(e){lateError=String(e);lateStyle=lateError.includes('준비하는 동안');}
must(lateStyle,'late format change survives confirmation '+lateError);
await word.readSelectionAsMarkdown();
await Word.run(async c=>{const first=c.document.body.paragraphs.getFirst();first.getRange('Content').font.bold=true;await c.sync();});
let blockedStyle=false;
try{await word.applyParagraphEdit(formatDraft.replace('Pane edit','Second draft'));}
catch(e){blockedStyle=String(e).includes('바뀌었습니다');}
must(blockedStyle,'partial edit leaves a bold-only change intact');
const selectRepeated=async()=> {
 await reset('<p>Start same middle same end</p>');
 await Word.run(async c=>{
   const hits=c.document.body.search('same');hits.load('items');await c.sync();
   hits.items[1].select();await c.sync();
 });
 return word.readSelectionAsMarkdown();
};
const boldRepeated=async index=>Word.run(async c=>{
 const hits=c.document.body.search('same');hits.load('items');await c.sync();
 hits.items[index].font.bold=true;await c.sync();
});
await selectRepeated();
await boldRepeated(0);
await word.replaceSelectionWithMarkdown('edited',async()=>{throw new Error('unexpected outside formatting warning');});
must((await texts())[0]==='Start same middle edited end','outside edit permits replacing the selected occurrence');
await selectRepeated();
await boldRepeated(1);
let insidePrompt=false;
try{await word.replaceSelectionWithMarkdown('edited',async msg=>{insidePrompt=msg.includes('1번째 문단');return false;});}catch{}
must(insidePrompt && (await texts())[0]==='Start same middle same end','inside formatting change prompts and preserves the selected occurrence');
await reset('<p>Before first</p><p>last after</p>');
await Word.run(async c=>{
 const a=c.document.body.search('first'), b=c.document.body.search('last');
 a.load('items');b.load('items');await c.sync();a.items[0].expandTo(b.items[0]).select();await c.sync();
});
await word.readSelectionAsMarkdown();
await Word.run(async c=>{
 const hit=c.document.body.search('last');hit.load('items');await c.sync();
 hit.items[0].font.italic=true;await c.sync();
});
let boundaryPrompt=false;
try{await word.replaceSelectionWithMarkdown('edit',async msg=>{boundaryPrompt=msg.includes('2번째 문단');return false;});}catch{}
must(boundaryPrompt,'formatting at the clipped end of a multi-paragraph selection is protected');
return {format:true,lateEdit:true,exactText:true,independentEdit:true,conflict:true,identity:true};
