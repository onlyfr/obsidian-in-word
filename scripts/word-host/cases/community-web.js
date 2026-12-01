const wait=async(predicate,message)=>{const end=Date.now()+40000;while(Date.now()<end&&!predicate())await new Promise(r=>setTimeout(r,50));must(predicate(),message);};
document.getElementById('open-settings').click();document.getElementById('plugins-tab').click();
must(!document.querySelector('meta[name="oiw-windows-host"]'),'ordinary web pane');
document.getElementById('community-load').click();
const search=document.getElementById('community-search'),status=document.getElementById('community-status');
await wait(()=>!search.disabled,'catalog loaded');
const id='obsidian-latex-suite',installed=()=>document.querySelector('[data-plugin-id="'+id+'"]');
must(!installed(),'no previous fixture install');
search.value=id;search.dispatchEvent(new Event('input'));
const download=document.querySelector('[data-community-id="'+id+'"] button');
must(!download.disabled,'download enabled without helper');download.click();
await wait(()=>status.textContent.includes('완료')||status.textContent.includes('실패'),'download completed');
must(installed()?.querySelector('button').textContent==='켜기',status.textContent);
const action=label=>[...installed().querySelectorAll('button')].find(b=>b.textContent===label);
action('켜기').click();
await wait(()=>action('설정') && !action('설정').disabled,'real Latex Suite settings loaded');
const commands=[...document.getElementById('plugin-commands').options].filter(option=>option.value.startsWith(id+':'));
must(commands.length>0,'real Latex Suite registered editor commands');
document.getElementById('close-settings').click();
const content=document.querySelector('#editor .cm-content'),view=EditorView.findFromDOM(content);
const value=()=>view.state.doc.toString();
const check=(expected,step)=>must(value()===expected,step+' expected '+JSON.stringify(expected)+' got '+JSON.stringify(value()));
const resetEditor=(doc='',at=doc.length)=>{
 view.dispatch({changes:{from:0,to:view.state.doc.length,insert:doc},selection:{anchor:at}});
 view.focus();
};
const press=key=>content.dispatchEvent(new KeyboardEvent('keydown',{key,bubbles:true,cancelable:true}));
const type=async text=>{
 for(const char of text){
  if(press(char)){
   const {from,to}=view.state.selection.main;
   const insert=()=>view.state.update(view.state.replaceSelection(char),{userEvent:'input.type'});
   const handled=view.state.facet(EditorView.inputHandler).some(handler=>handler(view,from,to,char,insert));
   if(!handled)view.dispatch(insert());
  }
  await new Promise(resolve=>setTimeout(resolve,35));
 }
};
resetEditor();
await type('mk');check('${}{}$','inline math');
must(view.state.selection.main.head===3,'mk places cursor between spacing groups');
await type('//');check('${}\\frac{}{}{}$','automatic fraction');
await type('a');press('Tab');await type('b');check('${}\\frac{a}{b}{}$','fraction tab stops');
resetEditor();await type('dm');check('$$\n\n$$','display math');
await type('3rt');check('$$\n\\sqrt[3]{  }\n$$','regex nth root');
resetEditor();await type('sq');check('sq','math-only snippet outside math');
resetEditor('before ');await type('dm');must(value().includes('$$\n\n$$') && value().startsWith('before'),'display math after prose');
resetEditor();await type('dm');await type('pmat');
check('$$\n\\begin{pmatrix}\n\n\\end{pmatrix}\n$$','display matrix');
await type('a&b');must(value().includes('\na&b\n'),'matrix cell input');
resetEditor();await type('dm');await type('align');
check('$$\n\\begin{aligned}\n\n\\end{aligned}\n$$','aligned display');
resetEditor();await type('mk');await type('@a');must(value().includes('\\alpha'),'Greek letter');
resetEditor();await type('mk');await type('tayl');
must(view.state.selection.ranges.length>1,'Taylor expansion selects linked placeholders');
const originalTaylor=value();
await type('g');check(originalTaylor.replace(/f(?=[('])/g,'g'),'linked Taylor function name');
resetEditor();await type('dm');await type('//');await type('sq');await type('x');
check('$$\n\\frac{\\sqrt{ x }}{}\n$$','nested square root in numerator');
resetEditor();await type('mk');await type('par2');
must(value().includes('\\partial^{2}') && value().includes('\\frac{'),'second-order partial derivative');
resetEditor('$ab$',3);view.dispatch({selection:{anchor:1,head:3}});await type('S');
check('$\\sqrt{ ab }$','wrap selected TeX in a square root');

content.dispatchEvent(new KeyboardEvent('keydown',{key:'z',code:'KeyZ',ctrlKey:true,bubbles:true,cancelable:true}));
check('$ab$','undo visual expansion restores the original text');
document.getElementById('open-settings').click();document.getElementById('plugins-tab').click();
action('끄기').click();
await wait(()=>action('켜기') && !action('켜기').disabled,'real Latex Suite unloaded');
must(![...document.getElementById('plugin-commands').options].some(option=>option.value.startsWith(id+':')),'unloaded commands removed');
const version=installed().querySelector('.plugin-name').firstChild.textContent;
[...installed().querySelectorAll('button')].find(b=>b.textContent==='삭제').click();
await wait(()=>!installed(),'cleanup');
document.getElementById('close-settings').click();
return {browserOnly:true,version,commands:commands.length,snippets:['mk','dm','//','sq','3rt','pmat','align','@a','tayl','par2','S'],undo:true};
