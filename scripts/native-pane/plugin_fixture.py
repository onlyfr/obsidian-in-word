"""Prepare the isolated WebView acceptance script for plugins and drafts."""


def prepare_plugins(repo,editor,drafts_only):
    case = (repo / "scripts/native-pane/fixtures/community-web.js").read_text(encoding="utf-8")
    case = case.replace("EditorView.findFromDOM(content)","content.cmTile.root.view").replace("EditorView.inputHandler","view.constructor.inputHandler")
    # Reuse the downloaded real bundle to exercise export/import in the same native pane.
    case = case.replace("const version=installed()", """
    HTMLAnchorElement.prototype.click=function(){}; // Check JSON export without opening a download dialog.
    document.getElementById('transfer-export').click();
    await wait(()=>!!document.getElementById('transfer-json-text').value && !document.getElementById('transfer-export').disabled,'exported settings');
    const archive=document.getElementById('transfer-json-text').value;
    const version=installed()""").replace("return {browserOnly:true", """
    document.getElementById('open-settings').click();document.getElementById('plugins-tab').click();
    const input=document.getElementById('transfer-file'),files=new DataTransfer();
    const older=JSON.parse(archive);
    older.plugins[0].bundle.manifest.version="0.0.1";
    files.items.add(new File([JSON.stringify(older)],'settings.json',{type:'application/json'}));
    input.files=files.files;input.dispatchEvent(new Event('change'));
    await wait(()=>document.getElementById('inline-confirm-yes'),'transfer confirmation');
    document.getElementById('inline-confirm-yes').click();
    await wait(()=>installed() && action('켜기') && !action('켜기').disabled,'restored disabled plugin');
    const stored=localStorage.getItem('oiw:data:'+id);
    must(stored,'settings saved before update');
    document.getElementById('check-updates').click();
    await wait(()=>document.querySelector('#plugin-updates button') && !action('켜기').disabled,'update available');
    document.querySelector('#plugin-updates button').click();
    await wait(()=>document.getElementById('inline-confirm-yes'),'update confirmation');
    document.getElementById('inline-confirm-yes').click();
    await wait(()=>installed().textContent.includes(version) && !action('켜기').disabled,'updated bundle');
    must(localStorage.getItem('oiw:data:'+id)===stored,'settings preserved after update');
    document.getElementById('close-settings').click();
    return {browserOnly:true""")
    transform=(repo/"scripts/native-pane/fixtures/community-text-transform.js").read_text(encoding="utf8")
    transform=transform.replace("EditorView.findFromDOM(el('editor'))","document.querySelector('#editor .cm-content').cmTile.root.view")
    script = """const must=(v,m)=>{if(!v)throw Error(m)};
    try { const end=Date.now()+15000;
    while(document.querySelector('#plugin-files').disabled && Date.now()<end)await new Promise(r=>setTimeout(r,50));
    const selectOption=(id,value)=>{
      const el=document.getElementById(id);
      el.value=value;
      el.dispatchEvent(new Event("change"));
    };
    const view=document.querySelector(".cm-content").cmTile.root.view;
    view.dispatch({changes:{from:0,insert:"설정 test"}});
    selectOption("ui-language","en");
    selectOption("ui-theme","dark");
    must(document.documentElement.lang==="en" && document.getElementById("open-settings").textContent==="Settings","English labels");
    must(getComputedStyle(document.querySelector(".cm-editor")).backgroundColor==="rgb(32, 37, 48)","dark theme");
    must(view.state.doc.toString()==="설정 test","draft preserved");
    selectOption("ui-language","ko");
    selectOption("ui-theme","light");
    must(document.getElementById("open-settings").textContent==="설정" && getComputedStyle(document.querySelector(".cm-editor")).backgroundColor==="rgb(255, 255, 255)","light theme");
    view.dispatch({changes:{from:0,to:view.state.doc.length,insert:""}});
    for(const [key,expected] of [["i","*hello* world"],["u","<u>hello</u> world"],["b","**hello** world"]]){
      view.dispatch({changes:{from:0,to:view.state.doc.length,insert:"hello world"},selection:{anchor:0,head:5}});
      view.contentDOM.dispatchEvent(new KeyboardEvent("keydown",{key,ctrlKey:true,bubbles:true,cancelable:true}));
      must(view.state.doc.toString()===expected,"shortcut "+key);
    }
    view.dispatch({changes:{from:0,to:view.state.doc.length,insert:"cat cat"},selection:{anchor:0}});
    view.contentDOM.dispatchEvent(new KeyboardEvent("keydown",{key:"h",ctrlKey:true,bubbles:true,cancelable:true}));
    const search=document.querySelector(".cm-search");
    must(search && document.activeElement.name==="replace","Ctrl+H focus");
    for (const [name,value] of [["search","cat"],["replace","dog"]]) {
      const field=search.querySelector("input[name="+name+"]");
      field.value=value;field.dispatchEvent(new Event("change"));
    }
    search.querySelector("button[name=replaceAll]").click();
    must(view.state.doc.toString()==="dog dog","replace all");
    search.querySelector("button[name=close]").click();
    view.dispatch({changes:{from:0,to:view.state.doc.length,insert:""}});
    const waitFor=async test=>{
      const deadline=Date.now()+4000;
      while(!test() && Date.now()<deadline) await new Promise(resolve=>setTimeout(resolve,30));
      must(test(),"draft restore prompt");
    };
    const readDraft=id=>window.chrome.webview.dispatchEvent(new MessageEvent("message",{data:{
      kind:"selection",draftKey:id,start:5,readId:id,text:"original",
      xml:'<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>original</w:t></w:r></w:p></w:body></w:document>'
    }}));
    view.dispatch({changes:{from:0,to:view.state.doc.length,insert:""}});
    readDraft("test-a");
    await waitFor(()=>view.state.doc.toString()==="original" && document.getElementById("status").textContent.includes("완료"));
    view.dispatch({changes:{from:0,to:8,insert:"draft A"},selection:{anchor:3}});
    await waitFor(()=>Object.keys(localStorage).some(k=>k.startsWith("oiw:draft:test-a:")));
    // Switch selections immediately, without waiting for the next debounce.
    view.dispatch({changes:{from:7,insert:"!"},selection:{anchor:3}});
    readDraft("test-b");
    await waitFor(()=>document.getElementById("inline-confirm-yes"));
    document.getElementById("inline-confirm-yes").click();
    await waitFor(()=>view.state.doc.toString()==="original" && document.getElementById("status").textContent.includes("완료"));
    document.getElementById("open-drafts").click();
    const fields=document.querySelectorAll("#draft-list textarea");
    must(fields.length===2 && fields[0].value==="original" && fields[1].value==="draft A!","compare other document draft");
    document.getElementById("draft-dialog").close();
    readDraft("test-a");
    await waitFor(()=>document.getElementById("inline-confirm-yes"));
    document.getElementById("inline-confirm-yes").click();
    await waitFor(()=>view.state.doc.toString()==="draft A!" && view.state.selection.main.head===3);
    """
    if drafts_only:
        # Exercise a competing writer without loading any community bundle.
        script+="""
        const key=Object.keys(localStorage).find(k=>k.startsWith("oiw:draft:test-a:"));
        const external=JSON.stringify({...JSON.parse(localStorage.getItem(key)),text:"other window"});
        localStorage.setItem(key,external);
        readDraft("test-b");
        await waitFor(()=>document.getElementById("inline-confirm-yes"));
        document.getElementById("inline-confirm-yes").click();
        await waitFor(()=>document.getElementById("inline-confirm-no"));
        document.getElementById("inline-confirm-no").click();
        await waitFor(()=>document.getElementById("status").textContent.includes("취소"));
        must(view.state.doc.toString()==="draft A!" && localStorage.getItem(key)===external,"concurrent draft overwritten");
        document.getElementById("status").textContent="Native plugin PASS drafts";
        } catch(e) {document.getElementById("status").textContent="Native plugin FAIL "+e.message;}"""
    else:
        script+="""
    const result=await (async()=>{""" + case + """})();
    const extra=await (async()=>{""" + transform + """})();
    document.querySelector('#status').textContent='Native plugin PASS '+result.version+' / '+extra.version;
    } catch(e) {document.querySelector('dialog[open]')?.close();document.querySelector('#status').textContent='Native plugin FAIL '+e.message;}"""
    (editor/"acceptance.mjs").write_text(script,encoding="utf-8")
    html=editor/"index.html"
    html.write_text(html.read_text(encoding="utf-8").replace("</body>",'<script type="module" src="acceptance.mjs"></script></body>'),encoding="utf-8")
