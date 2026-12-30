"""Temporarily register the native prototype in HKCU for an owned, blank desktop Word instance."""
import argparse
from contextlib import ExitStack
from pathlib import Path
import os
import json
from urllib.parse import quote
import subprocess
import shutil
import tempfile
import winreg

import win32com.client
import win32api
import win32event
import win32process

# A splatted PowerShell string becomes individual characters. Never silently
# run the default suite when a scenario name was split or misspelled.
scenarios = {
    "--actions", "--advanced", "--alignment", "--boundaries", "--bullets",
    "--complex-scopes", "--compound", "--conversion-edges", "--dense", "--drafts",
    "--embeds", "--hybrid-edit", "--lists", "--long", "--many-math", "--md-stress",
    "--mixed-math-font", "--note-formats", "--notes", "--omml-syntax", "--plugins",
    "--preflight", "--protected", "--public", "--quantum", "--repeat-style",
    "--restore-rollback", "--restore-sections", "--restore", "--stress", "--styles",
    "--upgrade", "--vault",
}
parser=argparse.ArgumentParser(description=__doc__,allow_abbrev=False)
group=parser.add_mutually_exclusive_group()
for scenario in sorted(scenarios):
    if scenario in ("--vault","--public"):
        group.add_argument(scenario,metavar="PATH")
    else:
        group.add_argument(scenario,action="store_true")
parser.add_argument("--images",action="store_true")
options=parser.parse_args()
if options.images and not (options.quantum or options.bullets or options.alignment):
    parser.error("--images requires --quantum, --bullets or --alignment")

repo = Path(__file__).resolve().parents[2]
dll = Path(os.environ.get("OIW_NATIVE_PACKAGE",repo / "native/word-addin/bin/Release/net48")) / "ObsidianInWord.NativePane.dll"
assert dll.exists() and (dll.parent / "editor/index.html").exists()
for process in ("WINWORD.EXE", "ObsidianInWord.exe"):
    if process.lower().encode() in subprocess.check_output(["tasklist", "/fi", "imagename eq " + process]).lower():
        raise SystemExit("Close Word and the companion before this owned-fixture test.")

with ExitStack() as cleanup:
    profile = Path(cleanup.enter_context(tempfile.TemporaryDirectory()))
    os.environ["WEBVIEW2_USER_DATA_FOLDER"]=str(profile)
    drafts_only = options.drafts
    plugin_test = drafts_only or options.plugins
    if plugin_test:
        # Only the disposable package receives the test entry point. The release bundle stays untouched.
        fixture = Path(cleanup.enter_context(tempfile.TemporaryDirectory()))
        os.environ["WEBVIEW2_USER_DATA_FOLDER"] = str(fixture / "profile")
        package = fixture / "addin"
        shutil.copytree(dll.parent,package)
        dll = package / dll.name
        editor = package / "editor"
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
        view.dispatch({changes:{from:0,insert:"cat cat"}});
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
    if not plugin_test:
        # Drive CodeMirror through its input handler in a disposable bundle; never send keys to another window.
        fixture = Path(cleanup.enter_context(tempfile.TemporaryDirectory()))
        package = fixture / "addin"
        shutil.copytree(dll.parent,package)
        dll = package / dll.name
        editor = package / "editor"
        html = editor / "index.html"
        html.write_text(html.read_text(encoding="utf-8").replace("</body>",'<script type="module" src="fixture-edit.mjs"></script></body>'),encoding="utf-8")
        (editor/"fixture-edit.mjs").write_text("""for (const label of ['본문 수정','혼합 수정','표 수정','수식 수정','그림 출력','보존 편집','부분 수정','문단 삭제']) {
          const b=document.createElement('button');b.textContent='시험 '+label;document.body.prepend(b);
          b.onclick=()=>{
            const v=document.querySelector('.cm-content').cmTile.root.view;
            const old=v.state.doc.toString();
            if(old.includes("Chart here") && !old.includes("[Word 원본 삽입 개체")) return;
            if(old.includes("Book start") && (!old.includes("Book start Book middle Book end") ||
                !old.includes("Note start Note middle Note end") || !old.includes("Box start Box middle Box end"))) return;
            if(label==='그림 출력') {const option=document.querySelector('#math-output');option.value='images';option.dispatchEvent(new Event('change'));const source=document.querySelector('#math-appearance-source');source.value='document';source.dispatchEvent(new Event('change'));}
            if(old.includes("Outer begin") && (!old.includes("Outer begin Inner text Outer end") ||
                !old.includes("Table before CellOne Table after"))) return;
            if(old.includes("Bullet alpha") && (!old.includes("- Bullet alpha") || !old.includes("1. Number first") ||
                !old.includes("2. Number second") || !old.includes("Hidden start Hidden middle Hidden end"))) return;
            if(old.includes("Level two") && (!old.includes("    4.1. Level two") || !old.includes("- [ ] Pending") || !old.includes("- [x] Complete"))) return;
            const text=old.includes("Level two") ? old.replace("Level two","Edited two").replace("[ ] Pending","[x] Pending").replace("[x] Complete","[ ] Complete") : old.includes("Bullet alpha") ? old.replace("Bullet alpha","Bullet changed").replace("Number second","Number edited") : old.startsWith("한글") ? old.replace("끝","수정") : old==='Cancel fixture'?String.raw`Before $\\cancel{x}+\\bcancel{y}+\\xcancel{z}$ after`:label==='문단 삭제'?old.replace('Remove me\\n\\n',''):label==='부분 수정'?old.replace('Before','Local'):label==='보존 편집' && old.startsWith('Keep style')?old.replace('Keep style','Keep style\\n\\nNew line'):label==='보존 편집' && old.includes('Last edit')?old.replace('First edit','Changed first').replace('Last edit','Changed last'):label==='보존 편집'?old.replace('Before','Added\\n\\nRevised'):(label==='수식 수정'||label==='그림 출력')?old.replace('$y$','$x^2$'):label==='본문 수정' && old==='Fence fixture'?['~~~~tex','$first$','~~~','$literal$','~~~~','','$x$'].join('\\n'):label==='본문 수정' && old.includes('Roundtrip')?old.replace('Roundtrip','Edited'):label==='본문 수정'?'**revised**':label==='혼합 수정'?(old.endsWith(' changed')?old:old+' changed'):
              old.replace('[1행 3열] Plain','[1행 3열] Revised').replace('[3행 3열] Plain','[3행 3열] Changed').replace('Alpha','**Bold** _Italic_ ~~Strike~~ `Code` [Link](https://example.com)').replace(/(\\| )(_Italic_|\\*Italic\\*|Original)( \\|)/,'$1Updated$3');
            if(old.startsWith("한글") && v.state.selection.main.head!==7) throw Error("caret read");
            v.dispatch({changes:{from:0,to:v.state.doc.length,insert:text},selection:old.startsWith("한글")?{anchor:8}:undefined,userEvent:'input.type'});
          };
        }""",encoding="utf-8")
        if options.conversion_edges:
            from conversion_edges import prepare
            prepare(editor)
        if options.upgrade:
            (editor/"fixture-edit.mjs").write_text(r"""
            const view=document.querySelector('.cm-content').cmTile.root.view;
            document.querySelector('#math-output').value="images";
            view.dispatch({changes:{from:0,insert:"Start $_{p}$ and $\\boxed{b}$ then $x^2$ end\n\n$$\\begin{array}{cc|c}1&0&a\\\\0&1&b\\end{array}$$\n\nTail"}});
            const timer=setInterval(()=>{
              const button=document.querySelector('#upgrade-math');
              if(!button.hidden) { clearInterval(timer);button.click(); }
            },100);
            document.querySelector('#status').textContent="Long input ready";
            """,encoding="utf8")
        if options.quantum:
            from quantum import prepare
            prepare(editor, options.images)
        if options.omml_syntax:
            (editor/"fixture-edit.mjs").write_text(r"""
            const view=document.querySelector('.cm-content').cmTile.root.view;
            document.getElementById("math-output").value="hybrid";
            if(!localStorage.getItem("fixture-syntax-loaded")) {
              localStorage.setItem("fixture-syntax-loaded","1");
              const source="Test $x\\not\\in A$ and $\\mathcal{L}_i$ and $\\lvert y\\rvert$ and $_nC_r$ and $\\ulcorner P\\urcorner\\vdash Q$ and $A\\models B$ end";
              view.dispatch({changes:{from:0,insert:source}});
              const button=document.createElement("button");
              button.textContent="시험 수식 수정";
              button.onclick=()=>{
                const old=view.state.doc.toString();
                const revised=old.replace("x\\notin","z\\notin").replace("\\mathcal{L}","\\mathcal{M}").replace("|y|","|w|").replace("C_r","C_k");
                view.dispatch({changes:{from:0,to:old.length,insert:revised},userEvent:"input.type"});
              };
              document.body.prepend(button);
              document.getElementById("status").textContent="Long input ready";
            }
            """,encoding="utf8")
        if options.hybrid_edit:
            (editor/"fixture-edit.mjs").write_text(r"""
            const view=document.querySelector('.cm-content').cmTile.root.view;
            document.getElementById("math-output").value="hybrid";
            const long="\\boxed{"+"\\,x".repeat(41)+"+a}";
            const source=REPEATED_EDIT ? "Start $y$ middle $y$ end" : "Start $y$ middle $\\boxed{a}$ end";
            view.dispatch({changes:{from:0,insert:source}});
            for(const [label,from,to] of [
              ["혼합 수정","middle","edited"],
              ["본문 수정","\\boxed{a}","\\boxed{b}"],["보존 편집","$z$","$\\boxed{c}$"],
              ["문단 삭제","$\\boxed{b}$","$w$"],
              ["수식 수정","$\\boxed{c}$ edited $w$","$"+long+"$ edited $\\frac{a}{b}$"],
              ["그림 출력","+a}","+b}"]]) {
              const button=document.createElement("button");
              button.textContent="시험 "+label;
              button.onclick=()=>{
                const old=view.state.doc.toString();
                view.dispatch({changes:{from:0,to:old.length,insert:old.includes("$y$") && label==="수식 수정" ? old.replace("$y$","$z$") : old.replace(from,to)},userEvent:"input.type"});
              };
              document.body.prepend(button);
            }
            document.getElementById("status").textContent="Long input ready";
            """.replace("REPEATED_EDIT",json.dumps(bool(os.getenv("OIW_EDIT_DUPLICATES")))),encoding="utf8")
        if options.preflight:
            (editor/"fixture-edit.mjs").write_text(r"""
            const view=document.querySelector('.cm-content').cmTile.root.view;
            const source="Review\n![[absent-image-oiw.png]]\n$broken\n![[Slides.pdf]]\n[^lost]";
            view.dispatch({changes:{from:0,insert:source}});
            const status=document.getElementById("status");
            let step=0;
            const timer=setInterval(()=>{
              const dialog=document.querySelector("#note-review[open]");
              if (!dialog) return;
              const rows=dialog.querySelectorAll(".review-list button");
              if(rows.length!==4 || !rows[0].textContent.includes("2행")) {
                dialog.close();clearInterval(timer);return;
              }
              if(step++===0) {
                rows[0].click();
                setTimeout(()=>{
                  const sel=view.state.selection.main;
                  if(view.state.sliceDoc(sel.from,sel.to)==="![[absent-image-oiw.png]]")
                    status.textContent="Review jump passed";
                },600);
              } else {
                clearInterval(timer);
                dialog.querySelector("footer button:last-child").click();
              }
            },50);
            status.textContent="Review ready";
            """,encoding="utf8")
        if options.repeat_style:
            (editor/"fixture-edit.mjs").write_text(r"""
            const view=document.querySelector('.cm-content').cmTile.root.view;
            const button=document.createElement('button');
            button.textContent='시험 본문 수정';
            document.body.prepend(button);
            button.onclick=()=>{
              const old=view.state.doc.toString();
              const text=old.replace(/Cycle(\d)/,(_,n)=>"Cycle"+(Number(n)+1));
              view.dispatch({changes:{from:0,to:old.length,insert:text}});
            };
            """,encoding="utf8")
        if options.note_formats:
            (editor/"fixture-edit.mjs").write_text(r"""
            const view=document.querySelector('.cm-content').cmTile.root.view;
            const source="---\ntitle: HiddenTitle\n---\nStart #연구/노트 %%Secret $x$%%visible^[Foot text]\n\n---\n\n[[강의#개요|Jump]]\n\nGapA\n\n\nGapB\n\n> [!note]- Closed\n> HiddenBody\n\nOutside\n\n> [!tip]+ Open\n> VisibleBody\n\n==***Strong*** $a$ Tail==\n\n- List\n  - Nested $b$\n    more\n\n    ~~~txt\n    #code %%literal%%\n    ~~~\n\n- Visual\n  - Photo ![[sample.png|30]]\n\nFinal";
            view.dispatch({changes:{from:0,insert:source}});
            document.getElementById("status").textContent="Long input ready";
            """,encoding="utf8")
        if options.bullets:
            mode="images" if options.images else "hybrid"
            (editor/"fixture-edit.mjs").write_text(r"""
            const view=document.querySelector('.cm-content').cmTile.root.view;
            document.getElementById("math-output").value="MODE";
            const source="Intro\n- First\n- **Second**\n  - [ ] Nested\n- Third\n\nAfter\n\n- 한국어 $a$ 항목\n  - $c$ nestedMath\n\n- $x$ math\n- End $y$\n- $z$\n- Last\n\n- [ ] Task\n- Normal\n\n- Standalone\n\n3. Alpha $d$\n4. Mid $b$ test\n5. Omega\n\nFinal";
            view.dispatch({changes:{from:0,insert:source}});
            document.getElementById("status").textContent="Long input ready";
            const edit=document.createElement("button");
            edit.textContent="시험 보존 편집";
            edit.onclick=()=>{
              const md=view.state.doc.toString();
              if(!md.includes("    - [ ] Nested") || !md.includes("- [ ] Task")) return;
              view.dispatch({changes:{from:0,to:md.length,insert:md.replace("[ ] Nested","[x] Edited").replace("[ ] Task","[x] Task")}});
            };
            document.body.prepend(edit);
            """.replace("MODE",mode),encoding="utf8")
        if options.alignment:
            mode="images" if options.images else "hybrid"
            (editor/"fixture-edit.mjs").write_text(r"""
            const view=document.querySelector('.cm-content').cmTile.root.view;
            document.getElementById("math-output").value="MODE";
            document.getElementById("math-appearance-source").value="PROFILE";
            const source="Intro\n**Before**\n$$\nx^2\n$$\nAfter\nTail\n\nLeft\n$$y$$\n$$z$$\nRight\n\nInline $w$ end";
            view.dispatch({changes:{from:0,insert:source}});
            document.getElementById("status").textContent="Long input ready";
            """.replace("MODE",mode).replace("PROFILE",os.getenv("OIW_PROFILE","manual")),encoding="utf8")
        if options.styles:
            (editor/"fixture-edit.mjs").write_text(r"""
            const timer=setInterval(()=>{
              const inline=document.getElementById("code-font"),block=document.getElementById("body-font");
              if(!inline.options.length)return;
              clearInterval(timer);
              inline.value="Courier New";block.value="Arial";
              const size=document.getElementById("body-size");
              if(size.value!=="11") throw new Error("Unexpected default size");
              const mode=document.getElementById("word-style");
              if(mode.value!=="dedicated") throw new Error("Unexpected default style");
              mode.value="STYLE_MODE";
              mode.dispatchEvent(new Event("change"));
              const custom=document.getElementById("body-custom");
              size.value=["9","11","13"].includes("SIZE_PT")?"SIZE_PT":"custom";
              custom.value="SIZE_PT";
              custom.dispatchEvent(new Event("change"));
              size.dispatchEvent(new Event("change"));
              if(localStorage.getItem("oiw:body-size")!==size.value) throw new Error("Size not stored");
              const view=document.querySelector('.cm-content').cmTile.root.view;
              const menu=document.querySelector("#format-tools select");
              const action=Array.from(menu.options).find(o=>o.textContent==="번호 각주 삽입");
              menu.value=action.value;
              menu.dispatchEvent(new Event("change"));
              if(view.state.doc.toString()!=="[^1]\n\n[^1]: " || view.state.selection.main.head!==view.state.doc.length)
                throw new Error("Numbered note command failed");
              view.dispatch({changes:{from:0,to:view.state.doc.length,insert:""}});
              view.dispatch({changes:{from:0,insert:"Text `InlineCode` here\n\n~~~js\nBlockCode\n~~~\n\n> [!check] Good\n> Confirmed\n\n> [!warning]- Watch\n> Careful\n\n==Bright **Bold**==\n\n- [ ] Pending\n- [x] Finished\n\nFirstLine\nSecondLine\n\nNextParagraph\n\nSee [[Lesson|Details]] here[^n]. Again[^n] and again[^n].\n\n3. ParentOne\n   1. NestedOne\n   2. NestedTwo\n4. ParentTwo\n\n# TitleOne\n\n## TitleTwo\n\n### TitleThree\n\n#### TitleFour\n\n##### TitleFive\n\n###### TitleSix\n\n[^n]: Example note\n    Next line\n\n    Another paragraph"}});
              document.getElementById("status").textContent="Long input ready";
            },50);
            """.replace("SIZE_PT",os.getenv("OIW_SIZE","11")).replace("STYLE_MODE",os.getenv("OIW_STYLE","dedicated")),encoding="utf8")
        if options.actions:
            (editor/"fixture-edit.mjs").write_text("""
            const view=document.querySelector('.cm-content').cmTile.root.view;
            view.dispatch({changes:{from:0,insert:"**ActionCheck**"}});
            const edit=document.createElement("button");
            edit.textContent="시험 연속 수정";
            edit.onclick=()=>view.dispatch({changes:{from:2,to:13,insert:"RevisedCheck"}});
            document.body.prepend(edit);
            document.getElementById("status").textContent="Long input ready";
            """,encoding="utf8")
        if options.vault:
            from vault_notes import prepare_note
            note = prepare_note(Path(options.vault),editor)
            images=note["folder"]
        if options.notes or options.note_formats or options.many_math or options.vault:
            if not options.vault:
                images=fixture/"images"
                images.mkdir()
                shutil.copyfile(repo/"scripts/native-pane/fixtures/icon32.png",images/"sample.png")
                shutil.copyfile(images/"sample.png",images/"sketch.excalidraw.png")
            config=Path(os.environ["LOCALAPPDATA"])/"ObsidianInWord"/"attachments.txt"
            config.parent.mkdir(exist_ok=True)
            if config.exists(): cleanup.callback(config.write_bytes,config.read_bytes())
            else: cleanup.callback(config.unlink,missing_ok=True)
            config.write_text(str(images),encoding="utf8")
        if options.notes:
            (editor/"fixture-edit.mjs").write_text(r"""
            const view=document.querySelector('.cm-content').cmTile.root.view;
            const source='<u>Under</u> <font color="#245bdb">Blue</font> <mark style="background:#b1ffff">Mark</mark><br>Tail\n\n![[sample.png|2024 회로도|center|80]]\nAfterPicture\n\n| A | B |\n| --- | --- |\n| ![[sample.png\\|1번 그림\\|40]] | ok |\n\nMath $x^2$ end';
            view.dispatch({changes:{from:0,insert:source}});
            document.getElementById('status').textContent='Long input ready';
            """,encoding="utf8")
        if options.many_math:
            count=int(os.getenv("OIW_COUNT","400"))
            interval=int(os.getenv("OIW_FALLBACK_INTERVAL","0"))
            mode=os.getenv("OIW_MODE","hybrid")
            if count<2 or interval<0 or mode not in ("hybrid","images") or (mode=="images" and interval):
                raise ValueError("Use at least two rows and a nonnegative fallback interval in hybrid mode only")
            (editor/"fixture-edit.mjs").write_text(r"""
            const view=document.querySelector('.cm-content').cmTile.root.view;
            document.getElementById("math-output").value="MODE";
            const rows=Array.from({length:COUNT},(_,i)=>
              (i%40===0?'## Chapter '+i+'\n\n':'')+(i%5===0?'- ':'')+
              'Line '+i+' **bold** $x_{'+(i%765)+'}^2$ after '+ 'word '.repeat(5));
            if(REPEAT_EQUATIONS) {
              for(let i=0;i<rows.length;i++) rows[i]=rows[i].replace(/x_\{\d+\}/,"x_{0}");
            }
            if(FALLBACK_INTERVAL) {
              for(let i=0;i<rows.length;i+=FALLBACK_INTERVAL)
                rows[i]=rows[i].replace(/x_\{\d+\}\^2/,"\\boxed{"+i+"}");
            }
            // A dangling backtick may not consume equations through a later code span.
            rows[0]+=' `tag` stray`';
            const render=()=>rows.join('\n\n')+'\n\n$$z^2$$\n\n'+
              '| Head | Next |\n|---|---|\n| $x_{0}^2$ | cell |\n\n'+
              'Before $x_{0}^2$\nNext + $x_{1}^2$ after^[Details]\n\n'+
              '`tail`\n\n![[sketch.excalidraw|90]]\n\n' +
              '![[sample.png|center|80]]\n\n'.repeat(Math.ceil(COUNT/30))+'EndMarker\n\n한글 문장 123 text\n\n> [!note] Test\n> Callout';
            if(FILL_LIMIT) {
              const left=200000-render().length;
              if(left<COUNT*12) throw new Error("Reduce OIW_COUNT for the full-length fixture");
              for(let i=0;i<COUNT;i++) {
                const size=Math.floor(left/COUNT)+(i<left%COUNT?1:0);
                rows[i]+="본문"+"가".repeat(size-8)+String(i).padStart(5,"0")+"끝";
              }
            }
            const source=render();
            if(FILL_LIMIT && source.length!==200000) throw new Error("Length mismatch");
            view.dispatch({changes:{from:0,insert:source}});
            document.getElementById('status').textContent='Long input ready';
            """.replace("FILL_LIMIT",json.dumps(bool(os.getenv("OIW_FILL_LIMIT"))))
               .replace("FALLBACK_INTERVAL",str(interval))
               .replace("REPEAT_EQUATIONS",json.dumps(bool(os.getenv("OIW_REPEAT"))))
               .replace("COUNT",str(count))
               .replace("MODE",mode),encoding="utf8")
        if options.long:
            (editor/"fixture-edit.mjs").write_text(r"""
            const view=document.querySelector('.cm-content').cmTile.root.view;
            const start='# Start\n\n$x^2$\n\n| A | B |\n| --- | --- |\n| 1 | 2 |\n\n~~~txt\n# literal $z$\n~~~\n\n';
            const end='\n\n# Last\n\n$y^2$\n\nEndMarker';
            const body=('## Section\n\n'+ '한글 word '.repeat(120)+'end\n\n').repeat(210);
            const source=start+body.slice(0,200000-start.length-end.length)+end;
            view.dispatch({changes:{from:0,insert:source+'!'}});
            const limit=new Promise(resolve=>{
              const receive=event=>{
                if(event.data.kind!=="read-error" || !event.data.message.includes("200,000")) return;
                window.chrome.webview.removeEventListener("message",receive);
                resolve();
              };
              window.chrome.webview.addEventListener("message",receive);
            });
            document.getElementById('status').textContent='Limit input ready';
            await limit;
            view.dispatch({changes:{from:200000,to:200001}});
            document.getElementById('status').textContent='Long input ready';
            """,encoding="utf8")
    if options.stress or options.md_stress:
        script = "md-stress.mjs" if options.md_stress else "stress.mjs"
        shutil.copyfile(Path(__file__).with_name(script),editor/"fixture-edit.mjs")
    if options.restore_rollback:
        from restore import build_rollback_fixture
        build_rollback_fixture(repo,fixture,dll)
    if options.public:
        from public_docs import prepare
        sample = prepare(Path(options.public), fixture, editor)
    register = ["powershell.exe","-NoProfile","-ExecutionPolicy","Bypass","-File",str(dll.parent / "register.ps1")]
    # The fixture may only register a fresh copy, never uninstall an existing user's add-in.
    for key_name in (r"Software\Classes\ObsidianInWord.NativePane",r"Software\Classes\ObsidianInWord.NativeEditorControl",
                     r"Software\Microsoft\Office\Word\Addins\ObsidianInWord.NativePane"):
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER,key_name):
                raise RuntimeError("Native add-in is already registered")
        except FileNotFoundError:
            pass
    # Optional previous release directory, built or extracted from a published native ZIP.
    # Both versions occupy the same disposable install path, as in a real update.
    previous = os.environ.get("OIW_PREVIOUS_NATIVE_PACKAGE")
    if previous:
        current = package.with_name("current-release")
        shutil.copytree(package,current)
        shutil.copytree(previous,package,dirs_exist_ok=True)
        subprocess.run(register,check=True)
        cleanup.callback(subprocess.run,register+["-Remove"],check=True)
        old_word = win32com.client.DispatchEx("Word.Application")
        handle = None
        try:
            old_word.Visible = True
            old_doc = old_word.Documents.Add()
            hwnd = old_doc.ActiveWindow.Hwnd
            handle = win32api.OpenProcess(0x00100000,False,win32process.GetWindowThreadProcessId(hwnd)[1])
            old_doc.Content.Text = "Upgrade fixture"
            old_doc.Content.Select()
            subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                            str(hwnd),"Upgrade fixture","-Open"],check=True,timeout=45)
            upgrade_file = package.parent/"upgrade.docx"
            old_doc.SaveAs2(str(upgrade_file),FileFormat=16)
        finally:
            old_word.Quit(0)
            if handle:
                try: assert win32event.WaitForSingleObject(handle,15000)==win32event.WAIT_OBJECT_0
                finally: handle.Close()
        shutil.copytree(current,package,dirs_exist_ok=True)
        subprocess.run(register,check=True)
    else:
        subprocess.run(register,check=True)
        cleanup.callback(subprocess.run,register+["-Remove"],check=True)
    subprocess.run(register,check=True)
    word = win32com.client.DispatchEx("Word.Application")
    process_handle = None
    try:
        word.Visible = True
        doc = word.Documents.Add()
        _, pid = win32process.GetWindowThreadProcessId(doc.ActiveWindow.Hwnd)
        process_handle = win32api.OpenProcess(0x00100000,False,pid)  # SYNCHRONIZE
        cleanup.callback(process_handle.Close)
        if options.conversion_edges:
            from conversion_edges import exercise
            exercise(word,doc,fixture)
            raise SystemExit(0)
        if options.quantum:
            from quantum import exercise
            exercise(word,doc,fixture,options.images)
            raise SystemExit(0)
        if options.vault:
            from vault_notes import run_note
            run_note(word, doc, note, fixture)
            raise SystemExit(0)
        if options.public:
            from public_docs import exercise
            exercise(word, sample)
            raise SystemExit(0)
        if options.stress or options.md_stress:
            from stress import run_stress
            run_stress(word,doc,fixture,repo,edit_md=options.md_stress)
            raise SystemExit(0)
        if options.restore or options.restore_sections or options.restore_rollback:
            from restore import run_restore
            run_restore(word,doc,fixture,options.restore_sections,options.restore_rollback)
            raise SystemExit(0)
        if options.complex_scopes:
            from scope_checks import run_complex_scopes
            run_complex_scopes(word,doc,fixture)
            raise SystemExit(0)
        if options.advanced or options.upgrade or options.compound:
            from advanced import exercise
            exercise(word,doc,fixture,options.upgrade,options.compound)
            raise SystemExit(0)
        if options.lists:
            from scope_checks import run_lists
            run_lists(word,doc,fixture)
            raise SystemExit(0)
        if options.dense:
            from scope_checks import run_dense
            run_dense(word,doc,fixture)
            raise SystemExit(0)
        if options.embeds:
            from scope_checks import run_embeds
            run_embeds(word,doc,fixture)
            raise SystemExit(0)
        if options.boundaries:
            from scope_checks import run_boundaries
            run_boundaries(word,doc,fixture)
            raise SystemExit(0)
        if options.protected:
            from scope_checks import run_protected
            run_protected(word,doc,fixture)
            raise SystemExit(0)
        if options.preflight:
            from format_checks import run_preflight
            run_preflight(word,doc,fixture)
            raise SystemExit(0)
        if options.repeat_style:
            from format_checks import run_repeat_style
            run_repeat_style(word,doc,fixture)
            raise SystemExit(0)
        if options.note_formats:
            from format_checks import run_note_formats
            run_note_formats(word,doc,fixture)
            raise SystemExit(0)
        if options.bullets:
            from format_checks import run_bullets
            run_bullets(word,doc,fixture,mode)
            raise SystemExit(0)
        if options.omml_syntax:
            from equation_checks import run_omml_syntax
            run_omml_syntax(word,doc,fixture)
            raise SystemExit(0)
        if options.hybrid_edit:
            from equation_checks import run_hybrid_edit
            run_hybrid_edit(word,doc,fixture)
            raise SystemExit(0)
        if options.mixed_math_font:
            from equation_checks import run_mixed_math_font
            run_mixed_math_font(word,doc,fixture)
            raise SystemExit(0)
        if options.alignment:
            from equation_checks import run_alignment
            run_alignment(word,doc,fixture,mode)
            raise SystemExit(0)
        if options.styles:
            from style_checks import run_styles
            run_styles(word,doc,fixture)
            raise SystemExit(0)
        if options.actions:
            from style_checks import run_actions
            run_actions(word,doc,fixture,pid)
            raise SystemExit(0)
        if options.notes:
            from style_checks import run_notes
            run_notes(word,doc,fixture,images)
            raise SystemExit(0)
        if options.many_math:
            from large_checks import run_many_math
            run_many_math(word,doc,fixture,mode,count,interval)
            raise SystemExit(0)
        if options.long:
            from large_checks import run_long
            run_long(word,doc,fixture)
            raise SystemExit(0)
        if plugin_test:
            subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                            str(doc.ActiveWindow.Hwnd),"-PluginTest"],check=True,timeout=150)
            raise SystemExit(0)
        if previous:
            doc.Content.Text="Test workspace"
            upgrade = word.Documents.Open(str(upgrade_file))
            try:
                upgrade.Content.Select()
                subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                                str(upgrade.ActiveWindow.Hwnd),"Upgrade fixture","-Open","-EditText"],check=True,timeout=45)
                assert upgrade.Content.Text=="revised\r" and upgrade.Range(0,7).Font.Bold==-1
            finally:
                upgrade.Close(0)
                doc.Activate()
            print("PASS: earlier native build opened in Word, upgraded in place and edited the saved document")
        doc.Content.Text = "Before normal bold end\r\rsecond line after"
        doc.Range(14,18).Font.Bold = True
        pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
        subprocess.run([*pane,"-Open","-OpenOnly"],check=True,timeout=45)
        doc.Range(7,35).Select()
        before = (doc.Content.Text, doc.Range(14,18).Font.Bold, word.Selection.Start, word.Selection.End, doc.Saved)
        subprocess.run(["powershell.exe", "-NoProfile", "-File", str(Path(__file__).with_name("open.ps1")),
                        str(doc.ActiveWindow.Hwnd),"-ReadOnly"], check=True, timeout=45)
        assert before == (doc.Content.Text, doc.Range(14,18).Font.Bold, word.Selection.Start, word.Selection.End, doc.Saved)
        subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                        str(doc.ActiveWindow.Hwnd),"normal **bold** end","-EditText"],check=True,timeout=30)
        assert doc.Content.Text == "Before revised after\r"
        assert doc.Range(7,14).Font.Bold == -1
        assert word.Selection.Range.Text=="revised",repr(word.Selection.Range.Text)
        assert doc.Undo() and doc.Content.Text == before[0]
        doc.Content.Text="한글 😀abc 끝"
        doc.Range(5,8).Font.Bold=True
        doc.Range(5,5).Select()
        subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                        str(doc.ActiveWindow.Hwnd),"한글 😀**abc** 끝","-EditText"],check=True,timeout=30)
        assert word.Selection.Start==word.Selection.End==6 and doc.Content.Text=="한글 😀abc 수정\r"
        print("PASS: Korean and emoji caret through bold Markdown")
        doc.Content.Text="Roundtrip bold\r\rTail"
        doc.Range(10,14).Font.Bold=True
        doc.Content.Select()
        pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
        subprocess.run([*pane,"Roundtrip **bold**","-EditText"],check=True,timeout=30)
        assert doc.Content.Text=="Edited bold\r\rTail\r" and doc.Range(7,11).Font.Bold==-1,repr(doc.Content.Text)
        assert word.Selection.Range.Text==doc.Content.Text
        subprocess.run([*pane,"Edited **bold**"],check=True,timeout=30)
        assert doc.Undo() and doc.Content.Text=="Roundtrip bold\r\rTail\r"
        print("PASS: retained selection and blank paragraph through formatted Markdown round trip")
        table = doc.Tables.Add(doc.Range(doc.Content.End-1,doc.Content.End-1),2,2)
        table.Cell(1,1).Range.InsertBefore("Alpha")
        for row,col,text in [(1,2,"Bold"),(2,1,"Italic"),(2,2,"Plain")]:
            table.Cell(row,col).Range.InsertBefore(text)
        table.Cell(1,2).Range.Font.Bold = True
        table.Cell(2,1).Range.Font.Italic = True
        table.Cell(2,2).Shading.BackgroundPatternColor = 65535
        def neighbors():
            return [(cell.Range.Text,cell.Range.Font.Bold,cell.Range.Font.Italic,cell.Range.Font.Name,
                     cell.Range.Font.Size,cell.Shading.BackgroundPatternColor,cell.Width)
                    for cell in (table.Cell(1,2),table.Cell(2,2))]
        untouched = neighbors()
        for expected in ("| Alpha", "Word 표 1 · 텍스트로 복사"):
            if expected.startswith("Word"):
                table.Rows.Add()
                table.Columns.Add()
                table.Cell(1,3).Range.InsertBefore("Plain")
                table.Cell(3,3).Range.InsertBefore("Plain")
                table.Cell(3,3).Range.Font.Name="Arial"
                table.Cell(3,3).Range.Font.Color=255
                table.Cell(2,1).Merge(table.Cell(3,1))
                table.Cell(1,1).Merge(table.Cell(1,2))
            table.Range.Select()
            original = (doc.Content.Text,word.Selection.Start,word.Selection.End,doc.Saved)
            subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                            str(doc.ActiveWindow.Hwnd),expected],check=True,timeout=30)
            if expected.startswith("|"):
                assert table.Cell(1,1).Range.Text == "Bold Italic Strike Code Link\r\x07", repr(table.Cell(1,1).Range.Text)
                assert doc.Content.Text == original[0].replace("Alpha","Bold Italic Strike Code Link").replace("Italic\r\x07","Updated\r\x07")
                start = table.Cell(1,1).Range.Start
                assert doc.Range(start,start+4).Font.Bold
                assert doc.Range(start+5,start+11).Font.Italic
                assert doc.Range(start+12,start+18).Font.StrikeThrough
                assert doc.Range(start+19,start+23).Font.Name == "Consolas"
                assert table.Cell(1,1).Range.Hyperlinks.Count == 1
                table.Range.Select()
                subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                                str(doc.ActiveWindow.Hwnd),"**Bold** _Italic_ ~~Strike~~ `Code` [Link](https://example.com"],check=True,timeout=30)
                assert neighbors() == untouched
                assert doc.Undo()
                assert doc.Content.Text == original[0] and neighbors() == untouched
                assert doc.Redo()
                assert table.Cell(1,1).Range.Hyperlinks.Count == 1 and neighbors() == untouched
                first = doc.ActiveWindow
                second = word.Documents.Add()
                second.Content.Text = "Second window draft"
                second.Range(7,13).Font.Bold = True
                subprocess.run([*pane[:-1],str(second.ActiveWindow.Hwnd),"-Open","-OpenOnly"],check=True,timeout=45)
                second.Content.Select()
                subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                                str(second.ActiveWindow.Hwnd),"Second **window** draft"],check=True,timeout=45)
                first.Activate()
                subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                                str(first.Hwnd),"**Bold** _Italic_ ~~Strike~~ `Code` [Link](https://example.com","-Existing"],check=True,timeout=30)
                assert second.Content.Text == "Second window draft\r"
                second.Close(0)
                # Alternate accepted reads with refusals so stale status cannot pass a case.
                for case,selection,message in (
                    ("caret",doc.Range(0,0),"Roundtrip **bold**"),
                    ("partial cell",doc.Range(start,start+2),"표 안을 읽으려면 표 전체를 선택하세요."),
                    ("whole cell",table.Cell(2,1).Range,"표 안을 읽으려면 표 전체를 선택하세요."),
                    ("body and table",doc.Range(0,table.Range.End),"[Word 원본 표"),
                ):
                    doc.Range(0,6).Select()
                    def read_expected(status):
                        subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                                        str(first.Hwnd),status],check=True,timeout=30)
                    read_expected("불러오기 완료")
                    selection.Select()
                    state = (doc.Content.Text,word.Selection.Start,word.Selection.End,doc.Saved,neighbors())
                    read_expected(message)
                    assert state == (doc.Content.Text,word.Selection.Start,word.Selection.End,doc.Saved,neighbors()), case
                    print("PASS: selection boundary",case)
                print("PASS: multi-cell apply preserved untouched cells and formatting")
            else:
                assert original == (doc.Content.Text,word.Selection.Start,word.Selection.End,doc.Saved)
                # Add both kinds of embedded content to the already merged row.
                start=table.Cell(1,1).Range.Start
                doc.Range(start,start).InsertBefore("x")
                doc.OMaths.Add(doc.Range(start,start+1))
                picture=doc.InlineShapes.AddPicture(str(repo / "scripts/native-pane/fixtures/icon16.png"),False,True,doc.Range(start,start))
                picture.AlternativeText="complex-table-picture"
                insert=table.Cell(2,2).Range.End-1
                nested=doc.Tables.Add(doc.Range(insert,insert),2,2)
                nested.Cell(1,1).Range.InsertBefore("Plain")
                nested.Cell(1,1).Range.Font.Bold=True
                nested.Cell(2,1).Merge(nested.Cell(2,2))
                nested.Cell(2,1).Shading.BackgroundPatternColor=65535
                nested.Range.Select()
                subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                                str(doc.ActiveWindow.Hwnd),"중첩 표는 Word에서 편집하세요."],check=True,timeout=30)
                def protected_cells(document=doc):
                    table=document.Tables(1)
                    inner=table.Tables(1)
                    return (inner.NestingLevel,inner.Range.Cells.Count,inner.Cell(1,1).Range.Text,inner.Cell(1,1).Range.Font.Bold,
                            inner.Cell(2,1).Shading.BackgroundPatternColor,table.Cell(1,1).Range.Text,table.Cell(1,1).Range.Hyperlinks.Count,
                            document.OMaths.Count,document.InlineShapes.Count,document.InlineShapes(1).AlternativeText,
                            table.Cell(3,3).Range.Font.Color,table.Cell(3,3).Range.Font.Name,
                            table.Range.Cells.Count,table.Cell(2,1).Range.Text,table.Cell(2,2).Range.Text,table.Cell(2,2).Shading.BackgroundPatternColor)
                preserved=protected_cells()
                table.Range.Select()
                subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                                str(doc.ActiveWindow.Hwnd),"[1행 3열] Plain"],check=True,timeout=35)
                assert table.Cell(1,2).Range.Text=="Revised\r\x07" and table.Cell(3,3).Range.Text=="Changed\r\x07" and protected_cells()==preserved
                assert doc.Undo() and table.Cell(1,2).Range.Text=="Plain\r\x07" and table.Cell(3,3).Range.Text=="Plain\r\x07" and protected_cells()==preserved
                assert doc.Redo() and table.Cell(1,2).Range.Text=="Revised\r\x07" and table.Cell(3,3).Range.Text=="Changed\r\x07" and protected_cells()==preserved
                saved=fixture/"complex-table.docx"
                doc.SaveAs2(str(saved),FileFormat=16)
                snapshot=fixture/"complex-table-reopened.docx"
                shutil.copyfile(saved,snapshot)
                reopened=word.Documents.Open(str(snapshot),ReadOnly=True,AddToRecentFiles=False)
                try:
                    assert protected_cells(reopened)==preserved and reopened.Tables(1).Cell(1,2).Range.Text=="Revised\r\x07"
                    assert reopened.Tables(1).Cell(3,3).Range.Text=="Changed\r\x07"
                finally:
                    reopened.Close(0)
                    doc.Activate()
                print("PASS: complex table plain cell edit, Undo/Redo and reopen preserve merged cell, equation, link, image and shading")
        doc.Content.Text = "Picture fixture"
        picture = doc.InlineShapes.AddPicture(str(repo / "scripts/native-pane/fixtures/icon16.png"),False,True,doc.Range(0,0))
        pane = ["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
        for alt,expected in [("photo","일반 그림은 Word 원본으로 유지합니다."),
                             ("owb:math:01234567 x^2","$x^2$"),
                             ("owb:math:01234567:d x^2","$$"),
                             ("owb:math:01234567 x…","그림 설명에 전체 수식이 없어 원본을 유지합니다.")]:
            picture.AlternativeText = alt
            picture.Range.Select()
            state = doc.Content.Text,doc.Saved,word.Selection.Start,word.Selection.End
            subprocess.run([*pane,expected],check=True,timeout=30)
            assert doc.InlineShapes.Count == 1 and picture.AlternativeText == alt
            assert state == (doc.Content.Text,doc.Saved,word.Selection.Start,word.Selection.End)
        latex = "+".join(["x"]*100)
        payload = quote(json.dumps({"01234567":{"kind":"mathimg","html":"","latex":latex}}),safe="")
        part = doc.CustomXMLParts.Add('<sidecar xmlns="urn:obsidian-in-word:sidecar:v1">'+payload+'</sidecar>')
        picture.Range.Select()
        subprocess.run([*pane,"$"+latex+"$"],check=True,timeout=30)
        picture.AlternativeText = "owb:math:abcdef12 t"
        doc.Range(0,0).InsertBefore("Before ")
        doc.Content.Select()
        subprocess.run([*pane,"Before $t$Picture fixture"],check=True,timeout=30)
        picture.AlternativeText = "ordinary photo"
        doc.Content.Select()
        subprocess.run([*pane,"Before [그림 · Word 원본 유지]Picture fixture"],check=True,timeout=30)
        original_picture = doc.Content.Text
        subprocess.run([*pane,"Before [그림 · Word 원본 유지]Picture fixture","-Mixed"],check=True,timeout=30)
        assert doc.Content.Text == original_picture.replace("fixture","fixture changed"), (repr(original_picture),repr(doc.Content.Text))
        assert doc.InlineShapes.Count == 1 and part.XML.find(payload) >= 0 and picture.AlternativeText=="ordinary photo"
        assert doc.Undo() and doc.Content.Text == original_picture
        # Word's no-bar fraction is outside the editable LaTeX subset.
        doc.Content.Text="Before x after"
        eq=doc.OMaths.Add(doc.Range(7,8)).OMaths(1)
        frac=eq.Functions.Add(eq.Range,7).Frac  # wdOMathFunctionFrac
        frac.Type=1  # wdOMathFracNoBar
        frac.Num.Range.Text="a"
        frac.Den.Range.Text="b"
        original=doc.Content.Text
        operands=(frac.Num.Range.Text,frac.Den.Range.Text)
        def check_fraction():
            assert doc.OMaths.Count==1
            current=doc.OMaths(1).Functions(1).Frac
            assert current.Type==1 and (current.Num.Range.Text,current.Den.Range.Text)==operands
        check_fraction()
        doc.Content.Select()
        subprocess.run([*pane,"[Word 수식 · 원본 유지]","-Mixed"],check=True,timeout=30)
        assert doc.Content.Text==original.replace("after","after changed")
        check_fraction()
        assert doc.Undo() and doc.Content.Text==original
        check_fraction()
        assert doc.Redo()
        check_fraction()
        print("PASS: native no-bar fraction survived surrounding text editing and Undo/Redo")
        doc.Content.Text="Cancel fixture"
        doc.Content.Select()
        subprocess.run([*pane,"Cancel fixture","-EditText"],check=True,timeout=40)
        assert doc.OMaths.Count==1 and doc.InlineShapes.Count==0
        doc.Content.Select()
        subprocess.run([*pane,r"Before $\cancel{x}+\bcancel{y}+\xcancel{z}$ after"],check=True,timeout=30)
        assert doc.Undo() and doc.Content.Text=="Cancel fixture\r"
        assert doc.Redo() and doc.OMaths.Count==1
        print("PASS: three editable cancellation directions and Word round trip")
        doc.Content.Text="Fence fixture"
        doc.Content.Select()
        subprocess.run([*pane,"Fence fixture","-EditText"],check=True,timeout=40)
        assert "$first$" in doc.Content.Text and "$literal$" in doc.Content.Text
        assert doc.OMaths.Count==1 and doc.InlineShapes.Count==0
        assert doc.Undo() and doc.Content.Text=="Fence fixture\r"
        print("PASS: code examples remained literal while the following formula became a Word equation")
        doc.Content.Text = "Before y after"
        doc.OMaths.Add(doc.Range(7,8))
        doc.Content.Select()
        before = doc.Content.Text,word.Selection.Start,word.Selection.End,doc.Saved
        subprocess.run([*pane,"Before $y$ after"],check=True,timeout=30)
        assert doc.OMaths.Count == 1 and before == (doc.Content.Text,word.Selection.Start,word.Selection.End,doc.Saved)
        subprocess.run([*pane,"Before $y$ after","-Mixed"],check=True,timeout=30)
        assert doc.Content.Text == before[0].replace("after","after changed") and doc.OMaths.Count==1
        assert doc.Undo() and doc.Content.Text==before[0] and doc.OMaths.Count==1
        doc.Content.Select()
        subprocess.run([*pane,"Before $y$ after","-Equation"],check=True,timeout=30)
        assert doc.OMaths.Count==1 and "after" in doc.Content.Text and "Before" in doc.Content.Text, repr(doc.Content.Text)
        assert doc.Undo() and doc.Content.Text==before[0]
        doc.Content.Font.Name = "Cambria Math"
        doc.Content.Select()
        subprocess.run([*pane,"Before $y$ after","-Raster"],check=True,timeout=40)
        assert doc.InlineShapes.Count==1 and doc.OMaths.Count==0 and "x^2" in doc.InlineShapes.Item(1).AlternativeText
        sidecar_parts=doc.CustomXMLParts.SelectByNamespace("urn:obsidian-in-word:sidecar:v1")
        assert sidecar_parts.Count==1
        from urllib.parse import unquote
        from xml.etree.ElementTree import fromstring
        entries=json.loads(unquote(fromstring(sidecar_parts.Item(1).XML).text))
        assert entries["01234567"]["latex"]==latex
        equation_entry=next(entry for entry in entries.values() if entry.get("latex")=="x^2")
        assert "Cambria%20Math" in equation_entry["renderProfile"]
        doc.Content.Select()
        subprocess.run([*pane,"$x^2$"],check=True,timeout=30)
        assert doc.Undo() and doc.Content.Text==before[0]
        # Reapply following Undo and check that only one sidecar remains.
        doc.Content.Select()
        subprocess.run([*pane,"Before $y$ after","-Raster"],check=True,timeout=40)
        assert doc.CustomXMLParts.SelectByNamespace("urn:obsidian-in-word:sidecar:v1").Count==1
        parts=doc.CustomXMLParts.SelectByNamespace("urn:obsidian-in-word:sidecar:v1")
        part_id=parts.Item(1).Id
        doc.Content.Text = "Before y after"
        doc.OMaths.Add(doc.Range(7,8))
        doc.Content.Font.Name = "Cambria Math"
        doc.Content.Select()
        subprocess.run([*pane,"Before $y$ after","-Raster"],check=True,timeout=40)
        parts=doc.CustomXMLParts.SelectByNamespace("urn:obsidian-in-word:sidecar:v1")
        assert parts.Count==1 and parts.Item(1).Id==part_id
        print("PASS: stable sidecar ID, document-font picture and native Word equation")
        doc.Content.Text = "Before fixture\rShape anchor\rTail"
        shape=doc.Shapes.AddShape(1,30,30,50,50,doc.Range(15,15))
        table=doc.Tables.Add(doc.Range(doc.Content.End-1,doc.Content.End-1),2,2)
        table.Cell(1,1).Range.InsertBefore("Merged")
        table.Cell(1,1).Merge(table.Cell(1,2))
        doc.Content.Select()
        previous=doc.Content.Text
        subprocess.run([*pane,"[Word 원본 부동 개체 문단","-Blocks"],check=True,timeout=30)
        assert doc.Content.Text==previous.replace("Before","Added\rRevised") and doc.Shapes.Count==1 and doc.Tables.Count==1
        assert doc.Undo() and doc.Content.Text==previous
        doc.Range(0,0).InsertBefore("Keep style\r")
        doc.Range(0,4).Font.Bold=True
        doc.Range(5,10).Font.Italic=True
        doc.Content.Select()
        subprocess.run([*pane,"Keep style","-Blocks"],check=True,timeout=30)
        assert doc.Content.Text.startswith("Keep style\rNew line\rBefore fixture")
        assert doc.Range(0,4).Font.Bold==-1 and doc.Range(5,10).Font.Italic==-1
        assert doc.Undo() and doc.Content.Text.startswith("Keep style\rBefore fixture")
        doc.Range(0,11).Delete()
        # Two disjoint edits must leave the intervening formatted Word runs intact.
        doc.Range(0,0).InsertBefore("First edit\rStyled middle\rLast edit\r")
        def middle_format():
            middle=doc.Content.Duplicate
            assert middle.Find.Execute("Styled middle")
            return (doc.Range(middle.Start,middle.Start+6).Font.Bold,
                    doc.Range(middle.Start+7,middle.End).Font.Italic)
        doc.Range(11,17).Font.Bold=True
        doc.Range(18,24).Font.Italic=True
        assert middle_format()==(-1,-1)
        before_disjoint=doc.Content.Text
        doc.Content.Select()
        subprocess.run([*pane,"First edit","-Blocks"],check=True,timeout=30)
        expected=before_disjoint.replace("First edit","Changed first").replace("Last edit","Changed last")
        assert doc.Content.Text==expected and middle_format()==(-1,-1)
        assert doc.Undo() and doc.Content.Text==before_disjoint and middle_format()==(-1,-1)
        assert doc.Redo() and doc.Content.Text==expected and middle_format()==(-1,-1)
        assert doc.Shapes.Count==1 and doc.Tables.Count==1
        print("PASS: disjoint edits preserve intervening formatted runs through Undo/Redo")
        # Preserve both ends of a formatted paragraph when its middle changes.
        doc.Range(0,0).InsertBefore("Prefix\tBefore Suffix\r")
        doc.Range(0,6).Font.Italic=True
        doc.Range(14,20).Font.Bold=True
        doc.Content.Select()
        subprocess.run([*pane,"Before Suffix","-PartialDraft"],check=True,timeout=30)
        doc.Content.Select()
        subprocess.run([*pane,"선택한 본문을 적용했습니다.","-PartialApply"],check=True,timeout=30)
        assert doc.Content.Text.startswith("Prefix\tLocal Suffix\r")
        assert doc.Range(0,6).Font.Italic==-1 and doc.Range(13,19).Font.Bold==-1
        assert doc.Undo() and doc.Content.Text.startswith("Prefix\tBefore Suffix\r")
        assert doc.Redo() and doc.Range(13,19).Font.Bold==-1
        print("PASS: partial replacement preserves a tab, formatted prefix and suffix")
        # Keep a small mixed selection in the middle of a much larger document.
        shape.Delete()
        doc.Content.Text = "\r".join(f"Paragraph {i:04} " + "abcdefghij " * 9 for i in range(2500))
        first = doc.Paragraphs(1200).Range.Start
        doc.Range(first, first).InsertBefore("Before fixture\rRemove me\rKept bold\r")
        end = doc.Paragraphs(1250).Range.Start
        anchor = doc.Range(end-5,end-5)
        box = doc.Shapes.AddTextbox(1,30,30,80,30,anchor)
        box.TextFrame.TextRange.Text = "Box payload"
        table = doc.Tables.Add(doc.Range(end,end),2,2)
        table.Cell(1,1).Merge(table.Cell(1,2))
        table.Cell(1,1).Range.InsertBefore("Merged fixture")
        for i in range(12):
            doc.Shapes.AddShape(1,10,10,8,8,doc.Range(120*i,120*i))
        def locate(text):
            found = doc.Content.Duplicate
            assert found.Find.Execute(text,MatchWildcards=False)
            return found.Start
        first = locate("Before fixture")
        bold_start = locate("Kept bold")
        doc.Range(bold_start,bold_start+4).Font.Bold = True
        end = table.Range.End
        original = doc.Content.Text
        def verify_large(expected, bold_at):
            assert doc.Content.Text == expected
            assert doc.Range(bold_at,bold_at+4).Font.Bold == -1
            assert doc.Shapes.Count == 13 and box.TextFrame.TextRange.Text.rstrip("\r") == "Box payload", (doc.Shapes.Count,repr(box.TextFrame.TextRange.Text))
            assert doc.Tables.Count == 1 and doc.Tables(1).Cell(1,1).Range.Text == "Merged fixture\r\x07", (doc.Tables.Count,repr(table.Cell(1,1).Range.Text))
        doc.Content.Select()
        subprocess.run([*pane,"200,000자까지"],check=True,timeout=30)
        verify_large(original,bold_start)
        for trial in range(3):
            doc.Range(first,end).Select()
            subprocess.run([*pane,"Before fixture","-DeleteBlock"],check=True,timeout=90)
            changed = original.replace("Remove me\r","")
            verify_large(changed,bold_start-len("Remove me\r"))
            assert doc.Undo()
            verify_large(original,bold_start)
            assert doc.Redo()
            verify_large(changed,bold_start-len("Remove me\r"))
            if trial == 2:
                saved = Path(fixture) / "large-edited.docx"
                doc.SaveAs2(str(saved),FileFormat=16)
                copy = saved.with_name("reopen.docx")
                shutil.copyfile(saved,copy)
                reopened = word.Documents.Open(str(copy),ReadOnly=True)
                try:
                    assert reopened.Content.Text == changed and reopened.Tables.Count == 1 and reopened.Shapes.Count == 13
                    assert reopened.Tables(1).Cell(1,1).Range.Text == "Merged fixture\r\x07"
                    assert any(s.Type == 17 and s.TextFrame.TextRange.Text.rstrip("\r")=="Box payload" for s in reopened.Shapes)
                    found = reopened.Content.Duplicate
                    assert found.Find.Execute("Kept bold") and reopened.Range(found.Start,found.Start+4).Font.Bold == -1
                finally:
                    reopened.Close(0)
                    doc.Activate()
            assert doc.Undo()
            verify_large(original,bold_start)
        print(f"PASS: {len(original)} characters, three mixed-selection deletion/undo/redo cycles",flush=True)
        doc.Range(first,end).Select()
        subprocess.run([*pane,"Before fixture","-PartialDraft"],check=True,timeout=30)
        neighbor = doc.Range(bold_start,bold_start+4)
        neighbor.Font.Italic = True
        doc.Range(first,end).Select()
        subprocess.run([*pane,"선택한 본문을 적용했습니다.","-PartialApply"],check=True,timeout=30)
        verify_large(original.replace("Before fixture","Local fixture"),bold_start-1)
        assert doc.Range(bold_start-1,bold_start+3).Font.Italic == -1
        assert doc.Undo()
        verify_large(original,bold_start)
        assert doc.Range(bold_start,bold_start+4).Font.Italic == -1
        for item in list(doc.Shapes):
            item.Delete()
        doc.Content.Text="Twin pictures"
        doc.Content.Font.Reset()  # This fixture exercises plain text around two pictures.
        first_picture=doc.InlineShapes.AddPicture(str(repo / "scripts/native-pane/fixtures/icon16.png"),False,True,doc.Range(0,0))
        second_picture=doc.InlineShapes.AddPicture(str(repo / "scripts/native-pane/fixtures/icon32.png"),False,True,doc.Range(1,1))
        first_picture.AlternativeText="First";second_picture.AlternativeText="Second"
        doc.Content.Select()
        old=doc.Content.Text
        subprocess.run([*pane,"<!-- Word 개체 2 -->","-Mixed"],check=True,timeout=30)
        assert doc.Content.Text==old[:-1]+" changed\r" and doc.InlineShapes.Count==2
        assert first_picture.AlternativeText=="First" and second_picture.AlternativeText=="Second"
        assert doc.Undo() and doc.Content.Text==old
        # Read the same editable table, then change Word after the editor draft is prepared.
        doc.Content.Text = "Conflict fixture"
        table = doc.Tables.Add(doc.Range(doc.Content.End-1,doc.Content.End-1),2,2)
        table.Cell(1,1).Range.InsertBefore("Alpha")
        table.Cell(2,1).Range.InsertBefore("Original")
        insert=table.Cell(2,2).Range.Start
        nested=doc.Tables.Add(doc.Range(insert,insert),1,1)
        nested.Cell(1,1).Range.InsertBefore("Plain")
        table.Cell(1,1).Range.InsertBefore("Plain")
        table.Range.Select()
        pane = ["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
        subprocess.run([*pane,"[1행 1열] PlainAlpha","-DraftOnly"],check=True,timeout=30)
        nested.Cell(1,1).Range.InsertBefore("External ")
        table.Range.Select()
        external = doc.Content.Text,neighbors()
        subprocess.run([*pane,"표의 내용이나 서식이 바뀌었습니다.","-ApplyOnly"],check=True,timeout=30)
        assert (doc.Content.Text,neighbors()) == external
        print("PASS: stale multi-cell draft refused before first write")
        # Begin the partial-conflict cases with a clean draft in the same pane.
        doc.Content.Text="Before fixture\rAnchor body"
        shape=doc.Shapes.AddShape(1,30,30,50,50,doc.Range(15,15))
        previous=doc.Content.Text
        for conflict in (False,True):
            doc.Content.Select()
            subprocess.run([*pane,"[Word 원본 부동 개체 문단","-PartialDraft"],check=True,timeout=30)
            if conflict: doc.Range(0,6).Text="Remote"
            else: doc.Range(15,15).InsertAfter("Other ")
            doc.Content.Select()
            external=doc.Content.Text
            result="Word 대상 문단이 바뀌었습니다." if conflict else "선택한 본문을 적용했습니다."
            subprocess.run([*pane,result,"-PartialApply"],check=True,timeout=30)
            assert doc.Content.Text==(external if conflict else external.replace("Before","Local"))
            if not conflict:
                assert doc.Undo() and doc.Content.Text==external
                assert doc.Undo() and doc.Content.Text==previous
        # One saved fixture covers repeated formula identity, the linked image bytes and an opaque table.
        from hashlib import sha256
        from zipfile import ZipFile
        from xml.etree import ElementTree as ET
        import posixpath
        def restart_owned_word():
            global word,process_handle
            word.Quit(0)
            assert win32event.WaitForSingleObject(process_handle,45000)==win32event.WAIT_OBJECT_0
            word=win32com.client.DispatchEx("Word.Application")
            word.Visible=True
            bootstrap=word.Documents.Add()
            _,pid=win32process.GetWindowThreadProcessId(bootstrap.ActiveWindow.Hwnd)
            process_handle=win32api.OpenProcess(0x00100000,False,pid)
            cleanup.callback(process_handle.Close)
        restart_owned_word()
        doc=word.Documents.Add()
        pane=[*pane[:-1],str(doc.ActiveWindow.Hwnd)]
        doc.Content.Text="Before mixed\rPictures here\rShape anchor\rTail"
        pic_at=doc.Paragraphs(2).Range.Start
        for i,(icon,alt) in enumerate([(16,"owb:math:feedabcd x"),(32,"ordinary"),(80,"owb:math:feedabcd x")]):
            pic=doc.InlineShapes.AddPicture(str(repo/f"scripts/native-pane/fixtures/icon{icon}.png"),False,True,doc.Range(pic_at+i,pic_at+i))
            pic.AlternativeText=alt
        box=doc.Shapes.AddTextbox(1,30,30,80,30,doc.Paragraphs(3).Range)
        box.TextFrame.TextRange.Text="Mixed box"
        table=doc.Tables.Add(doc.Range(doc.Content.End-1,doc.Content.End-1),2,2)
        table.Cell(1,1).Merge(table.Cell(1,2))
        table.Cell(1,1).Range.InsertBefore("Merged cell")
        def image_links(path):
            with ZipFile(path) as archive:
                root=ET.fromstring(archive.read("word/document.xml"))
                rels={r.get("Id"):r.get("Target") for r in ET.fromstring(archive.read("word/_rels/document.xml.rels"))}
                result=[]
                for drawing in root.findall(".//{*}inline"):
                    blip=drawing.find(".//{*}blip")
                    if blip is None: continue
                    rid=blip.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")
                    target=posixpath.normpath(posixpath.join("word",rels[rid]))
                    result.append((drawing.find("{*}docPr").get("descr"),sha256(archive.read(target)).hexdigest()))
                return result
        before_file=Path(fixture)/"mixed-original.docx"
        doc.SaveAs2(str(before_file),FileFormat=16)
        links=image_links(before_file)
        assert [alt for alt,_ in links]==["owb:math:feedabcd x","ordinary","owb:math:feedabcd x"]
        assert len(set(digest for _,digest in links))==3
        subprocess.run([*pane,"-Open","-OpenOnly"],check=True,timeout=45)
        doc.Paragraphs(2).Range.Select()
        subprocess.run([*pane,"$x$<!-- Word 개체 3 -->"],check=True,timeout=30)
        doc.Content.Select()
        baseline=doc.Content.Text
        subprocess.run([*pane,"$x$<!-- Word 개체 3 -->","-Blocks"],check=True,timeout=30)
        edited=baseline.replace("Before","Added\rRevised")
        assert doc.Content.Text==edited
        assert doc.Undo() and doc.Content.Text==baseline
        assert doc.Redo() and doc.Content.Text==edited
        after_file=Path(fixture)/"mixed-edited.docx"
        doc.SaveAs2(str(after_file),FileFormat=16)
        assert image_links(after_file)==links
        restart_owned_word()
        doc=word.Documents.Open(str(after_file))
        doc.Activate()
        doc.ActiveWindow.View.Type=3
        pane=[*pane[:-1],str(doc.ActiveWindow.Hwnd)]
        assert doc.Content.Text==edited and doc.Shapes.Count==1 and doc.Tables.Count==1
        assert doc.Shapes(1).TextFrame.TextRange.Text.rstrip("\r")=="Mixed box"
        assert doc.Tables(1).Cell(1,1).Range.Text=="Merged cell\r\x07"
        # Opening the pane after a Word restart can collapse the selection.
        subprocess.run([*pane,"-Open","-OpenOnly"],check=True,timeout=45)
        doc.InlineShapes(1).Range.Paragraphs(1).Range.Select()
        assert word.Selection.InlineShapes.Count==3
        subprocess.run([*pane,"$x$<!-- Word 개체 3 -->"],check=True,timeout=45)
        # Read a different unique range after reopening to exclude a stale WebView result.
        doc.Paragraphs(1).Range.Select()
        subprocess.run([*pane,"Added","-EditText"],check=True,timeout=30)
        assert doc.Content.Text==edited.replace("Added","revised",1)
        assert doc.Undo() and doc.Content.Text==edited
        print("PASS: repeated equation sources, image relationships and opaque objects after edit, Undo/Redo and reopen")
        assert b"obsidianinword.exe" not in subprocess.check_output(["tasklist","/fi","imagename eq ObsidianInWord.exe"]).lower()
    finally:
        word.Quit(0)
        del word
        if process_handle and win32event.WaitForSingleObject(process_handle,45000) != win32event.WAIT_OBJECT_0:
            raise RuntimeError("Owned Word process did not finish closing")

for key_name in (r"Software\Classes\ObsidianInWord.NativePane",r"Software\Classes\ObsidianInWord.NativeEditorControl",
                 r"Software\Microsoft\Office\Word\Addins\ObsidianInWord.NativePane",
                 r"Software\Classes\CLSID\{EA0FD484-E7CD-4CBE-BA43-C3379B613B9C}",
                 r"Software\Classes\CLSID\{76BB8C3A-746A-4C5D-A9EC-6066B73F4C8A}"):
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER,key_name):
            raise RuntimeError("Test registration remained after removal")
    except FileNotFoundError:
        pass
