"""Temporarily register the native prototype in HKCU for an owned, blank desktop Word instance."""
from contextlib import ExitStack
from pathlib import Path
import os
import json
from urllib.parse import quote
import subprocess
import shutil
import tempfile
import sys
import winreg

import win32com.client
import win32api
import win32event
import win32process

repo = Path(__file__).resolve().parents[2]
dll = Path(os.environ.get("OIW_NATIVE_PACKAGE",repo / "native/word-addin/bin/Release/net48")) / "ObsidianInWord.NativePane.dll"
assert dll.exists() and (dll.parent / "editor/index.html").exists()
for process in ("WINWORD.EXE", "ObsidianInWord.exe"):
    if process.lower().encode() in subprocess.check_output(["tasklist", "/fi", "imagename eq " + process]).lower():
        raise SystemExit("Close Word and the companion before this owned-fixture test.")

with ExitStack() as cleanup:
    profile = Path(cleanup.enter_context(tempfile.TemporaryDirectory()))
    os.environ["WEBVIEW2_USER_DATA_FOLDER"]=str(profile)
    plugin_test = "--plugins" in sys.argv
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
        readDraft("test-b");
        await waitFor(()=>document.getElementById("inline-confirm-yes"));
        document.getElementById("inline-confirm-yes").click();
        await waitFor(()=>view.state.doc.toString()==="original" && document.getElementById("status").textContent.includes("완료"));
        document.getElementById("open-drafts").click();
        const fields=document.querySelectorAll("#draft-list textarea");
        must(fields.length===2 && fields[0].value==="original" && fields[1].value==="draft A","compare other document draft");
        document.getElementById("draft-dialog").close();
        readDraft("test-a");
        await waitFor(()=>document.getElementById("inline-confirm-yes"));
        document.getElementById("inline-confirm-yes").click();
        await waitFor(()=>view.state.doc.toString()==="draft A" && view.state.selection.main.head===3);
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
            const text=old.includes("Bullet alpha") ? old.replace("Bullet alpha","Bullet changed").replace("Number second","Number edited") : old.startsWith("한글") ? old.replace("끝","수정") : old==='Cancel fixture'?String.raw`Before $\\cancel{x}+\\bcancel{y}+\\xcancel{z}$ after`:label==='문단 삭제'?old.replace('Remove me\\n\\n',''):label==='부분 수정'?old.replace('Before','Local'):label==='보존 편집' && old.startsWith('Keep style')?old.replace('Keep style','Keep style\\n\\nNew line'):label==='보존 편집' && old.includes('Last edit')?old.replace('First edit','Changed first').replace('Last edit','Changed last'):label==='보존 편집'?old.replace('Before','Added\\n\\nRevised'):(label==='수식 수정'||label==='그림 출력')?old.replace('$y$','$x^2$'):label==='본문 수정' && old==='Fence fixture'?['~~~~tex','$first$','~~~','$literal$','~~~~','','$x$'].join('\\n'):label==='본문 수정' && old.includes('Roundtrip')?old.replace('Roundtrip','Edited'):label==='본문 수정'?'**revised**':label==='혼합 수정'?(old.endsWith(' changed')?old:old+' changed'):
              old.replace('[1행 3열] Plain','[1행 3열] Revised').replace('[3행 3열] Plain','[3행 3열] Changed').replace('Alpha','**Bold** _Italic_ ~~Strike~~ `Code` [Link](https://example.com)').replace(/(\\| )(_Italic_|\\*Italic\\*|Original)( \\|)/,'$1Updated$3');
            if(old.startsWith("한글") && v.state.selection.main.head!==7) throw Error("caret read");
            v.dispatch({changes:{from:0,to:v.state.doc.length,insert:text},selection:old.startsWith("한글")?{anchor:8}:undefined,userEvent:'input.type'});
          };
        }""",encoding="utf-8")
        if "--omml-syntax" in sys.argv:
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
        if "--hybrid-edit" in sys.argv:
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
        if "--preflight" in sys.argv:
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
        if "--repeat-style" in sys.argv:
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
        if "--note-formats" in sys.argv:
            (editor/"fixture-edit.mjs").write_text(r"""
            const view=document.querySelector('.cm-content').cmTile.root.view;
            const source="---\ntitle: HiddenTitle\n---\nStart #연구/노트 %%Secret $x$%%visible^[Foot text]\n\n---\n\n[[강의#개요|Jump]]\n\nGapA\n\n\nGapB\n\n> [!note]- Closed\n> HiddenBody\n\nOutside\n\n> [!tip]+ Open\n> VisibleBody\n\n==***Strong*** $a$ Tail==\n\n- List\n  - Nested $b$\n    more\n\n    ~~~txt\n    #code %%literal%%\n    ~~~\n\n- Visual\n  - Photo ![[sample.png|30]]\n\nFinal";
            view.dispatch({changes:{from:0,insert:source}});
            document.getElementById("status").textContent="Long input ready";
            """,encoding="utf8")
        if "--bullets" in sys.argv:
            mode="images" if "--images" in sys.argv else "hybrid"
            (editor/"fixture-edit.mjs").write_text(r"""
            const view=document.querySelector('.cm-content').cmTile.root.view;
            document.getElementById("math-output").value="MODE";
            const source="Intro\n- First\n- **Second**\n  - Nested\n- Third\n\nAfter\n\n- 한국어 $a$ 항목\n  - $c$ nestedMath\n\n- $x$ math\n- End $y$\n- $z$\n- Last\n\n- [ ] Task\n- Normal\n\n- Standalone\n\n3. Alpha $d$\n4. Mid $b$ test\n5. Omega\n\nFinal";
            view.dispatch({changes:{from:0,insert:source}});
            document.getElementById("status").textContent="Long input ready";
            """.replace("MODE",mode),encoding="utf8")
        if "--alignment" in sys.argv:
            mode="images" if "--images" in sys.argv else "hybrid"
            (editor/"fixture-edit.mjs").write_text(r"""
            const view=document.querySelector('.cm-content').cmTile.root.view;
            document.getElementById("math-output").value="MODE";
            document.getElementById("math-appearance-source").value="PROFILE";
            const source="Intro\n**Before**\n$$\nx^2\n$$\nAfter\nTail\n\nLeft\n$$y$$\n$$z$$\nRight\n\nInline $w$ end";
            view.dispatch({changes:{from:0,insert:source}});
            document.getElementById("status").textContent="Long input ready";
            """.replace("MODE",mode).replace("PROFILE",os.getenv("OIW_PROFILE","manual")),encoding="utf8")
        if "--styles" in sys.argv:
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
        if "--actions" in sys.argv:
            (editor/"fixture-edit.mjs").write_text("""
            const view=document.querySelector('.cm-content').cmTile.root.view;
            view.dispatch({changes:{from:0,insert:"**ActionCheck**"}});
            const edit=document.createElement("button");
            edit.textContent="시험 연속 수정";
            edit.onclick=()=>view.dispatch({changes:{from:2,to:13,insert:"RevisedCheck"}});
            document.body.prepend(edit);
            document.getElementById("status").textContent="Long input ready";
            """,encoding="utf8")
        if "--vault" in sys.argv:
            from vault_notes import prepare_note
            note = prepare_note(Path(sys.argv[sys.argv.index("--vault")+1]),editor)
            images=note["folder"]
        if any(flag in sys.argv for flag in ("--notes","--note-formats","--many-math","--vault")):
            if "--vault" not in sys.argv:
                images=fixture/"images"
                images.mkdir()
                shutil.copyfile(repo/"scripts/native-pane/fixtures/icon32.png",images/"sample.png")
                shutil.copyfile(images/"sample.png",images/"sketch.excalidraw.png")
            config=Path(os.environ["LOCALAPPDATA"])/"ObsidianInWord"/"attachments.txt"
            config.parent.mkdir(exist_ok=True)
            if config.exists(): cleanup.callback(config.write_bytes,config.read_bytes())
            else: cleanup.callback(config.unlink,missing_ok=True)
            config.write_text(str(images),encoding="utf8")
        if "--notes" in sys.argv:
            (editor/"fixture-edit.mjs").write_text(r"""
            const view=document.querySelector('.cm-content').cmTile.root.view;
            const source='<u>Under</u> <font color="#245bdb">Blue</font> <mark style="background:#b1ffff">Mark</mark><br>Tail\n\n![[sample.png|center|80]]\nAfterPicture\n\n| A | B |\n| --- | --- |\n| ![[sample.png\\|40]] | ok |\n\nMath $x^2$ end';
            view.dispatch({changes:{from:0,insert:source}});
            document.getElementById('status').textContent='Long input ready';
            """,encoding="utf8")
        if "--many-math" in sys.argv:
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
        if "--long" in sys.argv:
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
    if "--stress" in sys.argv or "--md-stress" in sys.argv:
        script = "md-stress.mjs" if "--md-stress" in sys.argv else "stress.mjs"
        shutil.copyfile(Path(__file__).with_name(script),editor/"fixture-edit.mjs")
    if "--public" in sys.argv:
        from public_docs import prepare
        sample = prepare(Path(sys.argv[sys.argv.index("--public")+1]), fixture, editor)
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
        if "--vault" in sys.argv:
            from vault_notes import run_note
            run_note(word, doc, note, fixture)
            raise SystemExit(0)
        if "--public" in sys.argv:
            from public_docs import exercise
            exercise(word, sample)
            raise SystemExit(0)
        if "--stress" in sys.argv or "--md-stress" in sys.argv:
            from stress import run_stress
            run_stress(word,doc,fixture,repo,edit_md="--md-stress" in sys.argv)
            raise SystemExit(0)
        if "--restore" in sys.argv:
            from xml.etree import ElementTree as ET
            pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
            def click(*args):
                subprocess.run([*pane,*args],check=True,timeout=50)
            doc.Content.Text="One\rTwo\rThree\rFour\rFive\rSix\r"
            doc.Range(0,3).Font.Bold=-1
            eq=doc.OMaths.Add(doc.Range(4,7))
            eq.OMaths(1).BuildUp()
            doc.Tables.Add(doc.Paragraphs(4).Range,2,2).Cell(1,1).Range.Text="Cell"
            doc.Paragraphs(1).Range.ListFormat.ApplyBulletDefault()
            click("-Open","-OpenOnly")
            def fingerprint():
                body=ET.fromstring(doc.Content.WordOpenXML).find(".//{*}body")
                return (doc.Content.Text,doc.Tables.Count,doc.OMaths.Count,doc.Paragraphs.Count,
                        [p.Range.ListFormat.ListString for p in doc.Paragraphs],
                        [e.text for e in body.iter() if e.tag.endswith("}t")],
                        [e.tag for e in body.iter() if e.tag.split("}")[-1] in ("p","tbl","tc","tr","oMath","b","i","br","tab","numPr")])
            before=fingerprint()
            print("original tables, equations, paragraphs",before[1:4])
            doc.Content.Select()
            click("불러오기 완료")
            doc.Content.Delete()
            assert doc.Content.End==1
            click("불러온 Word 원본을 복원했습니다.","-ApplyOnly")
            after=fingerprint()
            print("restored",after[1:4],"matches",[a==b for a,b in zip(before,after)])
            assert before==after
            assert doc.Undo() and doc.Content.End==1
            assert doc.Redo() and fingerprint()==before
            saved=fixture/"restored.docx"
            doc.SaveAs2(str(saved),FileFormat=16,AddToRecentFiles=False)
            doc.Close(0)
            doc=word.Documents.Open(str(saved),ReadOnly=True,AddToRecentFiles=False)
            assert fingerprint()==before
            print("PASS: restore full body after deletion, Undo, Redo and reopen")
            raise SystemExit(0)
        if "--complex-scopes" in sys.argv:
            pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
            subprocess.run([*pane,"-Open","-OpenOnly"],check=True,timeout=40)
            doc.Content.Text="First edit\rOuter begin\rInner text\rOuter end\rTable before\rTable after\rTracked start\rTracked end\rLast edit"
            def span(a,b):
                return doc.Range(doc.Paragraphs(a).Range.Start,doc.Paragraphs(b).Range.End-1)
            doc.ContentControls.Add(0,span(2,4)).Title="Outer"
            doc.ContentControls.Add(0,span(3,3)).Title="Inner"
            doc.TrackRevisions=True
            span(7,8).InsertBefore("Revised ")
            doc.TrackRevisions=False
            pos=span(6,6).Start
            table=doc.Tables.Add(doc.Range(pos,pos),2,2)
            table.Cell(1,1).Range.InsertBefore("CellOne")
            doc.Bookmarks.Add("AcrossTable",doc.Range(span(5,5).Start,table.Range.End+11))
            original=doc.Content.Text
            table.Range.Select()
            subprocess.run([*pane,"[Word 원본 책갈피"],check=True,timeout=60)
            doc.Content.Select()
            subprocess.run([*pane,"[Word 원본 변경 추적","-Blocks"],check=True,timeout=75)
            def verify(text):
                assert doc.Content.Text==text,ascii(doc.Content.Text)
                assert sorted(x.Title for x in doc.ContentControls)==["Inner","Outer"]
                assert "CellOne" in doc.Bookmarks("AcrossTable").Range.Text
                assert doc.Revisions.Count==1 and doc.Revisions(1).Range.Text=="Revised "
            expected=original.replace("First edit","Changed first").replace("Last edit","Changed last")
            verify(expected)
            assert doc.Undo()
            verify(original)
            assert doc.Redo()
            verify(expected)
            print("PASS: nested controls, bookmark spanning table, tracked change")
            raise SystemExit(0)
        if "--lists" in sys.argv:
            pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
            subprocess.run([*pane,"-Open","-OpenOnly"],check=True,timeout=40)
            doc.Content.Text="First edit\rBullet alpha\rBullet beta\rBetween\rNumber first\rNumber second\rHidden start\rHidden middle\rHidden end\rLast edit"
            def span(a,b):
                return doc.Range(doc.Paragraphs(a).Range.Start,doc.Paragraphs(b).Range.End-1)
            span(2,3).ListFormat.ApplyBulletDefault()
            span(5,6).ListFormat.ApplyNumberDefault()
            span(2,2).Words(1).Font.Bold=True
            doc.Bookmarks.Add("_HiddenFixture",span(7,9))
            doc.Bookmarks.ShowHidden=False
            original=doc.Content.Text
            span(8,8).Select()
            subprocess.run([*pane,"[Word 원본 책갈피"],check=True,timeout=60)
            doc.Content.Select()
            subprocess.run([*pane,"Bullet alpha","-Blocks"],check=True,timeout=60)
            expected=original.replace("Bullet alpha","Bullet changed").replace("Number second","Number edited")
            def verify(d,text):
                assert d.Content.Text==text,ascii(d.Content.Text)
                assert d.Paragraphs(2).Range.Words(1).Font.Bold
                assert d.Paragraphs(2).Range.ListFormat.ListType==2
                assert [d.Paragraphs(i).Range.ListFormat.ListString for i in (5,6)]==["1.","2."]
                assert d.Bookmarks("_HiddenFixture").Range.Text=="Hidden start\rHidden middle\rHidden end"
            verify(doc,expected)
            assert not doc.Bookmarks.ShowHidden
            assert doc.Undo()
            verify(doc,original)
            assert doc.Redo()
            verify(doc,expected)
            saved=fixture/"lists.docx"
            doc.SaveAs2(str(saved),FileFormat=16,AddToRecentFiles=False)
            snapshot=fixture/"check-lists.docx"
            shutil.copyfile(saved,snapshot)
            reopened=word.Documents.Open(str(snapshot),ReadOnly=True,AddToRecentFiles=False)
            try: verify(reopened,expected)
            finally: reopened.Close(0)
            print("PASS: native bullet and numbered text, hidden bookmark, bold, undo, redo and reopen")
            raise SystemExit(0)
        if "--dense" in sys.argv:
            pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
            subprocess.run([*pane,"-Open","-OpenOnly"],check=True,timeout=40)
            prefix="outside text\r"*1100
            body="Before fixture\rRemove me\r"+"".join(f"Row {i:04} unchanged\r" for i in range(300))+"Tail fixture\r"
            doc.Content.Text=prefix+body+"other text\r"*16000
            for i in range(1000):
                doc.Bookmarks.Add(f"Outer{i}",doc.Range(i*13,i*13+5))
            start=len(prefix)
            doc.Bookmarks.Add("Inside",doc.Range(start+25,start+31))
            original=doc.Content.Text
            for _ in range(3):
                doc.Range(start,start+len(body)).Select()
                subprocess.run([*pane,"Before fixture","-DeleteBlock"],check=True,timeout=90)
                assert doc.Content.Text==original.replace("Remove me\r","")
                assert doc.Bookmarks("Inside").Range.Text=="Row 00"
                assert doc.Undo() and doc.Content.Text==original
            doc.Range(start,start+len(body)).Select()
            subprocess.run([*pane,"Before fixture","-PartialDraft"],check=True,timeout=60)
            subprocess.run([*pane,"선택한 본문을 적용했습니다.","-PartialApply"],check=True,timeout=60)
            assert doc.Content.Text==original.replace("Before fixture","Local fixture")
            assert doc.Undo() and doc.Content.Text==original
            print("PASS: dense document",len(original),"characters",doc.Bookmarks.Count,"bookmarks")
            raise SystemExit(0)
        if "--embeds" in sys.argv:
            from zipfile import ZipFile
            from xml.etree import ElementTree as ET
            payload=fixture/"payload.docx"
            doc.Content.Text="Embedded content"
            doc.SaveAs2(str(payload),FileFormat=16,AddToRecentFiles=False)
            doc.Close(0)
            doc=word.Documents.Add()
            doc.Content.Text="First edit\rChart here\rEmbedded here\rLast edit"
            base=fixture/"base.docx"
            doc.SaveAs2(str(base),FileFormat=16,AddToRecentFiles=False)
            doc.Close(0)
            # Add a cached chart directly to the fixture so the test never starts Excel.
            source=fixture/"chart.docx"
            with ZipFile(base) as src, ZipFile(source,"w") as dst:
                for name in src.namelist():
                    data=src.read(name)
                    if name=="word/document.xml":
                        assert b"Chart here" in data
                        data=data.replace(b"<w:t>Chart here",b"""<w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">
                        <wp:extent cx="2000000" cy="1100000"/><wp:docPr id="300" name="Fixture"/>
                        <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
                        <c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="fixtureChart"/>
                        </a:graphicData></a:graphic></wp:inline></w:drawing><w:t>Chart here""")
                        data=data.replace(b"<w:t>Embedded here",b"""<w:object w:dxaOrig="720" w:dyaOrig="720">
                        <v:shape xmlns:v="urn:schemas-microsoft-com:vml" id="_x0000_i1025" style="width:36pt;height:36pt" o:ole="">
                        <v:imagedata r:id="preview"/></v:shape>
                        <o:OLEObject Type="Embed" ProgID="Word.Document.12" ShapeID="_x0000_i1025" DrawAspect="Icon" ObjectID="_1234567890" r:id="payload"/>
                        </w:object><w:t>Embedded here""")
                        assert b'fixtureChart' in data and b'ProgID' in data
                    elif name=="word/_rels/document.xml.rels":
                        data=data.replace(b"</Relationships>",b'<Relationship Id="fixtureChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="charts/chart1.xml"/><Relationship Id="payload" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="embeddings/content.docx"/><Relationship Id="preview" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/icon.png"/></Relationships>')
                    elif name=="[Content_Types].xml":
                        data=data.replace(b"</Types>",b'<Override PartName="/word/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/><Override PartName="/word/embeddings/content.docx" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document"/><Override PartName="/word/media/icon.png" ContentType="image/png"/></Types>')
                    dst.writestr(name,data)
                from base64 import b64decode
                dst.write(payload,"word/embeddings/content.docx")
                dst.writestr("word/media/icon.png",b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="))
                dst.writestr("word/charts/chart1.xml",b"""<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea>
                    <c:pieChart><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numLit><c:ptCount val="2"/>
                    <c:pt idx="0"><c:v>17</c:v></c:pt><c:pt idx="1"><c:v>42</c:v></c:pt>
                    </c:numLit></c:val></c:ser></c:pieChart></c:plotArea></c:chart></c:chartSpace>""")
            doc=word.Documents.Open(str(source),AddToRecentFiles=False)
            pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
            subprocess.run([*pane,"-Open","-OpenOnly"],check=True,timeout=40)
            old=doc.Content.Text
            doc.Content.Select()
            subprocess.run([*pane,"[Word 원본 차트","-Blocks"],check=True,timeout=75)
            expected=old.replace("First edit","Changed first").replace("Last edit","Changed last")
            assert doc.Content.Text==expected and doc.InlineShapes.Count==2
            assert doc.Undo() and doc.Content.Text==old
            assert doc.Redo() and doc.Content.Text==expected
            saved=fixture/"preserved.docx"
            doc.SaveAs2(str(saved),FileFormat=16,AddToRecentFiles=False)
            doc.Close(0)
            with ZipFile(saved) as dst, ZipFile(source) as src:
                def embedded(z):
                    return z.read(next(n for n in z.namelist() if n.startswith("word/embeddings/")))
                assert embedded(src)==embedded(dst)
                chart=ET.fromstring(dst.read("word/charts/chart1.xml"))
                assert [v.text for v in chart.findall(".//{*}pt/{*}v")]==["17","42"]
            doc=word.Documents.Open(str(saved),ReadOnly=True,AddToRecentFiles=False)
            assert doc.Content.Text==expected and doc.InlineShapes.Count==2
            print("PASS: chart values and embedded Word payload survived edits, Undo/Redo and reopen")
            raise SystemExit(0)
        if "--boundaries" in sys.argv:
            pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
            subprocess.run([*pane,"-Open","-OpenOnly"],check=True,timeout=40)
            doc.Content.Text="First edit\rBook start\rBook middle\rBook end\rNote start\rNote middle\rNote end\rBox start\rBox middle\rBox end\rDiagram\rLast edit"
            def span(first,last):
                return doc.Range(doc.Paragraphs(first).Range.Start,doc.Paragraphs(last).Range.End-1)
            doc.Bookmarks.Add("Across",span(2,4))
            doc.Comments.Add(span(5,7),"Keep scope")
            doc.ContentControls.Add(0,span(8,10)).Title="Across box"
            span(3,3).Font.Italic=True
            for i,label in [(3,"책갈피"),(6,"메모"),(9,"콘텐츠 컨트롤")]:
                span(i,i).Select()
                subprocess.run([*pane,"[Word 원본 "+label],check=True,timeout=75)
                print("PASS: middle paragraph",i)
            pos=doc.Paragraphs(11).Range.Start
            art=doc.InlineShapes.AddSmartArt(word.SmartArtLayouts(1),doc.Range(pos,pos))
            art.SmartArt.AllNodes(1).TextFrame2.TextRange.Text="Keep diagram"
            old=doc.Content.Text
            doc.Content.Select()
            subprocess.run([*pane,"[Word 원본 SmartArt","-Blocks"],check=True,timeout=60)
            def verify(d,text):
                assert d.Content.Text==text,ascii(d.Content.Text)
                assert d.Bookmarks("Across").Range.Text=="Book start\rBook middle\rBook end"
                assert d.Paragraphs(3).Range.Characters(1).Font.Italic
                assert d.Comments(1).Scope.Text=="Note start\rNote middle\rNote end"
                assert d.Comments(1).Range.Text=="Keep scope"
                assert d.ContentControls(1).Title=="Across box"
                assert "Box middle" in d.ContentControls(1).Range.Text
                assert d.InlineShapes(1).SmartArt.AllNodes(1).TextFrame2.TextRange.Text=="Keep diagram"
            expected=old.replace("First edit","Changed first").replace("Last edit","Changed last")
            verify(doc,expected)
            assert doc.Undo()
            verify(doc,old)
            assert doc.Redo()
            verify(doc,expected)
            saved=fixture/"boundaries.docx"
            doc.SaveAs2(str(saved),FileFormat=16,AddToRecentFiles=False)
            snapshot=fixture/"reopen.docx"
            shutil.copyfile(saved,snapshot)
            reopened=word.Documents.Open(str(snapshot),ReadOnly=True,AddToRecentFiles=False)
            try: verify(reopened,expected)
            finally: reopened.Close(0)
            print("PASS: enclosing ranges, SmartArt, edits, Undo/Redo and reopen")
            raise SystemExit(0)
        if "--protected" in sys.argv:
            pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
            subprocess.run([*pane,"-Open","-OpenOnly"],check=True,timeout=40)
            doc.Content.Text="First edit\rFootnote text\rLink label\rBookmark text\rComment text\rField text\rEndnote text\rControl text\rList text\rLast edit"
            def target(text):
                r=doc.Content.Duplicate
                assert r.Find.Execute(text,MatchWildcards=False)
                return r
            doc.Range(0,5).Font.Bold=True
            doc.Bookmarks.Add("FixtureKey",target("Bookmark text"))
            doc.Hyperlinks.Add(target("Link label"),"https://example.org/fixture")
            doc.Comments.Add(target("Comment text"),"Keep comment")
            doc.ContentControls.Add(1,target("Control text")).Title="Fixture control"
            target("List text").ListFormat.ApplyBulletDefault()
            for text,notes,label in [("Footnote text",doc.Footnotes,"Foot body"),("Endnote text",doc.Endnotes,"End body")]:
                r=target(text)
                r.Collapse(0)
                note=notes.Add(r)
                note.Range.Text=label
                assert label in note.Range.Text
            r=target("Field text")
            r.Collapse(0)
            doc.Fields.Add(r,33)
            old=doc.Content.Text
            doc.Content.Select()
            subprocess.run([*pane,"[Word 원본 각주","-Blocks"],check=True,timeout=60)
            def verify(d,expected):
                assert d.Content.Text==expected,ascii(d.Content.Text)
                assert d.Bookmarks("FixtureKey").Range.Text=="Bookmark text"
                assert d.Hyperlinks(1).Address=="https://example.org/fixture"
                assert d.Comments(1).Range.Text=="Keep comment"
                assert d.ContentControls(1).Title=="Fixture control"
                assert d.Paragraphs(9).Range.ListFormat.ListType!=0
                assert "Foot body" in d.Footnotes(1).Range.Text and "End body" in d.Endnotes(1).Range.Text
                assert any(field.Type==33 for field in d.Fields)
            expected=old.replace("First edit","Changed first").replace("Last edit","Changed last")
            verify(doc,expected)
            assert doc.Undo()
            verify(doc,old)
            assert doc.Redo()
            verify(doc,expected)
            saved=fixture/"protected.docx"
            doc.SaveAs2(str(saved),FileFormat=16)
            snapshot=fixture/"check-protected.docx"
            shutil.copyfile(saved,snapshot)
            reopened=word.Documents.Open(str(snapshot),ReadOnly=True,AddToRecentFiles=False)
            try: verify(reopened,expected)
            finally: reopened.Close(0)
            print("PASS: notes, hyperlink, bookmark, comment, field, content control and list survived edits, Undo/Redo and reopen")
            raise SystemExit(0)
        if "--preflight" in sys.argv:
            pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
            subprocess.run([*pane,"Review jump passed","-Open","-ApplyOnly"],check=True,timeout=45)
            assert doc.Content.Text=="\r"
            subprocess.run([*pane,"이미지 1개","-ApplyOnly"],check=True,timeout=45)
            assert "absent-image-oiw.png" in doc.Content.Text and "$broken" in doc.Content.Text
            assert doc.Undo() and doc.Content.Text=="\r"
            print("PASS: preflight warnings, jump, unchanged Word, apply anyway and Undo")
            raise SystemExit(0)
        if "--repeat-style" in sys.argv:
            pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
            subprocess.run([*pane,"-Open","-OpenOnly"],check=True,timeout=45)
            doc.Content.Text="Cycle0 Format end"
            r=doc.Range(7,13)
            r.Font.Bold=True
            r.Font.Italic=True
            r.Shading.BackgroundPatternColor=0x8ff8ff
            for trial in range(3):
                doc.Range(0,17).Select()
                selected=doc.ActiveWindow.Selection.Range
                assert (selected.Start,selected.End,selected.StoryType)==(0,17,1)
                subprocess.run([*pane,"Cycle"+str(trial),"-EditText"],check=True,timeout=55)
                r=doc.Range(7,13)
                print(trial,ascii(doc.Content.Text),r.Font.Bold,r.Font.Italic,r.Shading.BackgroundPatternColor)
                assert doc.Content.Text=="Cycle"+str(trial+1)+" Format end\r"
                assert r.Font.Bold==-1 and r.Font.Italic==-1 and r.Shading.BackgroundPatternColor==0x8ff8ff
                assert doc.Range(14,17).Font.Bold==0
            print("PASS: three formatted Word read/edit/apply cycles")
            raise SystemExit(0)
        if "--note-formats" in sys.argv:
            pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
            subprocess.run([*pane,"Long input ready","-Open","-LongInput"],check=True,timeout=90)
            def locate(text):
                r=doc.Content.Duplicate
                assert r.Find.Execute(text,MatchWildcards=False)
                return r
            assert "Secret" not in doc.Content.Text and "HiddenTitle" not in doc.Content.Text and "OWBNATIVE" not in doc.Content.Text
            assert doc.Footnotes.Count==1 and "Foot text" in doc.Footnotes(1).Range.Text
            from urllib.parse import unquote
            assert unquote(doc.Hyperlinks(1).Address).endswith("file=강의#개요")
            assert "#code %%literal%%" in doc.Content.Text
            assert "GapA\r\xa0\rGapB" in doc.Content.Text
            assert locate("#연구/노트").Font.Color==0xa85f31
            assert locate("Nested").ListFormat.ListLevelNumber==2
            assert doc.InlineShapes.Count==1 and locate("Photo").ListFormat.ListLevelNumber==2
            assert locate("Final").ListFormat.ListType==0
            assert locate("Final").Font.Italic==0 and locate("Final").Font.Bold==0
            assert locate("Closed").ParagraphFormat.CollapsedByDefault==-1
            assert locate("Open").ParagraphFormat.CollapsedByDefault==0
            assert locate("Outside").Paragraphs(1).Previous().OutlineLevel==9
            assert doc.Paragraphs(2).Borders(-3).LineStyle!=0
            assert locate("Closed").Paragraphs(1).CollapsedState
            assert not locate("Open").Paragraphs(1).CollapsedState
            assert locate("Strong").Shading.BackgroundPatternColor==locate("Tail").Shading.BackgroundPatternColor==0x8ff8ff
            assert locate("Strong").Font.Bold==-1 and locate("Strong").Font.Italic==-1
            assert locate("Closed").Paragraphs(1).OutlineLevel==9
            assert locate("Open").Paragraphs(1).OutlineLevel==9
            assert doc.Undo() and doc.Content.Text=="\r" and doc.Redo()
            assert doc.Footnotes.Count==1 and "Outside" in doc.Content.Text
            assert locate("Closed").ParagraphFormat.CollapsedByDefault==-1
            print("PASS: note formats")
            raise SystemExit(0)
        if "--bullets" in sys.argv:
            pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
            subprocess.run([*pane,"Long input ready","-Open","-LongInput"],check=True,timeout=90)
            def verify_bullets():
                rows=[(p.Range.Text.rstrip("\r"),p.Range.ListFormat.ListString,p.Range.ListFormat.ListLevelNumber) for p in doc.Paragraphs if p.Range.Text!="\r"]
                print(mode,ascii(rows))
                assert len(rows)==19 and rows[-1][0]=="Final"
                assert all(not rows[i][1] for i in (0,5,18))
                assert all(rows[i][1]==rows[1][1] and rows[i][1] and rows[i][2]==1 for i in (1,2,4,6,8,9,10,11,13,14))
                assert rows[7][1:]==rows[3][1:] and rows[7][2]==2
                assert [row[1] for row in rows[15:18]]==["3.","4.","5."]
                assert "OWBNATIVE" not in doc.Content.Text
                assert (doc.InlineShapes.Count if mode=="images" else doc.OMaths.Count)==7
            verify_bullets()
            assert doc.Undo() and doc.Content.Text=="\r" and doc.Redo()
            verify_bullets()
            print("PASS: bullet and numbered lists with equations",mode)
            raise SystemExit(0)
        if "--omml-syntax" in sys.argv:
            def pane(*args):
                subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                                str(doc.ActiveWindow.Hwnd),*args],check=True,timeout=60)
            def verify(changed):
                assert doc.InlineShapes.Count==0 and doc.OMaths.Count==6,ascii(doc.Content.Text)
                from xml.etree.ElementTree import fromstring
                xml=fromstring(doc.Content.WordOpenXML)
                maths=xml.findall(".//{*}body//{*}oMath")
                def value(eq):
                    return "".join(t.text or "" for t in eq.findall(".//{*}t"))
                assert [value(eq) for eq in maths]==(["z∉A","Mi","|w|","nCk"] if changed else ["x∉A","Li","|y|","nCr"])+["⌜P⌝⊢Q","A⊨B"],[ascii(value(eq)) for eq in maths]
                assert "script" in maths[1].find(".//{*}scr").attrib.values()
                assert maths[3].find(".//{*}sPre") is not None
            pane("Long input ready","-Open","-LongInput")
            verify(False)
            doc.Paragraphs(1).Range.Select()
            pane(r"Test $x\notin A$ and $\mathcal{L}_i$ and $|y|$ and ${}_n^{}{C_r}$ and $\ulcorner P\urcorner\vdash Q$ and $A\vDash B$ end","-Equation")
            verify(True)
            assert doc.Undo()
            verify(False)
            assert doc.Redo()
            verify(True)
            saved=fixture/"syntax.docx"
            doc.SaveAs2(str(saved),FileFormat=16,AddToRecentFiles=False)
            doc.Close(0)
            doc=word.Documents.Open(str(saved),AddToRecentFiles=False)
            verify(True)
            pane("-Open","-OpenOnly")
            doc.Paragraphs(1).Range.Select()
            pane(r"Test $z\notin A$ and $\mathcal{M}_i$ and $|w|$ and ${}_n^{}{C_k}$ and $\ulcorner P\urcorner\vdash Q$ and $A\vDash B$ end")
            print("PASS: editable negation, script, bars and prescripts, Undo/Redo, reopen")
            raise SystemExit(0)
        if "--hybrid-edit" in sys.argv:
            def pane(*args):
                subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                                str(doc.ActiveWindow.Hwnd),*args],check=True,timeout=60)
            long=r"\boxed{"+r"\,x"*41+"+a}"
            # Retry only reads rejected while Word finishes processing a pane click.
            def verify(*args):
                import time
                import pywintypes
                deadline=time.monotonic()+3
                while True:
                    try:
                        return inspect_equations(*args)
                    except pywintypes.com_error as error:
                        if error.hresult not in (-2147418111,-2147417846) or time.monotonic()>=deadline:
                            raise
                        time.sleep(.1)

            def inspect_equations(left,right,mid):
                pictures=[(obj.Range.Start,obj.AlternativeText) for obj in doc.InlineShapes]
                equations=[(eq.Range.Start,eq.Range.Text) for eq in doc.OMaths]
                objects=sorted(pictures+equations)
                assert len(objects)==2,(pictures,equations)
                assert len(pictures)==sum(x.startswith(r"\boxed") for x in [left,right])
                for (_,actual),expected in zip(objects,[left,right]):
                    if expected.startswith(r"\boxed"):
                        assert actual.startswith("owb:math:")
                        if len(expected)>120:
                            from urllib.parse import unquote
                            from xml.etree.ElementTree import fromstring
                            assert actual.endswith("…")
                            key=actual.split(":",2)[2].split(" ")[0]
                            parts=doc.CustomXMLParts.SelectByNamespace("urn:obsidian-in-word:sidecar:v1")
                            entries=json.loads(unquote(fromstring(parts.Item(1).XML).text))
                            assert entries[key]["latex"]==expected and "png" not in entries[key]
                        else:
                            assert actual.endswith(" "+expected),actual
                    elif expected.startswith(r"\frac"):
                        assert "<m:f>" in doc.OMaths(1).Range.WordOpenXML
                    else:
                        import unicodedata
                        assert unicodedata.normalize("NFKC",actual)==expected,ascii(actual)
                assert doc.Range(0,objects[0][0]).Text=="Start ", (objects[0][0],doc.Content.End,doc.OMaths.Count,doc.InlineShapes.Count)
                first_end=doc.OMaths(1).Range.End if not left.startswith("\\") else doc.InlineShapes(1).Range.End
                assert doc.Range(first_end,objects[1][0]).Text==" "+mid+" ",ascii(doc.Content.Text)
                assert doc.Content.Text.rstrip("\r").endswith(" end"),ascii(doc.Content.Text)
                return pictures
            def markdown(left,right,mid):
                return "Start $"+left+"$ "+mid+" $"+right+"$ end"
            def select():
                doc.Paragraphs(1).Range.Select()
            pane("Long input ready","-Open","-LongInput")
            if os.getenv("OIW_EDIT_DUPLICATES"):
                verify("y","y","middle")
                select()
                pane("Start $y$","-Equation")
                verify("z","y","middle")
                assert "Word 개체" not in doc.Content.Text
                assert doc.Undo()
                verify("y","y","middle")
                assert doc.Redo()
                verify("z","y","middle")
                print("PASS: edit one repeated equation without exposing internal labels")
                raise SystemExit(0)
            state=("y",r"\boxed{a}","middle")
            for flag,after in [
                ("-Mixed",("y",r"\boxed{a}","edited")),
                ("-Equation",("z",r"\boxed{a}","edited")),
                ("-EditText",("z",r"\boxed{b}","edited")),
                ("-Blocks",(r"\boxed{c}",r"\boxed{b}","edited")),
                ("-DeleteBlock",(r"\boxed{c}","w","edited")),
                ("-Equation",(long,r"\frac{a}{b}","edited"))]:
                print("Testing",flag,flush=True)
                old=verify(*state)
                select()
                pane(markdown(*state),flag)
                new=verify(*after)
                if state[1]==after[1] and old and len(new)==1:
                    assert old[0][1]==new[0][1]
                assert doc.Undo()
                verify(*state)
                assert doc.Redo()
                verify(*after)
                state=after
            # A second window must not discard the first pane or receive its changes.
            first=doc.ActiveWindow
            other=word.Documents.Add()
            try:
                other.Content.Text="Another document"
                subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                                str(other.ActiveWindow.Hwnd),"-Open","-OpenOnly"],check=True,timeout=45)
                first.Activate()
                pane(markdown(*state),"-Existing")
                verify(*state)
                assert other.Content.Text=="Another document\r"
            finally:
                other.Close(0)
            saved=fixture/"hybrid-edit.docx"
            doc.SaveAs2(str(saved),FileFormat=16,AddToRecentFiles=False)
            doc.Close(0)
            doc=word.Documents.Open(str(saved),AddToRecentFiles=False)
            verify(*state)
            pane("-Open","-OpenOnly")
            select()
            pane(markdown(*state),"-Raster")
            verify(long.replace("+a}","+b}"),state[1],state[2])
            assert doc.Undo()
            verify(*state)
            assert doc.Redo()
            verify(long.replace("+a}","+b}"),state[1],state[2])
            print("PASS: hybrid text, native and fallback edits, type switches, Undo/Redo, reopen")
            raise SystemExit(0)
        if "--mixed-math-font" in sys.argv:
            from urllib.parse import unquote
            from xml.etree.ElementTree import fromstring
            pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
            subprocess.run([*pane,"-Open","-OpenOnly"],check=True,timeout=45)
            doc.Content.Text="Before y after"
            doc.OMaths.Add(doc.Range(7,8))
            doc.Content.Font.Name="Cambria Math"
            doc.Content.Font.Size=17
            doc.Range(0,3).Font.Size=22
            doc.Range(0,3).Font.Color=255
            doc.Content.Select()
            assert doc.Content.Font.Size==9999999 and doc.Content.Font.Color==9999999
            before=doc.Content.Text
            subprocess.run([*pane,"$y$","-Raster"],check=True,timeout=60)
            assert doc.InlineShapes.Count==1 and doc.OMaths.Count==0
            parts=doc.CustomXMLParts.SelectByNamespace("urn:obsidian-in-word:sidecar:v1")
            entries=json.loads(unquote(fromstring(parts.Item(1).XML).text))
            entry=next(e for e in entries.values() if e.get("latex")=="x^2")
            assert entry["renderProfile"]=="pt=11;rgb=000000;native1=Cambria%20Math",entry.get("renderProfile")
            assert doc.Undo() and doc.Content.Text==before and doc.Redo()
            print("PASS: mixed size and color, retained document font, Undo/Redo")
            raise SystemExit(0)
        if "--alignment" in sys.argv:
            pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
            subprocess.run([*pane,"Long input ready","-Open","-LongInput"],check=True,timeout=90)
            def check_alignment():
                rows=[(p.Range.Text.rstrip("\r"),p.Alignment) for p in doc.Paragraphs if p.Range.Text!="\r"]
                print(mode,ascii(rows))
                assert [text for text,_ in rows[:1]]==["Intro\vBefore"]
                assert [rows[i][0] for i in (2,3,6)]==["After\vTail","Left","Right"]
                assert rows[7][0].startswith("Inline ") and rows[7][0].endswith(" end")
                assert doc.Range(6,12).Font.Bold==-1 and doc.Paragraphs(3).Range.Font.Bold==0
                assert all(rows[i][1]==0 for i in (0,2,3,6,7))
                if mode=="images":
                    assert doc.InlineShapes.Count==4 and all(rows[i][1]==1 for i in (1,4,5))
                else:
                    assert doc.OMaths.Count==4 and all(doc.OMaths(i).Type==0 for i in (1,2,3))
            check_alignment()
            assert doc.Undo() and doc.Content.Text=="\r" and doc.Redo()
            check_alignment()
            print("PASS: isolated display equations and unchanged adjacent text",mode)
            raise SystemExit(0)
        if "--styles" in sys.argv:
            style=os.getenv("OIW_STYLE","dedicated")
            if style=="document":
                doc.Styles(-1).Font.Size=15
                doc.Styles(-1).Font.Name="Verdana"
                doc.Styles(-2).Font.Size=26
            pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
            subprocess.run([*pane,"Long input ready","-Open","-LongInput"],check=True,timeout=60)
            def locate_style(text):
                target=doc.Content.Duplicate
                assert target.Find.Execute(text,MatchWildcards=False)
                return target
            print(ascii(doc.Content.Text),locate_style("InlineCode").Font.Name,locate_style("BlockCode").Font.Name)
            assert locate_style("InlineCode").Font.Name=="Courier New"
            assert locate_style("BlockCode").Font.Name=="Courier New"
            assert locate_style("Text").Font.Name==("Verdana" if style=="document" else "Arial")
            if style=="document":
                assert locate_style("Text").Font.Size==15
                assert locate_style("TitleOne").Font.Size==26
                assert locate_style("TitleOne").Paragraphs(1).Style.NameLocal==doc.Styles(-2).NameLocal
                assert doc.Undo() and doc.Redo() and locate_style("Text").Font.Size==15
                print("PASS: Document Normal and Heading 1, code and Undo/Redo")
                raise SystemExit(0)
            assert "FirstLine\vSecondLine\rNextParagraph" in doc.Content.Text
            def verify_notes(d):
                base=float(os.getenv("OIW_SIZE","11"))
                sizes=[]
                for label in ("Text","TitleOne","TitleTwo","TitleThree","TitleFour","TitleFive","TitleSix","InlineCode","BlockCode","ParentOne"):
                    r=d.Content
                    assert r.Find.Execute(label)
                    if label.startswith("Title"):
                        assert r.ParagraphFormat.OutlineLevel==len(sizes)
                    sizes.append(r.Font.Size)
                if style=="dedicated":
                    for label,name in [("Text","Body"),("TitleOne","Heading 1"),("InlineCode","Code"),("BlockCode","Code Block"),("Confirmed","Callout")]:
                        r=d.Content
                        assert r.Find.Execute(label)
                        assert r.Style.NameLocal=="OIW "+name,(label,r.Style.NameLocal)
                print("Body, headings, code, list",sizes)
                assert sizes==[base+i for i in (0,9,6,4,2,1,0,0,0,0)]
                assert d.Footnotes.Count==1
                assert "Example note\vNext line\rAnother paragraph" in d.Footnotes(1).Range.Text,ascii(d.Footnotes(1).Range.Text)
                refs=[f for f in d.Fields if "NOTEREF" in f.Code.Text]
                assert len(refs)==2 and all(f.Result.Text=="1" for f in refs),ascii(d.Content.Text)
                assert "Next line" not in d.Content.Text and "NOTE" not in d.Content.Text
            verify_notes(doc)
            assert "Details" in doc.Content.Text and doc.Hyperlinks.Count==1
            assert doc.Hyperlinks(1).Address.replace("open/?","open?")=="obsidian://open?file=Lesson"
            for name,number,level in [("ParentOne","3.",1),("NestedOne","1.",2),("NestedTwo","2.",2),("ParentTwo","4.",1)]:
                fmt=locate_style(name).ListFormat
                assert (fmt.ListString,fmt.ListLevelNumber)==(number,level)
            assert "☐ Pending" in doc.Content.Text and "☑ Finished" in doc.Content.Text
            assert locate_style("Bright").Shading.BackgroundPatternColor==0x8ff8ff
            assert locate_style("Bold").Font.Bold==-1
            doc.Paragraphs(1).Range.Select()
            subprocess.run([*pane,"`InlineCode`"],check=True,timeout=30)
            locate_style("FirstLine").Paragraphs(1).Range.Select()
            subprocess.run([*pane,"SecondLine"],check=True,timeout=30)
            assert locate_style("Check").Font.Color!=locate_style("Warning").Font.Color
            assert "Confirmed" in doc.Content.Text and "Careful" in doc.Content.Text and "[!" not in doc.Content.Text
            assert doc.Undo() and doc.Content.Text=="\r"
            assert doc.Footnotes.Count==0 and doc.Redo()
            verify_notes(doc)
            saved=fixture/"notes.docx"
            doc.SaveAs2(str(saved),FileFormat=16,AddToRecentFiles=False)
            snapshot=fixture/"check-notes.docx"
            shutil.copyfile(saved,snapshot)
            reopened=word.Documents.Open(str(snapshot),ReadOnly=True,AddToRecentFiles=False)
            try:
                reopened.Fields.Update()
                verify_notes(reopened)
                if style=="dedicated":
                    reopened.Styles("OIW Body").Font.Size=18
                    for text in ("Text","InlineCode","BlockCode","ParentOne","Confirmed"):
                        r=reopened.Content
                        assert r.Find.Execute(text)
                        assert r.Font.Size==18,(text,r.Font.Size)
            finally: reopened.Close(0)
            print("PASS: line breaks, native footnotes, links, nested numbering, fonts and callouts")
            raise SystemExit(0)
        if "--actions" in sys.argv:
            import time
            pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
            subprocess.run([*pane,"Long input ready","-Open","-LongInput"],check=True,timeout=45)
            assert "ActionCheck" in doc.Content.Text and doc.Undo() and doc.Content.Text=="\r"
            for flag,count in [("-ApplyOnly",1),("-Revise",1),("-InsertOnly",2)]:
                expected="ActionCheck" if flag=="-ApplyOnly" else "RevisedCheck"
                subprocess.run([*pane,"선택한 본문을 적용했습니다.",flag,*(["-ApplyOnly"] if flag=="-Revise" else [])],check=True,timeout=30)
                for attempt in range(40):
                    if doc.Content.Text.count(expected)==count: break
                    time.sleep(.1)
                assert doc.Content.Text.count(expected)==count,repr(doc.Content.Text)
                if flag=="-ApplyOnly":
                    doc.Styles("OIW Body").Font.Size=17
                assert doc.Range(0,1).Font.Size==17
                if flag=="-InsertOnly":
                    second=doc.Content.Text.rindex(expected)
                    assert doc.Range(second,second+1).Font.Size==17
            assert doc.Undo() and doc.Content.Text.count(expected)==1
            import win32gui,win32con
            doc.Content.Text="External change"
            doc.Range(0,15).Select()
            for choice in (win32con.IDNO,win32con.IDYES):
                process=subprocess.Popen([*pane,"적용을 취소했습니다." if choice==win32con.IDNO else "선택한 본문을 적용했습니다.","-ApplyOnly"])
                for attempt in range(100):
                    dialog=win32gui.FindWindow("#32770","Obsidian in Word")
                    if dialog and win32process.GetWindowThreadProcessId(dialog)[1]==pid: break
                    time.sleep(.1)
                else: raise AssertionError("Overwrite dialog missing")
                win32gui.PostMessage(dialog,win32con.WM_COMMAND,choice,0)
                assert process.wait(timeout=20)==0
                assert ("External change" if choice==win32con.IDNO else "RevisedCheck") in doc.Content.Text
            print("PASS: Undo, reapply, edit again, insert, overwrite cancel and confirm")
            raise SystemExit(0)
        if "--notes" in sys.argv:
            pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
            subprocess.run([*pane,"Long input ready","-Open","-LongInput"],check=True,timeout=125)
            assert "OWBNATIVE" not in doc.Content.Text,ascii(doc.Content.Text)
            assert doc.InlineShapes.Count==2 and doc.Tables(1).Cell(2,1).Range.InlineShapes.Count==1
            assert doc.OMaths.Count==1 and doc.Range(0,5).Font.Underline
            assert doc.Range(6,10).Font.Color==0xdb5b24
            assert doc.Range(11,15).Shading.BackgroundPatternColor==0xffffb1
            assert "Mark\vTail" in doc.Content.Text
            assert abs(doc.InlineShapes(1).Width-60)<1 and abs(doc.InlineShapes(2).Width-30)<1
            assert doc.InlineShapes(1).Range.Paragraphs(1).Alignment==1
            assert doc.Paragraphs(3).Alignment==0 and "AfterPicture" in doc.Paragraphs(3).Range.Text
            doc.Paragraphs(1).Range.Select()
            for expected in ["<u>Under</u>",'color="#245BDB"', "background:#B1FFFF","Tail"]:
                subprocess.run([*pane,expected],check=True,timeout=30)
            doc.InlineShapes(1).Range.Select()
            subprocess.run([*pane,"![[sample.png|center|80]]"],check=True,timeout=30)
            assert doc.Undo() and doc.Content.Text=="\r"
            assert doc.Redo() and doc.InlineShapes.Count==2
            saved=fixture/"embedded.docx"
            doc.SaveAs2(str(saved),FileFormat=16)
            (images/"sample.png").unlink()
            snapshot=fixture/"check-embedded.docx"
            shutil.copyfile(saved,snapshot)
            reopened=word.Documents.Open(str(snapshot),ReadOnly=True,AddToRecentFiles=False)
            try:
                assert reopened.InlineShapes.Count==2 and reopened.Tables(1).Cell(2,1).Range.InlineShapes.Count==1
                assert reopened.InlineShapes(1).AlternativeText.endswith("![[sample.png|center|80]]")
            finally: reopened.Close(0)
            print("PASS: embedded table and centered images, dimensions, native math, note styles, Undo/Redo")
            raise SystemExit(0)
        if "--many-math" in sys.argv:
            import time
            fallbacks=(count+interval-1)//interval if interval else 0
            normal=doc.Styles(-1)
            if os.getenv("OIW_CUSTOM_NORMAL"):
                normal.Font.Size=15
                normal.Font.Spacing=-0.75
            def metrics(f):
                return f.Name,f.Size,f.Spacing,f.Scaling,f.Kerning
            expected=metrics(normal.Font)
            assert doc.Content.End==1 and not doc.Shapes.Count and not doc.Tables.Count
            started=time.monotonic()
            try:
                subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                                str(doc.ActiveWindow.Hwnd),"Long input ready","-Open","-LongInput"],check=True,timeout=260)
            except subprocess.CalledProcessError:
                print("Word body end, shapes, tables after interruption:",doc.Content.End,doc.Shapes.Count,doc.Tables.Count)
                raise
            print(mode,count,"seconds incl. pane",round(time.monotonic()-started,2))
            def verify(d):
                from hard_math import verify_math
                text=d.Content.Text
                print("counts",d.OMaths.Count,d.InlineShapes.Count,d.Paragraphs.Count)
                assert text.count("Line ")==count and "EndMarker" in text and "OWBNATIVE" not in text
                assert "\vNext +" in text,ascii(text[-180:])
                assert d.OMaths.Count==(0 if mode=="images" else count+4-fallbacks)
                assert d.InlineShapes.Count==(count+4 if mode=="images" else fallbacks)+(count+29)//30+1
                verify_math(d,count,mode,interval,bool(os.getenv("OIW_REPEAT")),bool(os.getenv("OIW_FILL_LIMIT")))
                assert d.Tables.Count==1 and "cell" in d.Tables(1).Cell(2,2).Range.Text
                assert d.Footnotes.Count==1 and "Details" in d.Footnotes(1).Range.Text
                assert "$" not in text and "![[" not in text
                assert d.InlineShapes(d.InlineShapes.Count-(count+29)//30).AlternativeText=="owb:attachment:![[sketch.excalidraw|90]]"
                assert d.InlineShapes(d.InlineShapes.Count).AlternativeText.endswith("![[sample.png|center|80]]")
                assert d.Paragraphs(2).Range.ParagraphFormat.Alignment!=1
                assert d.Paragraphs(count+(count+39)//40).Range.ParagraphFormat.Alignment!=1
                assert d.Paragraphs(count+(count+39)//40+1).Range.ParagraphFormat.Alignment==1
                assert d.Paragraphs(2).Range.ListFormat.ListType!=0
                assert d.Paragraphs(3).Range.ListFormat.ListType==0
                assert d.Paragraphs(2).Range.Words(3).Font.Bold
                if mode=="images":
                    if os.getenv("OIW_REPEAT"):
                        import re
                        ids=re.findall(r'<wp:docPr id="(\d+)"',d.Content.WordOpenXML)
                        assert len(set(ids))==len(ids)==d.InlineShapes.Count
                        assert d.InlineShapes(1).AlternativeText==d.InlineShapes(count).AlternativeText
                    assert d.InlineShapes(1).AlternativeText.startswith("owb:math:")
                    assert d.InlineShapes(1).AlternativeText==d.Tables(1).Cell(2,1).Range.InlineShapes(1).AlternativeText
                    assert d.CustomXMLParts.SelectByNamespace("urn:obsidian-in-word:sidecar:v1").Count==1
                assert metrics(d.Styles(-1).Font)==expected
                assert d.Paragraphs(1).Style.NameLocal=="OIW Heading 2"
                assert d.Paragraphs(1).Range.Characters(1).Font.Size==17
                for label in ("한글 문장 123 text","Callout","Line 1 "):
                    r=d.Content
                    assert r.Find.Execute(label)
                    assert r.Style.NameLocal==("OIW Callout" if label=="Callout" else "OIW Body"),(label,r.Style.NameLocal)
                    assert metrics(r.Font)==(expected[0],11,*expected[2:]),(label,metrics(r.Font),expected)
            verify(doc)
            assert doc.Undo() and doc.Content.Text=="\r",ascii(doc.Content.Text[:60])
            assert doc.Redo()
            verify(doc)
            saved=fixture/"many.docx"
            doc.SaveAs2(str(saved),FileFormat=16,AddToRecentFiles=False)
            doc.Close(0)
            doc=word.Documents.Open(str(saved),AddToRecentFiles=False)
            verify(doc)
            if mode=="images":
                doc.InlineShapes(1).Range.Select()
                subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                                str(doc.ActiveWindow.Hwnd),"$x_{0}^2$","-Open"],check=True,timeout=60)
            r=doc.Content
            assert r.Find.Execute("한글 문장 123 text")
            widths=[]
            for spacing in (0,-0.5,-1,-0.25):
                r.Font.Spacing=spacing
                doc.Repaginate()
                assert r.Font.Spacing==spacing
                widths.append(round(doc.Range(r.End,r.End).Information(5)-doc.Range(r.Start,r.Start).Information(5),2))
            print("Normal size/spacing/scaling/kerning",expected[1:],"widths",widths)
            assert widths[0]>widths[3]>widths[1]>widths[2]>0
            assert metrics(doc.Styles(-1).Font)==expected
            print("PASS: many equations, lists, Undo, Redo, reopen")
            raise SystemExit(0)
        if "--long" in sys.argv:
            pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
            assert doc.Content.End==1 and not doc.Shapes.Count and not doc.Tables.Count
            subprocess.run([*pane,"Limit input ready","-Open","-LongInput"],check=True,timeout=60)
            assert doc.Content.Text=="\r"
            subprocess.run([*pane,"Long input ready","-LongInput"],check=True,timeout=130)
            text=doc.Content.Text
            assert "Start" in text and "EndMarker" in text and "# literal $z$" in text
            start="# Start\n\n$x^2$\n\n| A | B |\n| --- | --- |\n| 1 | 2 |\n\n~~~txt\n# literal $z$\n~~~\n\n"
            end="\n\n# Last\n\n$y^2$\n\nEndMarker"
            expected=(("## Section\n\n"+"한글 word "*120+"end\n\n")*210)[:200000-len(start)-len(end)]
            def verify_long(document):
                content=document.Content.Text
                assert content==text and document.Tables.Count==1 and document.OMaths.Count==2
                assert document.Tables(1).Cell(2,2).Range.Text.rstrip("\r\x07")=="2"
                from xml.etree import ElementTree as ET
                xml=ET.fromstring(document.Content.WordOpenXML).find(".//{*}body")
                powers=[(eq.findtext(".//{*}e//{*}t"),eq.findtext(".//{*}sup//{*}t"))
                        for eq in xml.findall(".//{*}oMath")]
                assert powers==[("x","2"),("y","2")],powers
                body=content[content.index("Section"):content.rindex("Last")]
                wanted=expected.replace("## ","").replace("\n\n","\r").strip()
                actual=body.strip()
                if actual!=wanted:
                    i=next((n for n,(a,b) in enumerate(zip(actual,wanted)) if a!=b),min(len(actual),len(wanted)))
                    raise AssertionError((i,len(actual),len(wanted),ascii(actual[i:i+32]),ascii(wanted[i:i+32])))
            verify_long(doc)
            assert doc.Undo() and doc.Content.Text=="\r"
            assert doc.Redo() and doc.Content.Text==text
            saved=fixture/"long.docx"
            doc.SaveAs2(str(saved), FileFormat=16, AddToRecentFiles=False)
            doc.Close(0)
            doc=word.Documents.Open(str(saved), ReadOnly=True, AddToRecentFiles=False)
            verify_long(doc)
            print("PASS: 200001 refused, 200000 Markdown to blank Word, headings, code, table, math, Undo/Redo and reopen")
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
