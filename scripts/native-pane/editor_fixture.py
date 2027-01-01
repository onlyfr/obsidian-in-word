"""Prepare the disposable editor bundle and per-scenario input data."""
from __future__ import annotations

import json
import os
import shutil
import tempfile
from dataclasses import dataclass
from pathlib import Path


@dataclass
class Fixture:
    folder: Path
    dll: Path
    mode: str = "hybrid"
    count: int = 0
    interval: int = 0
    images: Path | None = None
    sample: Path | None = None
    note: dict | None = None


def prepare_editor(cleanup, repo, dll, options):
    fixture = Path(cleanup.enter_context(tempfile.TemporaryDirectory()))
    package = fixture / "addin"
    shutil.copytree(dll.parent,package)
    dll = package / dll.name
    editor = package / "editor"
    data = Fixture(fixture,dll)
    if options.drafts or options.plugins:
        from plugin_fixture import prepare_plugins
        prepare_plugins(repo,editor,options.drafts)
        return data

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
        if(label!=='문단 삭제' && old.includes("Bullet alpha") && (!old.includes("- Bullet alpha") || !old.includes("1. Number first") ||
            !old.includes("2. Number second") || !old.includes("Hidden start Hidden middle Hidden end"))) return;
        if(old.includes("Level two") && (!old.includes("    4.1. Level two") || !old.includes("- [ ] Pending") || !old.includes("- [x] Complete"))) return;
        const text=old.includes("Level two") ? old.replace("Level two","Edited two").replace("[ ] Pending","[x] Pending").replace("[x] Complete","[ ] Complete").replace("Tail","New paragraph\\n\\nTail") : label!=='문단 삭제' && old.includes("Bullet alpha") ? old.replace("Bullet alpha","Bullet changed").replace("Number second","Number edited").replace("First edit","First edit\\n\\nAdded before").replace("Between\\n\\n","") : old.startsWith("한글") ? old.replace("끝","수정") : old==='Cancel fixture'?String.raw`Before $\\cancel{x}+\\bcancel{y}+\\xcancel{z}$ after`:label==='문단 삭제'?old.replace('Remove me\\n\\n',''):label==='부분 수정'?old.replace('Before','Local'):label==='보존 편집' && old.startsWith('Keep style')?old.replace('Keep style','Keep style\\n\\nNew line'):label==='보존 편집' && old.includes('Last edit')?old.replace('First edit','Changed first').replace('Last edit','Changed last'):label==='보존 편집'?old.replace('Before','Added\\n\\nRevised'):(label==='수식 수정'||label==='그림 출력')?old.replace('$y$','$x^2$'):label==='본문 수정' && old==='Fence fixture'?['~~~~tex','$first$','~~~','$literal$','~~~~','','$x$'].join('\\n'):label==='본문 수정' && old.includes('Roundtrip')?old.replace('Roundtrip','Edited'):label==='본문 수정'?'**revised**':label==='혼합 수정'?(old.endsWith(' changed')?old:old+' changed'):
          old.replace('[1행 3열] Plain','[1행 3열] Revised').replace('[3행 3열] Plain','[3행 3열] Changed').replace('Alpha','**Bold** _Italic_ ~~Strike~~ `Code` [Link](https://example.com)').replace(/(\\| )(_Italic_|\\*Italic\\*|Original)( \\|)/,'$1Updated$3');
        if(old.startsWith("한글") && v.state.selection.main.head!==7) throw Error("caret read");
        v.dispatch({changes:{from:0,to:v.state.doc.length,insert:text},selection:old.startsWith("한글")?{anchor:8}:undefined,userEvent:'input.type'});
      };
    }""",encoding="utf-8")
    if options.edit_session:
        from edit_session import prepare
        prepare(editor)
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
          const source="Test $x\\not\\in A$ and $\\mathcal{L}_i$ and $\\lvert y\\rvert$ and $_nC_r$ and $\\ulcorner P\\urcorner\\vdash Q$ and $A\\models B$ and $A\\subsetneq B\\sqcup C$ and $x\\not\\to y\\not\\Rightarrow z$ and $a\\stackrel{!}{=}b$ end";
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
            const filter=dialog.querySelector("select");
            if(!filter || filter.options.length!==5) { dialog.close();clearInterval(timer);return; }
            filter.value="reference";
            filter.dispatchEvent(new Event("change"));
            const row=dialog.querySelector(".review-list button");
            if(!row.textContent.includes("5행")) { dialog.close();clearInterval(timer);return; }
            row.click();
            // Hidden WebView2 throttles timers. Wait for both the jump and the host response.
            const checked=setInterval(()=>{
              if(status.textContent!=="적용을 취소했습니다.") return;
              clearInterval(checked);
              const sel=view.state.selection.main;
              status.textContent=view.state.sliceDoc(sel.from,sel.to)==="[^lost]"
                ? "Review jump passed" : "시험 mismatch: review selection";
            },100);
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
        data.mode=mode="images" if options.images else "hybrid"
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
        data.mode=mode="images" if options.images else "hybrid"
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
    if options.actions or options.reapply:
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
        data.note=note
        images=note["folder"]
    if options.notes or options.note_formats or options.many_math or options.vault:
        if not options.vault:
            images=fixture/"images"
            images.mkdir()
            shutil.copyfile(repo/"scripts/native-pane/fixtures/icon32.png",images/"sample.png")
            shutil.copyfile(images/"sample.png",images/"sketch.excalidraw.png")
        data.images=images
        config=Path(os.environ["LOCALAPPDATA"])/"ObsidianInWord"/"attachments.txt"
        config.parent.mkdir(exist_ok=True)
        if config.exists(): cleanup.callback(config.write_bytes,config.read_bytes())
        else: cleanup.callback(config.unlink,missing_ok=True)
        config.write_text(str(images),encoding="utf8")
    if options.notes:
        (editor/"fixture-edit.mjs").write_text(r"""
        const view=document.querySelector('.cm-content').cmTile.root.view;
        const source='<u>Under</u> <font color="#245bdb">Blue</font> <mark style="background:#b1ffff">Mark</mark><br>Tail\n\n![[sample.png|2024 회로도|center|80]]\nAfterPicture\n\n| A | B |\n| --- | --- |\n| ![[sample.png\\|1번 그림 $x$\\|40]] | ok |\n\nMath $x^2$ end';
        view.dispatch({changes:{from:0,insert:source}});
        document.getElementById('status').textContent='Long input ready';
        """,encoding="utf8")
    if options.many_math:
        data.count=count=int(os.getenv("OIW_COUNT","400"))
        data.interval=interval=int(os.getenv("OIW_FALLBACK_INTERVAL","0"))
        data.mode=mode=os.getenv("OIW_MODE","hybrid")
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
    if options.restore_rollback and not options.hidden:
        from restore import build_rollback_fixture
        build_rollback_fixture(repo,fixture,dll)
    if options.deep_public:
        from deep_public import prepare
        prepare(options.deep_public,fixture,editor)
    if options.public:
        from public_docs import prepare
        data.sample = prepare(Path(options.public), fixture, editor)
    return data
