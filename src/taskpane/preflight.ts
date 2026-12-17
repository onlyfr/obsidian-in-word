import {noteBlockCounts} from "../convert/obsidian";
import {EditorView} from "@codemirror/view";
import {checkNote,reviewIssues,type IssueKind} from "../body/preflight";

const labels:Record<IssueKind,[string,string]>={
  missing:["이미지를 찾을 수 없음","Image unavailable"],
  math:["닫히지 않은 수식 확인","Check math delimiters"],
  embed:["지원하지 않는 첨부 형식 또는 옵션","Unsupported embed or option"],
  reference:["각주 정의 없음","Missing footnote definition"],
  diagram:["코드로 표시되는 블록","Block will appear as code"],
};

export function prepareReview(source:string,view:EditorView) {
  const note=checkNote(source);
  const doc=view.state.doc;
  return {
    files:note.files,
    scan:note.scan,
    async show(missing:string[]) {
      const issues=reviewIssues(note,missing);
      if(!issues.length) return true;
      const en=document.documentElement.lang==="en";
      const dialog=document.createElement("dialog");
      dialog.id="note-review";
      dialog.setAttribute("aria-labelledby","review-title");
      const title=document.createElement("h2");
      title.id="review-title";
      title.textContent=en?"Before applying":"적용 전 확인";
      const {paragraphs,tables}=noteBlockCounts(source.slice(note.scan.offset));
      const summary=document.createElement("p");
      summary.textContent=en ? `${issues.length} warnings · ${paragraphs} paragraphs · ${tables} tables · ${note.equations} equations · ${note.images.length} images`
        : `경고 ${issues.length}건 · 원문 문단 ${paragraphs}개 · 표 ${tables}개 · 수식 ${note.equations}개 · 이미지 ${note.images.length}개`;
      const help=document.createElement("p");
      help.textContent=en?"Choose a warning to edit the source. Unconverted items may appear as text."
        :"경고를 누르면 원문으로 이동합니다. 변환하지 못한 항목은 글자로 남을 수 있습니다.";
      const list=document.createElement("div");
      list.className="review-list";
      const button=(text:string,run:()=>void)=>{
        const b=document.createElement("button");
        b.type="button";b.textContent=text;b.onclick=run;
        return b;
      };
      let jump:typeof issues[number]|undefined;
      let count=0;
      const more=button(en?"Show more":"더 보기",()=>{
        more.remove();
        for(const issue of issues.slice(count,count+40)) {
          const line=doc.lineAt(issue.from).number;
          const label=labels[issue.kind][en?1:0];
          const row=button((en?"Line "+line:line+"행")+" · "+label,()=>{
            jump=issue;
            dialog.close();
          });
          const excerpt=document.createElement("small");
          excerpt.textContent=source.slice(issue.from,Math.min(doc.line(line).to,issue.from+64));
          row.append(excerpt);
          list.append(row);
          count++;
        }
        if(count<issues.length) list.append(more);
      });
      more.click();
      const actions=document.createElement("footer");
      actions.append(button(en?"Cancel":"취소",()=>dialog.close()),button(en?"Apply anyway":"그대로 적용",()=>dialog.close("apply")));
      dialog.append(title,summary,help,list,actions);
      document.body.append(dialog);
      try {
        dialog.showModal();
        await new Promise<void>(resolve=>dialog.addEventListener("close",()=>resolve(),{once:true}));
        if(view.state.doc!==doc) return false;
        if(jump) {
          view.dispatch({selection:{anchor:jump.from,head:jump.to},effects:EditorView.scrollIntoView(jump.from,{y:"center"})});
          view.focus();
        }
        return dialog.returnValue==="apply";
      } finally {dialog.remove();}
    }
  };
}
