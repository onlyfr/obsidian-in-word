import {whenClosed} from "./settings-dialog";
import {ui,formatMessage,type MessageKey} from "./interface";
import {noteBlockCounts} from "../convert/obsidian";
import {EditorView} from "@codemirror/view";
import {checkNote,reviewIssues,type Issue,type IssueKind} from "../body/preflight";

const labels:Record<IssueKind,MessageKey>={
  overflow:"표 머리글보다 셀이 많습니다. 열 수와 구분자를 확인하세요.",
  lost:"변환 중 개체가 사라집니다. 원문을 확인하세요.",
  missing:"이미지를 찾을 수 없음",
  alt:"그림 설명의 수식은 TeX 원문으로 유지",
  literal:"변환할 수 없어 LaTeX 원문으로 유지할 수식",
  math:"닫히지 않은 수식 확인",
  embed:"지원하지 않는 첨부 형식 또는 옵션",
  reference:"각주 정의 없음",
  diagram:"코드로 표시되는 블록",
};

type Report={nativeCount:number;imageCount:number;attachments:number;missing:number;seconds:string};
export function prepareReview(source:string,view:EditorView,removed:{at:number;length:number}[]=[],wordEquations=false) {
  const note=checkNote(source,wordEquations);
  const doc=view.state.doc;
  // Label positions are in editor coordinates. At a shared boundary the
  // label belongs before the next issue, never after the preceding one.
  let delta=0;
  const gaps=removed.map(({at,length})=>{
    const pos=at-delta;
    delta+=length;
    return {pos,delta};
  });
  function editorOffset(pos:number,start:boolean) {
    let lo=0,hi=gaps.length;
    while(lo<hi) {
      const mid=(lo+hi)>>>1;
      if(gaps[mid].pos<pos || (start && gaps[mid].pos===pos)) lo=mid+1;
      else hi=mid;
    }
    return pos+(lo ? gaps[lo-1].delta : 0);
  }
  let counts:ReturnType<typeof noteBlockCounts>|undefined;
  return {
    files:note.files,
    scan:note.scan,
    async show(missing:string[],warnings:Issue[]=[],report?:Report) {
      const issues=reviewIssues(note,missing).concat(warnings).sort((a,b)=>a.from-b.from);
      if(!issues.length && !report) return true;
      const dialog=document.createElement("dialog");
      dialog.id="note-review";
      dialog.setAttribute("aria-labelledby","review-title");
      const title=document.createElement("h2");
      title.id="review-title";
      title.textContent=ui(report?"변환 결과":"적용 전 확인");
      const {paragraphs,tables}=counts??=noteBlockCounts(source.slice(note.scan.offset));
      const summary=document.createElement("p");
      summary.textContent=formatMessage("경고 {0}건 · 원문 문단 {1}개 · 표 {2}개 · 수식 {3}개 · 이미지 {4}개",
        issues.length,paragraphs,tables,note.equations,note.images.length);
      if(report) {
        summary.textContent=formatMessage("원문 문단 {0}개 · 표 {1}개 · 첨부 그림 {2}개 · {3}초",
          paragraphs,tables,Math.max(0,report.attachments-report.missing),report.seconds);
        const details=document.createElement("strong");
        details.textContent=formatMessage("Word 수식 {0}개 · 그림 수식 {1}개 · TeX 유지 {2}개",
          report.nativeCount,report.imageCount,warnings.length);
        summary.append(document.createElement("br"),details);
        if(report.missing) summary.append(document.createElement("br"),formatMessage("첨부 그림 {0}개는 원문으로 유지했습니다.",report.missing));
      }
      const help=document.createElement("p");
      help.textContent=note.scan.blocked ? ui("내용이 누락될 수 있어 적용을 중단했습니다.") : ui("경고를 누르면 원문으로 이동합니다. 변환하지 못한 항목은 글자로 남을 수 있습니다.");
      const list=document.createElement("div");
      list.className="review-list";
      const button=(text:string,run:()=>void)=>{
        const b=document.createElement("button");
        b.type="button";b.textContent=text;b.onclick=run;
        return b;
      };
      let jump:typeof issues[number]|undefined;
      let visible=issues;
      let count=0;
      const issueLabel=(kind:IssueKind)=>ui(report && kind==="missing" ? "그림 삽입 실패" : labels[kind]);
      const more=button(ui("더 보기"),()=>{
        more.remove();
        for(const issue of visible.slice(count,count+40)) {
          const from=editorOffset(issue.from,true),to=editorOffset(issue.to,false);
          const line=doc.lineAt(from).number;
          const label=issueLabel(issue.kind);
          const row=button(formatMessage("{0}행",line)+" · "+label,()=>{
            jump={...issue,from,to};
            dialog.close();
          });
          const excerpt=document.createElement("small");
          excerpt.textContent=doc.sliceString(from,Math.min(doc.line(line).to,from+64));
          row.append(excerpt);
          list.append(row);
          count++;
        }
        if(count<visible.length) list.append(more);
      });
      more.click();
      const actions=document.createElement("footer");
      if(report || note.scan.blocked) actions.append(button(ui("닫기"),()=>dialog.close()));
      else actions.append(button(ui("취소"),()=>dialog.close()),button(ui("그대로 적용"),()=>dialog.close("apply")));
      dialog.append(title,summary);
      if(issues.length) dialog.append(help);
      const countsByKind=new Map<IssueKind,number>();
      for(const {kind} of issues) countsByKind.set(kind,(countsByKind.get(kind)??0)+1);
      if(countsByKind.size>1) {
        const filter=document.createElement("select");
        filter.setAttribute("aria-label",ui("경고 유형"));
        filter.add(new Option(ui("모든 경고")+" ("+issues.length+")",""));
        for(const [kind,total] of countsByKind)
          filter.add(new Option(issueLabel(kind)+" ("+total+")",kind));
        filter.onchange=()=>{
          visible=filter.value ? issues.filter(issue=>issue.kind===filter.value) : issues;
          list.replaceChildren();
          count=0;
          more.click();
          list.scrollTop=0;
        };
        dialog.append(filter);
      }
      if(issues.length) dialog.append(list);
      dialog.append(actions);
      document.body.append(dialog);
      try {
        dialog.showModal();
        await new Promise<void>(resolve=>whenClosed(dialog,resolve));
        if(view.state.doc!==doc) return false;
        if(jump) {
          view.dispatch({selection:{anchor:jump.from,head:jump.to},effects:EditorView.scrollIntoView(jump.from,{y:"center"})});
          view.focus();
        }
        return !note.scan.blocked && dialog.returnValue==="apply";
      } finally {dialog.remove();}
    }
  };
}
