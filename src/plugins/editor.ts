import { EditorSelection } from "@codemirror/state";
import type { EditorView } from "@codemirror/view";

export interface EditorPosition {
  line: number;
  ch: number;
}

/** The subset of Obsidian's `Editor` API that plugins commonly use, backed by a CodeMirror 6 view. */
export class ObsidianEditor {
  constructor(public cm: EditorView) {}

  posToOffset(pos: EditorPosition): number {
    const doc = this.cm.state.doc;
    const line = doc.line(Math.min(Math.max(pos.line + 1, 1), doc.lines));
    return line.from + Math.max(0, Math.min(pos.ch, line.length));
  }
  offsetToPos(offset: number): EditorPosition {
    offset = Math.min(Math.max(offset, 0), this.cm.state.doc.length);
    const line = this.cm.state.doc.lineAt(offset);
    return { line: line.number - 1, ch: offset - line.from };
  }

  getDoc() {
    return this;
  }
  getValue() {
    return this.cm.state.doc.toString();
  }
  setValue(text: string) {
    this.cm.dispatch({ changes: { from: 0, to: this.cm.state.doc.length, insert: text } });
  }
  lineCount() {
    return this.cm.state.doc.lines;
  }
  lastLine() {
    return this.cm.state.doc.lines - 1;
  }
  getLine(n: number) {
    return this.cm.state.doc.line(n + 1).text;
  }
  setLine(n: number, text: string) {
    const line = this.cm.state.doc.line(n + 1);
    this.cm.dispatch({ changes: { from: line.from, to: line.to, insert: text } });
  }
  private bounds(start: EditorPosition, end: EditorPosition) {
    const a = this.posToOffset(start), b = this.posToOffset(end);
    return { from: Math.min(a,b), to: Math.max(a,b) };
  }
  getRange(from: EditorPosition, to: EditorPosition) {
    const range = this.bounds(from,to);
    return this.cm.state.doc.sliceString(range.from,range.to);
  }
  replaceRange(text: string, from: EditorPosition, to: EditorPosition = from) {
    this.cm.dispatch({ changes: { ...this.bounds(from,to), insert: text } });
  }
  transaction(spec: {
    changes?: {from:EditorPosition; to?:EditorPosition; text:string}[];
    selections?: {anchor:EditorPosition; head?:EditorPosition}[];
    selection?: {anchor:EditorPosition; head?:EditorPosition};
  }, origin?:string) {
    const changes=this.cm.state.changes((spec.changes ?? []).map(({from,to=from,text})=>({
      ...this.bounds(from,to),insert:text
    })));
    const ranges=spec.selections ?? (spec.selection ? [spec.selection] : []);
    // Plugins specify selections in the resulting document, including newly inserted lines.
    const doc=changes.apply(this.cm.state.doc);
    const offset=(pos:EditorPosition)=>{
      const line=doc.line(Math.max(1,Math.min(doc.lines,pos.line+1)));
      return line.from+Math.max(0,Math.min(line.length,pos.ch));
    };
    const selection=ranges.length ? EditorSelection.create(ranges.map(({anchor,head=anchor})=>
      EditorSelection.range(offset(anchor),offset(head)))) : undefined;
    this.cm.dispatch({changes,selection,userEvent:origin});
  }
  getSelections() {
    return this.cm.state.selection.ranges.map(range=>this.cm.state.sliceDoc(range.from,range.to));
  }
  getSelection() {
    const r = this.cm.state.selection.main;
    return this.cm.state.sliceDoc(r.from, r.to);
  }
  somethingSelected() {
    return this.cm.state.selection.ranges.some(range => !range.empty);
  }
  replaceSelection(text: string) {
    this.cm.dispatch(this.cm.state.replaceSelection(text));
  }
  replaceSelections(texts: readonly string[]) {
    const state = this.cm.state;
    if (texts.length !== state.selection.ranges.length) throw new RangeError("Expected one replacement per selection");
    let index = 0;
    this.cm.dispatch(state.changeByRange(({from,to}) => {
      const insert = state.toText(texts[index++]);
      return { changes: {from,to,insert}, range: EditorSelection.cursor(from + insert.length) };
    }));
  }
  getCursor(which: "from" | "to" | "head" | "anchor" = "head"): EditorPosition {
    const r = this.cm.state.selection.main;
    const off = which === "from" ? r.from : which === "to" ? r.to : which === "anchor" ? r.anchor : r.head;
    return this.offsetToPos(off);
  }
  setCursor(pos: EditorPosition | number, ch?: number) {
    const p = typeof pos === "number" ? { line: pos, ch: ch ?? 0 } : pos;
    this.cm.dispatch({ selection: EditorSelection.cursor(this.posToOffset(p)) });
  }
  setSelection(anchor: EditorPosition, head: EditorPosition = anchor) {
    this.cm.dispatch({ selection: EditorSelection.single(this.posToOffset(anchor), this.posToOffset(head)) });
  }
  setSelections(ranges: {anchor: EditorPosition; head?: EditorPosition}[], main = 0) {
    const selections = ranges.map(({anchor, head = anchor}) =>
      EditorSelection.range(this.posToOffset(anchor), this.posToOffset(head)));
    this.cm.dispatch({selection: EditorSelection.create(selections, main)});
  }
  listSelections() {
    return this.cm.state.selection.ranges.map((r) => ({ anchor: this.offsetToPos(r.anchor), head: this.offsetToPos(r.head) }));
  }
  hasFocus() {
    // Word may retain OS focus while its task pane routes an explicit editor command.
    return this.cm.contentDOM.contains(this.cm.root.activeElement);
  }
  focus() {
    this.cm.focus();
  }
  refresh() {
    this.cm.requestMeasure();
  }
}
