export function frontMatterLength(source:string) {
  // Require a metadata key so a pair of horizontal rules cannot hide ordinary prose.
  const front=source.startsWith("---") || source.startsWith("\uFEFF---") ? /^\uFEFF?---[ \t]*\n([\s\S]*?)^(?:---|\.\.\.)[ \t]*(?:\n|$)/m.exec(source) : null;
  if (front?.index===0) {
    const rows=front[1].split("\n").filter(line=>line.trim() && !line.trimStart().startsWith("#"));
    const key=/^[^\s:#][^:\n]*:(?:\s|$)/;
    if (rows.length && key.test(rows[0]) && rows.every(line=>key.test(line) || /^(?:\s|- )/.test(line)))
      return front[0].length;
  }
  return 0;
}

export function parseAttachment(value:string) {
  const [name,...parts]=value.replace(/\\\|/g,"|").split("|");
  const args=parts.map(part=>part.trim());
  // Obsidian Excalidraw can export a PNG alongside the drawing. Keep the
  // original embed in the Word alt text for a lossless read back.
  const file=/\.excalidraw(?:\.md)?$/i.test(name) ? name.replace(/\.md$/i,"")+".png" : name;
  if (!/\.(png|jpe?g|gif|bmp|tiff?)$/i.test(file)) return null;
  const dimensions=/^\d{1,5}(?:x\d{1,5})?$/;
  const alignment=/^(left|center|right)$/i;
  // Vaults may use an alias before the final size. Keep it in the original
  // embed, never in the file path. Reject malformed numeric options.
  if (args.length && !alignment.test(args[0]) && !/^[\dx]+$/i.test(args[0])) args.shift();
  if (args.length>2 || args.some(a=>!alignment.test(a) && !dimensions.test(a))) return null;
  if (args.length===2 && alignment.test(args[0])===alignment.test(args[1])) return null;
  const align=args.find(a=>alignment.test(a))?.toLowerCase() ?? "";
  const size=args.find(a=>dimensions.test(a))?.split("x").map(Number);
  return {file,align,size};
}
