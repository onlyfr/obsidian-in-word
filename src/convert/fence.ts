/** A closing fence must match the opener and have no trailing info string. */
export function nextFence(line:string, open:string|null):string|null {
  const match=/^ {0,3}(`{3,}|~{3,})(.*)\r?$/.exec(line);
  if (!match) return open;
  const [,mark,tail]=match;
  if (open) return mark[0]===open[0] && mark.length>=open.length && /^[ \t]*$/.test(tail) ? null : open;
  return mark[0]==="`" && tail.includes("`") ? null : mark;
}
