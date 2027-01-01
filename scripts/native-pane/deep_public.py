"""Mix three pinned public documents and alternate real pane and Word edits."""
import json
import base64
from hashlib import sha256
from posixpath import normpath
from pathlib import Path
from unicodedata import normalize
import xml.etree.ElementTree as ET

from public_docs import pane_actions, prepare as copy_public, snapshot


def prepare(paths, folder, editor):
    candidates = []
    for name, path in zip(("taylor", "guess", "game"), paths, strict=True):
        candidates.extend(copy_public(Path(path), folder, editor, name))
    script = Path(__file__).with_name("deep-public.mjs").read_text("utf8")
    (editor / "fixture-edit.mjs").write_text("const candidates = " + json.dumps(candidates) + ";\n" + script, "utf8")


def fingerprint(doc):
    result = snapshot(doc)
    package = ET.fromstring(doc.Content.WordOpenXML)
    body = package.find(".//{*}body")
    # Ignore run-format noise but retain every math operator, argument and property.
    math = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
    result["tree"] = [[(node.tag, node.text, sorted(node.attrib.items()))
                       for node in eq.iter() if node.tag.startswith(math)]
                      for eq in body.iter(math+"oMath")]
    result["geometry"] = [(s.PageSetup.LeftMargin, s.PageSetup.RightMargin,
                           s.PageSetup.PageWidth, s.PageSetup.PageHeight) for s in doc.Sections]
    # Word Range offsets include field instructions missing from Content.Text.
    # Compare the actual paragraph and ordered media instead of mixing offsets.
    pkg = "{http://schemas.microsoft.com/office/2006/xmlPackage}"
    rel = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    parts = {p.get(pkg+"name"):p for p in package.findall(pkg+"part")}
    links = {r.get("Id"):normpath("/word/"+r.get("Target"))
             for r in parts["/word/_rels/document.xml.rels"].findall(".//{*}Relationship")}
    media = {name:sha256(base64.b64decode(part.find(pkg+"binaryData").text)).digest()
             for name,part in parts.items() if name.startswith("/word/media/") and part.find(pkg+"binaryData") is not None}
    result["drawings"] = [(i, [(e.get("cx"),e.get("cy")) for e in drawing.findall(".//{*}extent")],
                           [media[links[b.get(rel+"embed")]] for b in drawing.findall(".//{*}blip") if b.get(rel+"embed")])
                          for i,para in enumerate(body.findall(".//{*}p"))
                          for drawing in para.findall(".//{*}drawing")]
    assert any(images for _,_,images in result["drawings"])
    return result


def verify(doc, expected, text, stage):
    actual = fingerprint(doc)
    mismatch = [k for k in expected if actual[k] != expected[k]]
    if doc.Content.Text != text:
        mismatch.append("text")
    assert not mismatch, (stage, mismatch)
    print("PASS", stage)


def find(doc, token):
    r = doc.Content
    assert r.Find.Execute(FindText=token, Forward=True, Wrap=0, MatchWildcards=False, MatchCase=True), token
    assert r.Text == token
    return r


def exercise(word, folder, hidden=False):
    if hidden:
        from hidden_pane import check_selection
        check_selection(word, folder)
    doc = word.Documents.Open(str(folder/"taylor.docx"), AddToRecentFiles=False, Visible=not hidden)
    if not hidden:
        doc.Activate()
    for name in ("guess", "game"):
        doc.Content.InsertAfter("\r")
        doc.Range(doc.Content.End-1, doc.Content.End-1).InsertFile(str(folder/(name+".docx")), Link=False)
    doc.Content.InsertAfter("\rProbeAnchor\rProbeMath y\rProbeTable\rProbeEnd")
    m = find(doc, "ProbeMath y")
    doc.OMaths.Add(doc.Range(m.End-1, m.End))
    t = find(doc, "ProbeTable")
    outer = doc.Tables.Add(doc.Range(t.Start, t.Start), 3, 3)
    outer.Cell(3, 1).Merge(outer.Cell(3, 2))
    outer.Cell(1, 1).Range.Text = "CellAlpha"
    pos = outer.Cell(2, 2).Range.Start
    nested = doc.Tables.Add(doc.Range(pos, pos), 2, 2)
    nested.Cell(1, 1).Range.Text = "InnerAlpha"
    pos = nested.Cell(2, 1).Range.Start
    doc.Range(pos, pos).Text = "a/b"
    doc.OMaths.Add(doc.Range(pos, pos+3)).OMaths(1).BuildUp()
    pos = nested.Cell(2, 2).Range.Start
    icon = Path(__file__).with_name("fixtures")/"icon32.png"
    doc.InlineShapes.AddPicture(str(icon), False, True, doc.Range(pos, pos))
    if hidden:
        from hidden_pane import actions
        click = actions(word, doc)
    else:
        click = pane_actions(doc)
    click("-Open", "-OpenOnly")
    doc.Content.Select()
    original = doc.Content.Text
    before = fingerprint(doc)
    print("Combined", len(original), {k:len(v) for k,v in before.items()})
    assert len(before["math"]) >= 210 and len(before["tables"]) >= 56 and before["charts"]
    click("시험 deep ready")
    click("선택한 본문을 적용했습니다.", "-ApplyOnly")
    edited = doc.Content.Text
    count = edited.count(" OIWedit")
    print("MD edits", count)
    assert count >= 20 and edited.replace(" OIWedit", "") == original
    verify(doc, before, edited, "apply")
    assert doc.Undo()
    verify(doc, before, original, "undo")
    assert doc.Redo()
    verify(doc, before, edited, "redo")

    find(doc, "ProbeAnchor OIWedit").Text = "ProbeAnchor OIWedit WordChanged"
    find(doc, "CellAlpha").Text = "CellBeta"
    find(doc, "InnerAlpha").Text = "InnerBeta"
    # A math italic letter occupies two UTF-16 units in Word. Replace the
    # entire probe paragraph content so no low surrogate survives the edit.
    paragraph = find(doc, "ProbeMath ").Paragraphs(1).Range
    assert paragraph.OMaths.Count == 1 and normalize("NFKC", paragraph.Text.rstrip()) == "ProbeMath y"
    doc.Range(paragraph.Start, paragraph.End-1).Text = "ProbeMath z"
    probe = find(doc, "ProbeMath z")
    doc.OMaths.Add(doc.Range(probe.End-1, probe.End))
    # The probe picture is the final drawing, located inside a nested table.
    picture = max(doc.InlineShapes, key=lambda item: item.Range.Start)
    assert picture.Range.Start > find(doc, "InnerBeta").End
    picture.Select()
    selected = word.Selection.InlineShapes
    assert selected.Count == 1
    print("Selected picture", selected(1).Width, selected(1).Range.Start)
    selected(1).Width = 19
    print("Changed width", selected(1).Width)
    assert abs(selected(1).Width-19) < 0.1
    doc.Range(0,0).Select()
    after = fingerprint(doc)
    changed = [(a,b) for a,b in zip(before["drawings"],after["drawings"],strict=True) if a != b]
    assert len(changed) == 1
    old,new = changed[0]
    assert old[0] == new[0] and old[2] == new[2] and int(new[1][0][0]) == 19*12700
    print("PASS Word edits", after["math"][-2:], picture.Width)
    final = doc.Content.Text
    final.encode("utf-16-le")
    assert normalize("NFKC",final) == normalize("NFKC",edited).replace(
        "ProbeAnchor OIWedit","ProbeAnchor OIWedit WordChanged").replace(
        "CellAlpha","CellBeta").replace("InnerAlpha","InnerBeta").replace("ProbeMath y","ProbeMath z")
    assert "InnerBeta" in after["cells"] and "CellBeta" in after["cells"]
    assert after["math"] == ["z" if i == len(before["math"])-2 else x for i,x in enumerate(before["math"])]
    assert after["pictures"] == before["pictures"] and after["charts"] == before["charts"]
    doc.Content.Select()
    click("시험 deep reread")
    doc.Content.Select()
    click("시험 deep stable")
    saved = folder/"combined.docx"
    doc.SaveAs2(str(saved), FileFormat=16, AddToRecentFiles=False)
    if hidden:
        click("close")
    doc.Close(0)
    reopened = word.Documents.Open(str(saved), ReadOnly=True, AddToRecentFiles=False, Visible=not hidden)
    result = fingerprint(reopened)
    reopened_text = reopened.Content.Text
    if final != reopened_text:
        from difflib import SequenceMatcher
        a,b = final.split("\r"), reopened_text.split("\r")
        print("reopen",len(final),len(reopened_text),[k for k in after if after[k] != result[k]])
        for tag,i,j,k,l in SequenceMatcher(None,a,b).get_opcodes():
            if tag != "equal":
                print(tag,i,j,k,l,ascii(a[i:j])[:250],ascii(b[k:l])[:250])
        raise AssertionError("Reopened body differs")
    assert result == after, [k for k in after if after[k] != result[k]]
    print("PASS Word edits, full MD reread twice and reopen")
