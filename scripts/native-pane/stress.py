"""Desktop Word stress case. Run via check.py --stress on a disposable registration."""
from hashlib import sha256
from pathlib import Path
import subprocess
from time import perf_counter
from xml.etree import ElementTree as ET


def snapshot(doc):
    package = ET.fromstring(doc.Content.WordOpenXML)
    body = package.find(".//{*}body")
    tags = {"tbl", "tr", "tc", "p", "oMath", "f", "sSup", "drawing", "br", "tab", "gridSpan", "b"}
    return {
        "text": sha256(doc.Content.Text.encode()).hexdigest(),
        "structure": [e.tag for e in body.iter() if e.tag.split("}")[-1] in tags],
        "cells": ["".join(t.text or "" for t in cell.findall(".//{*}t")) for cell in body.findall(".//{*}tc")],
        "math": ["".join(t.text or "" for t in eq.findall(".//{*}t")) for eq in body.findall(".//{*}oMath")],
        "images": sorted(sha256("".join(e.text.split()).encode()).hexdigest()
                         for e in package.findall(".//{*}binaryData")),
        "widths": [round(shape.Width, 1) for shape in doc.InlineShapes],
        "columns": [s.PageSetup.TextColumns.Count for s in doc.Sections],
        "layout": [(s.PageSetup.LeftMargin, s.PageSetup.SectionStart) for s in doc.Sections],
        "breaks": [dict(e.attrib) for e in body.findall(".//{*}br")],
        "shading": doc.Tables(1).Cell(2, 1).Shading.BackgroundPatternColor,
    }


def compare(doc, expected, step):
    actual = snapshot(doc)
    mismatch = [key for key in expected if actual[key] != expected[key]]
    for key in mismatch:
        if key != "structure":
            print(step, key, str(expected[key])[:180], str(actual[key])[:180])
    assert not mismatch, (step, mismatch)


def run_stress(word, doc, fixture, repo):
    pane = ["powershell.exe", "-NoProfile", "-File", str(Path(__file__).with_name("open.ps1")),
            str(doc.ActiveWindow.Hwnd)]

    def click(*args):
        start = perf_counter()
        subprocess.run([*pane, *args], check=True, timeout=60)
        print(args[0], round(perf_counter() - start, 2), "s including UI automation")

    def at(token):
        start = doc.Content.Text.index(token)
        return doc.Range(start, start)

    def equation(pos, text):
        doc.Range(pos, pos).Text = text
        doc.OMaths.Add(doc.Range(pos, pos + len(text))).OMaths(1).BuildUp()

    def picture(cell):
        pos = cell.Range.Start
        doc.InlineShapes.AddPicture(str(repo / "scripts/native-pane/fixtures/icon32.png"),
                                    False, True, doc.Range(pos, pos))

    doc.Content.Text = "Intro\rSolo \rColumns\rNextColumn\rOuter\rBetween\rSimple\rLongStart\rFinish"
    doc.Range(0, 5).Font.Bold = -1
    at("NextColumn").InsertBreak(8)  # wdColumnBreak
    doc.Sections.Add(at("Simple"), 0)
    doc.Sections.Add(at("Columns"), 0)
    for i, n in enumerate((1, 2, 3), 1):
        doc.Sections(i).PageSetup.TextColumns.SetCount(n)
        doc.Sections(i).PageSetup.LeftMargin = 50 + i * 10
    at("Finish").InsertBreak(7)  # wdPageBreak
    doc.Tables.Add(at("Simple"), 2, 2).Cell(1, 1).Range.Text = "Plain"
    outer = doc.Tables.Add(at("Outer"), 4, 3)
    outer.Cell(4, 1).Merge(outer.Cell(4, 2))
    outer.Cell(2, 1).Shading.BackgroundPatternColor = 0xCCEEDD
    outer.Cell(2, 1).Range.Text = "Styled"
    pos = outer.Cell(3, 2).Range.Start
    nested = doc.Tables.Add(doc.Range(pos, pos), 2, 2)
    nested.Cell(1, 1).Range.Text = "INNER"
    picture(nested.Cell(2, 2))
    picture(outer.Cell(1, 2))
    equation(nested.Cell(1, 2).Range.Start, "a/b")
    equation(outer.Cell(1, 1).Range.Start, "x^2")
    equation(at("Solo ").Start + 5, "y")
    click("-Open", "-OpenOnly")
    saved = fixture / "stress.docx"
    for cycle in (1, 2):
        if cycle == 2:
            doc.OMaths(1).Range.Delete()
            equation(at("Solo ").Start + 5, "z")
            outer = doc.Tables(1)
            outer.Cell(2, 1).Range.Text = "Updated"
            equation(outer.Cell(2, 2).Range.Start, "b/c")
            doc.InlineShapes(1).Width = 19
            doc.Tables(2).Rows.Add().Cells(2).Range.Text = "Added"
            long_text = "가나다 abc " * 3000 + "LongEnd"
            for i in range(8):
                doc.Paragraphs(doc.Paragraphs.Count - 1).Range.InsertBefore(f"Block{i}" + long_text + "\r")
            assert 192000 < doc.Content.End < 200000
        before = snapshot(doc)
        print("cycle", cycle, doc.Content.End, before["columns"], before["math"], before["cells"])
        assert len(before["breaks"]) >= 2 and len(before["cells"]) == 19 + (cycle - 1) * 2
        assert before["columns"] == [1, 2, 3] and len(before["widths"]) == 2 and before["images"]
        assert len(before["math"]) == cycle + 2 and "INNER" in before["cells"]
        if cycle == 2:
            assert {"Added", "Updated"} <= set(before["cells"])
        doc.Content.Select()
        click(f"시험 {cycle * 2 - 1} PASS")
        doc.Content.Delete()
        assert doc.Content.End == 1
        click("불러온 Word 원본을 복원했습니다.", "-ApplyOnly")
        compare(doc, before, "restore")
        assert doc.Undo() and doc.Content.End == 1
        assert doc.Redo()
        compare(doc, before, "redo")
        doc.Content.Select()
        click(f"시험 {cycle * 2} PASS")
    doc.SaveAs2(str(saved), FileFormat=16, AddToRecentFiles=False)
    doc.Close(0)
    reopened = word.Documents.Open(str(saved), ReadOnly=True, AddToRecentFiles=False)
    compare(reopened, before, "reopen")
    print("PASS: composite body, Word edits, repeated Markdown, restore, Undo/Redo and reopen")
