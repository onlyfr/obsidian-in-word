from pathlib import Path
import subprocess


def build_rollback_fixture(repo, fixture, dll):
    import shutil

    output = fixture / "rollback"
    subprocess.run(
        [
            "dotnet",
            "build",
            str(repo / "native/word-addin/NativePane.csproj"),
            "-c",
            "Release",
            "-p:DefineConstants=TEST_RESTORE_ROLLBACK",
            "-o",
            str(output),
            "-v:q",
        ],
        check=True,
    )
    shutil.copyfile(output / dll.name, dll)


def run_restore(word, doc, fixture, sections, rollback):
    sections = sections or rollback
    from xml.etree import ElementTree as ET

    pane = [
        "powershell.exe",
        "-NoProfile",
        "-File",
        str(Path(__file__).with_name("open.ps1")),
        str(doc.ActiveWindow.Hwnd),
    ]

    def click(*args):
        subprocess.run([*pane, *args], check=True, timeout=50)

    doc.Content.Text = "One\rTwo\rThree\rFour\rFive\rSix\r"
    doc.Range(0, 3).Font.Bold = -1
    eq = doc.OMaths.Add(doc.Range(4, 7))
    eq.OMaths(1).BuildUp()
    doc.Tables.Add(doc.Paragraphs(4).Range, 2, 2).Cell(1, 1).Range.Text = "Cell"
    doc.Paragraphs(1).Range.ListFormat.ApplyBulletDefault()
    if sections:
        # Word positions also count table markers. Locate the paragraph via COM.
        at = next(p.Range.Start for p in doc.Paragraphs if p.Range.Text.startswith("Five"))
        doc.Sections.Add(doc.Range(at, at), 0)
        for i, section in enumerate(doc.Sections, 1):
            section.PageSetup.LeftMargin = 42 + 18 * i
            section.PageSetup.RightMargin = 80 - 12 * i
            section.PageSetup.TextColumns.SetCount(3 - i)
        assert doc.Sections.Count == 2
    click("-Open", "-OpenOnly")

    def fingerprint():
        body = ET.fromstring(doc.Content.WordOpenXML).find(".//{*}body")
        layout = (
            [
                (
                    sec.PageSetup.LeftMargin,
                    sec.PageSetup.RightMargin,
                    sec.PageSetup.TextColumns.Count,
                    sec.Range.Start,
                    sec.Range.End,
                )
                for sec in doc.Sections
            ]
            if sections
            else []
        )
        return (
            doc.Content.Text,
            doc.Tables.Count,
            doc.OMaths.Count,
            doc.Paragraphs.Count,
            [p.Range.ListFormat.ListString for p in doc.Paragraphs],
            [e.text for e in body.iter() if e.tag.endswith("}t")],
            [
                e.tag
                for e in body.iter()
                if e.tag.split("}")[-1]
                in ("p", "tbl", "tc", "tr", "oMath", "b", "i", "br", "tab", "numPr")
            ],
            layout,
        )

    before = fingerprint()
    print("original tables, equations, paragraphs", before[1:4])
    doc.Content.Select()
    click("불러오기 완료")
    doc.Content.Delete()
    assert doc.Content.End == 1
    if rollback:
        click("적용 요청이 현재 선택과 일치하지 않습니다.", "-ApplyOnly")
        assert doc.Content.End == 1 and doc.Sections.Count == 1
        assert doc.Undo() and fingerprint() == before
        print("PASS: failed restore rolled back, previous Undo restores deleted document")
        return
    click("불러온 Word 원본을 복원했습니다.", "-ApplyOnly")
    after = fingerprint()
    print("restored", after[1:4], "matches", [a == b for a, b in zip(before, after)])
    assert before == after, (before[-1], after[-1])
    assert doc.Undo() and doc.Content.End == 1
    assert doc.Redo() and fingerprint() == before
    saved = fixture / "restored.docx"
    doc.SaveAs2(str(saved), FileFormat=16, AddToRecentFiles=False)
    doc.Close(0)
    doc = word.Documents.Open(str(saved), ReadOnly=True, AddToRecentFiles=False)
    assert fingerprint() == before
    print("PASS: restore full body after deletion, Undo, Redo and reopen")
