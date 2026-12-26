"""Exercise real Word, including PNG ink and the pre-apply warning on repeated failures."""

from pathlib import Path
from io import BytesIO
from zipfile import ZipFile
from xml.etree import ElementTree as ET
import json
import os
from uuid import uuid4
import subprocess
from PIL import Image

NATIVE = [
    r"|\psi\rangle",
    r"\langle\phi|\psi\rangle",
    r"U^\dagger U=I",
    r"A^\top",
    r"\lfloor x\rfloor",
    r"\bra{\phi}",
    r"\ket{\psi}",
    r"\Braket{\phi|H|\psi}",
    r"\Ket{\frac{a}{b}}",
    r"\comm{H}{\rho}",
    r"\Tr A",
    r"\tr B",
    r"\widehat{H}",
    r"\widetilde{\rho}",
    r"\Bigl[x\Bigr]",
    r"\big|x\big|",
    r"x=1\notag",
    r"y=2\nonumber",
    r"\lang x\rang",
    r"i\hbar\frac{\partial}{\partial t}|\psi(t)\rangle=\hat{H}|\psi(t)\rangle",
    r"\rho=\sum_i p_i|\psi_i\rangle\langle\psi_i|",
    r"\frac{\partial\langle H\rangle}{\partial\theta}=\frac{1}{2}\left[\langle H\rangle_{\theta+\pi/2}-\langle H\rangle_{\theta-\pi/2}\right]",
    r"k(x,x')=|\langle\phi(x')|\phi(x)\rangle|^2",
]
TAGS = [r"x=1\tag{1}", r"\begin{align}a&=b\tag{1}\\c&=d\tag{22}\end{align}"]
BAD = [r"$\unknownOiw{a_b}$", r"$\phantom{x}$"]
COUNT = 12


def prepare(editor, images):
    lines = ["---", "key: value", "---", "%%ignored%%", "Start", BAD[0]]
    for i in range(COUNT):
        lines.append(f"Row {i} " + " and ".join("$" + s + "$" for s in NATIVE[:19]))
        lines.extend("$$" + s + "$$" for s in NATIVE[19:] + TAGS)
        lines.append("Keep " + BAD[1] + " end")
    lines += ["| A | B |", "| --- | --- |", "| ok | " + BAD[0] + " |", "EndMarker"]
    script = Path(__file__).with_name("quantum.mjs").read_text("utf8")
    config = json.dumps(
        dict(
            key="oiw-test-" + uuid4().hex,
            source="\n".join(lines),
            images=images,
            document=os.getenv("OIW_QUANTUM_FONT") == "document",
            warnings=COUNT + 2,
        )
    )
    (editor / "fixture-edit.mjs").write_text("const test=" + config + ";\n" + script, "utf8")


def exercise(word, doc, fixture, images):
    def pane(*args):
        subprocess.run(
            [
                "powershell.exe",
                "-NoProfile",
                "-File",
                str(Path(__file__).with_name("open.ps1")),
                str(doc.ActiveWindow.Hwnd),
                *args,
            ],
            check=True,
            timeout=120,
        )

    pane("Quantum warning verified", "-Open", "-ApplyOnly")
    assert doc.Content.End == 1
    pane("Report jump passed", "-ApplyOnly")

    def verify():
        text = doc.Content.Text
        xml = ET.fromstring(doc.Content.WordOpenXML).find(".//{*}body")
        eqs = xml.findall(".//{*}oMath")
        pics = [p.get("descr", "") for p in xml.findall(".//{*}docPr")]
        print("native, images, literal", len(eqs), len(pics), text.count(BAD[0]), text.count(BAD[1]))
        assert len(eqs) == (0 if images else COUNT * len(NATIVE))
        assert len(pics) == COUNT * (len(TAGS) + (len(NATIVE) if images else 0))
        for tag in TAGS:
            assert sum(alt.endswith(" " + tag) for alt in pics) == COUNT
        assert text.count(BAD[0]) == 2 and text.count(BAD[1]) == COUNT
        assert doc.Tables.Count == 1 and BAD[0] in doc.Tables(1).Cell(2, 2).Range.Text
        assert "OWBNATIVE" not in text and "EndMarker" in text and text.count("Row ") == COUNT
        if not images:
            values = ["".join(node.text or "" for node in e.findall(".//{*}t")) for e in eqs]
            assert [v.replace("ϕ", "φ") for v in values[:5]] == [
                "|ψ⟩",
                "⟨φ|ψ⟩",
                "U†U=I",
                "A⊤",
                "⌊x⌋",
            ], ascii(values[:5])
            assert all(
                values[i : i + len(NATIVE)] == values[: len(NATIVE)]
                for i in range(0, len(eqs), len(NATIVE))
            )
        return pics

    before = verify()
    assert doc.Undo() and doc.Content.End == 1
    assert doc.Redo() and verify() == before
    saved = fixture / "quantum.docx"
    doc.SaveAs2(str(saved), FileFormat=16, AddToRecentFiles=False)
    doc.Close(0)
    with ZipFile(saved) as z:
        root = ET.fromstring(z.read("word/document.xml"))
        rels = {
            r.get("Id"): r.get("Target") for r in ET.fromstring(z.read("word/_rels/document.xml.rels"))
        }
        seen = set()
        for d in root.findall(".//{*}drawing"):
            alt = d.find(".//{*}docPr").get("descr", "").partition(" ")[2]
            if alt not in TAGS or alt in seen:
                continue
            seen.add(alt)
            rel = d.find(".//{*}blip").get(
                "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"
            )
            im = Image.open(BytesIO(z.read("word/" + rels[rel]))).convert("RGBA")
            alpha = im.getchannel("A")
            width, height = im.size
            for y1, y2 in (
                [(0, height)] if alt == TAGS[0] else [(0, height // 2), (height // 2, height)]
            ):
                for x1, x2 in [(0, width // 2), (int(width * 0.70), width)]:
                    assert alpha.crop((x1, y1, x2, y2)).getbbox(), (alt, x1, y1)
        assert seen == set(TAGS)
    doc = word.Documents.Open(str(saved), AddToRecentFiles=False)
    assert verify() == before
    pane("-Open", "-OpenOnly")
    doc.InlineShapes(1 if not images else 1 + len(NATIVE)).Range.Select()
    pane(TAGS[0], "-Equation")
    picture = 1 if not images else 1 + len(NATIVE)
    assert doc.InlineShapes(picture).AlternativeText.endswith(r"x=1\tag{7}")
    assert doc.Undo() and doc.InlineShapes(picture).AlternativeText.endswith(TAGS[0])
    assert doc.Redo() and doc.InlineShapes(picture).AlternativeText.endswith(r"x=1\tag{7}")
    if not images:
        doc.OMaths(1).Range.Select()
        pane(r"|\psi\rangle", "-Equation")
        assert "φ" in doc.OMaths(1).Range.WordOpenXML or "ϕ" in doc.OMaths(1).Range.WordOpenXML
        assert doc.Undo() and "ψ" in doc.OMaths(1).Range.WordOpenXML
        assert doc.Redo() and "ψ" not in doc.OMaths(1).Range.WordOpenXML
    print("PASS: quantum equations, numbered PNGs, literal recovery, Undo/Redo, save, reopen, read")
