"""Pinned Obsidian lecture notes, supplied locally. No vault code or plugins are loaded."""

from pathlib import Path
from hashlib import sha256
from urllib.parse import unquote
import json
import re
import subprocess
import unicodedata
import xml.etree.ElementTree as ET

# Markdown SHA-256, native math count, table count, source image occurrences.
NOTES = {
    "14a3c035284d0b3e013467b84248e59f0e5e04c0fa57eccc0f298cdbc89a43c4": ("math", 337, 0, 16),
    "9f7aeb9ce3f4d6272dacfea3197b48bdf5a06a87761b8a65aa66447f01f5453a": ("machines", 245, 0, 74),
    "e33c8f3398975c1d2e334e3c0c10261c668c910235f3b40d5e38b3c4a664bf06": ("project", 313, 11, 32),
    "a24cd17c5267a2f47eed4e335b88ca3524a8e4e41ae1207b20c787472692f67c": ("processor", 0, 3, 9),
    "71170736b3135d19fdf904205af2d240474ff23028d087dd3d7453398e611ae8": ("em", 365, 0, 195),
}


def prepare_note(directory, editor):
    data = (directory / "input.md").read_bytes()
    name, math, tables, images = NOTES[sha256(data).hexdigest()]
    source = data.decode("utf8")
    script = Path(__file__).with_name("vault-note.mjs").read_text("utf8")
    (editor / "fixture-edit.mjs").write_text(
        "const source=" + json.dumps(source) + ";\n" + script, "utf8"
    )
    print(name, len(source), math, tables, images)
    return dict(
        name=name,
        source=source,
        folder=(directory / "assets").resolve(),
        math=math,
        tables=tables,
        images=images,
    )


def run_note(word, doc, note, fixture):
    pane = [
        "powershell.exe",
        "-NoProfile",
        "-File",
        str(Path(__file__).with_name("open.ps1")),
        str(doc.ActiveWindow.Hwnd),
    ]
    assert doc.Content.End == 1
    missing = 6 if note["name"] == "project" else 0
    cmd = subprocess.run(
        [*pane, "Long input ready", "-Open", "-LongInput", "-MissingImages", str(missing)],
        timeout=280,
        capture_output=True,
    )
    if cmd.returncode:
        print(cmd.stderr.decode("utf8", "replace").split(" / ")[0][:200], doc.Content.End)
        cmd.check_returncode()

    def snapshot(document):
        xml = ET.fromstring(document.Content.WordOpenXML)
        body = xml.find(".//{*}body")
        text = document.Content.Text
        pics = [n.get("descr", "") for n in body.findall(".//{*}docPr")]
        formulas = [
            "".join(t.text or "" for t in eq.findall(".//{*}t")) for eq in body.findall(".//{*}oMath")
        ]
        attachments = [a for a in pics if a.startswith("owb:attachment:")]
        fallback = [a for a in pics if a.startswith("owb:math:")]
        cells = ["".join(t.text or "" for t in c.findall(".//{*}t")) for c in body.findall(".//{*}tc")]
        print(
            "text, native, fallback, images, tables, cells, literal embeds, dollars",
            len(text),
            len(formulas),
            len(fallback),
            len(attachments),
            document.Tables.Count,
            len(cells),
            text.count("![["),
            text.count("$"),
        )
        assert "OWBNATIVEMATH" not in text
        assert len(cells) == {"processor": 90, "project": 269}.get(note["name"], 0)
        assert document.Tables.Count == note["tables"]
        assert len(attachments) == note["images"] - missing
        assert len(pics) == len(attachments) + len(fallback)
        blips = body.findall(".//{*}blip")
        assert len(blips) == len(pics) and all(
            b.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")
            for b in blips
        )
        assert text.count("$") == (3 if missing else 0)
        embeds = re.findall(r"!\[\[[^\]\n]+\]\]", note["source"])
        remaining = re.findall(r"!\[\[[^\]\n]+\]\]", text)
        assert len(remaining) == (7 if missing else 0)
        assert sorted(embeds) == sorted(remaining + [a[len("owb:attachment:") :] for a in attachments])
        if fallback:
            parts = document.CustomXMLParts.SelectByNamespace("urn:obsidian-in-word:sidecar:v1")
            assert parts.Count == 1
            entries = json.loads(unquote(ET.fromstring(parts.Item(1).XML).text))
            for alt in fallback:
                latex = entries[alt.split(":")[2][:8]]["latex"]
                assert latex.strip() and latex.strip() in note["source"]
        # Word splits adjacent OMML and restyles math symbols in Range.Text on save.
        # Compare the underlying XML text exactly as well as the displayed characters.
        plain = " ".join(text.split())
        source = re.sub(r"\A---\r?\n.*?\n---\r?\n", "", note["source"], flags=re.S)
        sentences = [
            re.sub(r"^(?:-|\d+\.) +", "", line.strip())
            for line in source.splitlines()
            if re.fullmatch(r"[A-Za-z ,.:;0-9-]{20,}", line.strip()) and re.search("[A-Za-z]", line)
        ]
        absent = [line for line in sentences if " ".join(line.split()) not in plain]
        print("prose checked/absent", len(sentences), len(absent))
        assert not absent, [len(line) for line in absent]
        displayed = re.sub(
            r"[ℓ\U0001d400-\U0001d7ff]", lambda m: unicodedata.normalize("NFKC", m[0]), text
        )
        xml_text = "".join(t.text or "" for t in body.findall(".//{*}t"))
        return displayed, xml_text, "".join(formulas), pics, cells, len(formulas) + len(fallback)

    original = snapshot(doc)
    assert doc.Undo() and doc.Content.End == 1
    assert doc.Redo() and snapshot(doc) == original
    saved = fixture / "converted.docx"
    doc.SaveAs2(str(saved), FileFormat=16, AddToRecentFiles=False)
    doc.Close(0)
    reopened = word.Documents.Open(str(saved), ReadOnly=True, AddToRecentFiles=False)
    after = snapshot(reopened)
    assert after[-1] == note["math"], after[-1]
    for key, a, b in zip(("text", "xml", "math", "pics", "cells"), original, after):
        if a != b and isinstance(a, str):
            print(
                key,
                len(a),
                len(b),
                [(i, ord(x), ord(y)) for i, (x, y) in enumerate(zip(a, b)) if x != y][:6],
            )
        assert a == b, key
    print("PASS undo, redo, reopen")
