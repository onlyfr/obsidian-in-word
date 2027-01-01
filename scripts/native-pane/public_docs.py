"""Opt-in local DOCX fixtures. See docs/testing.md for sources."""
import base64
import io
import json
import os
import re
import subprocess
import time
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from hashlib import sha256
from pathlib import Path

from pane_driver import open_document
from word_session import hidden_session

INPUTS = {
    "ee27455db631c9ca65c90da83fa2fece6655fc71224b0e742d519e27dc763752": "london",
    "a3fd7e662cf6ffff0f3d9a6ff8d1c160a5b6c7ab403e5ab64d0d75fbd6a4e711": "survey",
    "e6e71ef68d8f5aa53962273f3eb03324b51d563f37f00f544117254fffcbfb36": "taylor",
    "45bf5402297be7ffe399e1323c3d42521c7ff2c9289e18bf7a2692a6a8f2b85a": "guess",
    "0e589493ab68ed2b237f670ec0e1a552bdc96463707cb6056fff43f49634cee1": "game",
    "f7a48685f7ac92a7c6b5a1cceb316172cfcceddd6d029fc9d5e14680f7cb1935": "zurich",
}


def prepare(path, fixture, editor, expected=None):
    data = path.read_bytes()
    name = INPUTS[sha256(data).hexdigest()]
    if expected and name != expected:
        raise ValueError("Expected "+expected)
    target = fixture / (name + ".docx")
    with zipfile.ZipFile(io.BytesIO(data)) as source, zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as out:
        for part in source.namelist():
            content = source.read(part)
            if part == "word/settings.xml":
                content = re.sub(rb"<w:attachedTemplate\b[^>]*/>", b"", content)
            if name == "taylor" and re.fullmatch(r"word/charts/chart\d+\.xml", part):
                # Preserve chart caches, removing references to the detached external workbooks.
                content = re.sub(rb"<c:externalData\b.*?</c:externalData>", b"", content, flags=re.S)
            if part.endswith(".rels"):
                root = ET.fromstring(content)
                for item in list(root):
                    if item.get("TargetMode") == "External" and not item.get("Type").endswith("/hyperlink"):
                        root.remove(item)
                content = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            out.writestr(part, content)
        body = ET.fromstring(source.read("word/document.xml")).find("{*}body")
        texts = Counter("".join(t.text or "" for t in p.findall(".//{*}t")) for p in body.findall("{*}p"))
        candidates = [s for s, n in texts.items() if n == 1 and len(s) >= 15 and s.strip()]
    if expected:
        return candidates
    script = Path(__file__).with_name("public-edit.mjs").read_text("utf8")
    setup = "const tracked = " + json.dumps(name == "survey") + ";\n"
    setup += "const candidates = " + json.dumps(candidates) + ";\n"
    (editor / "fixture-edit.mjs").write_text(setup + script, "utf8")
    return target


def snapshot(doc):
    package = ET.fromstring(doc.Content.WordOpenXML)
    body = package.find(".//{*}body")

    def texts(tag):
        return ["".join(t.text or "" for t in node.findall(".//{*}t")) for node in body.findall(".//{*}" + tag)]

    return {
        "math": texts("oMath"),
        "charts": [[v.text for v in chart.findall(".//{*}v")]
                   for chart in package.findall(".//{*}chartSpace")],
        "cells": texts("tc"),
        "tables": texts("tbl"),
        "pictures": sorted(sha256(base64.b64decode(e.text)).digest() for e in package.findall(".//{*}binaryData")),
        "notes": [n.Range.Text for n in doc.Footnotes],
        "fields": [f.Code.Text for f in doc.Fields],
        "sections": [s.PageSetup.TextColumns.Count for s in doc.Sections],
        "shapes": (doc.InlineShapes.Count, doc.Shapes.Count),
        "structure": [e.tag for e in body.iter() if e.tag.split("}")[-1] in
                      {"oMath", "sSup", "f", "rad", "drawing", "tr", "tc", "gridSpan", "footnoteReference"}],
    }


def exercise(word, path):
    doc = open_document(word, str(path), AddToRecentFiles=False, ReadOnly=False, ConfirmConversions=False)
    if not hidden_session.get(): doc.Activate()
    click = pane_actions(doc)
    tracking = bool(doc.TrackRevisions)
    initial_revisions = doc.Revisions.Count
    assert tracking == (path.stem == "survey")
    click("-Open", "-OpenOnly")
    doc.Content.Select()
    def marks(document):
        bookmarks = document.Bookmarks
        hidden = bookmarks.ShowHidden
        try:
            bookmarks.ShowHidden = True
            return {b.Name: b.Range.Text.replace(" [OIW_EDIT]", "") for b in bookmarks
                    if b.Name.startswith(("_Toc", "_Hlk"))}
        finally:
            bookmarks.ShowHidden = hidden

    before = snapshot(doc)
    if path.stem == "taylor":
        scopes = marks(doc)
        assert any(len(v) > 110000 for v in scopes.values())
    original = doc.Content.Text
    print(path.stem, len(original), {k: len(v) for k,v in before.items()}, before["shapes"])

    def verify(document, expected, stage):
        actual = snapshot(document)
        mismatch = [key for key in before if before[key] != actual[key]]
        if document.Content.Text != expected:
            mismatch.append("text")
        assert not mismatch, (stage, mismatch)
        if path.stem == "taylor":
            assert scopes == marks(document), stage
        if tracking:
            assert document.TrackRevisions
            added = expected.count(" [OIW_EDIT]")
            revisions = [r.Range.Text for r in document.Revisions]
            assert sum(t.count(" [OIW_EDIT]") for t in revisions) == added
            assert sum(t.count(" [again]") for t in revisions) == expected.count(" [again]")
            assert len(revisions) >= initial_revisions + added
        print("PASS", stage)


    click("시험 public ready")
    if path.stem in ("zurich", "london"):
        assert doc.ProtectionType == 3
        click("이 선택 영역은 보호되어 있으므로 편집할 수 없습니다.", "-ApplyOnly")
        verify(doc, original, "protected refusal")
        return
    click("선택한 본문을 적용했습니다.", "-ApplyOnly")
    edited = doc.Content.Text
    count = edited.count(" [OIW_EDIT]")
    print("edited", count)
    assert count >= {"survey": 189, "guess": 8, "game": 2, "taylor": 15}[path.stem]
    assert edited.replace(" [OIW_EDIT]", "") == original
    verify(doc, edited, "apply")
    assert doc.Undo()
    verify(doc, original, "undo")
    assert doc.Redo()
    verify(doc, edited, "redo")
    doc.Content.Select()
    click("시험 public verified")
    if tracking:
        click("선택한 본문을 적용했습니다.", "-ApplyOnly")
        edited = edited.replace(" [OIW_EDIT]", " [OIW_EDIT] [again]", 1)
        verify(doc, edited, "tracked second edit")
    saved = path.with_name("result.docx")
    doc.SaveAs2(str(saved), FileFormat=16, AddToRecentFiles=False)
    doc.Close(0)
    reopened = open_document(word, str(saved), ReadOnly=True, AddToRecentFiles=False)
    verify(reopened, edited, "reopen")


def pane_actions(doc):
    if hidden_session.get():
        from hidden_pane import actions
        return actions(doc.Application,doc)
    pane = ["powershell.exe", "-NoProfile", "-File", str(Path(__file__).with_name("open.ps1")),
            str(doc.ActiveWindow.Hwnd)]

    def click(*args):
        start = time.monotonic()
        result = subprocess.run([*pane, *args], timeout=120, capture_output=True,
                                env={**os.environ, "OIW_TIME_ACTIONS": "1", "OIW_PUBLIC_DOC": "1"})
        if result.returncode:
            error = result.stderr.decode("utf8", "replace")
            print("UI", error[:480])
            result.check_returncode()
        timer = re.search(rb"Action ms: (\d+)", result.stdout)
        print(args[0], round(time.monotonic()-start, 2), "s including UIA",
              int(timer[1]) if timer else "-", "ms after click")

    return click
