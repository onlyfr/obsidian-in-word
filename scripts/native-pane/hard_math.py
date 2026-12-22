"""Check the actual sequence and values, including table math, after each Word operation."""
import json
import re
from urllib.parse import unquote
import xml.etree.ElementTree as ET


def verify_math(document, count, mode, interval, repeat, fill):
    root = ET.fromstring(document.Content.WordOpenXML).find(".//{*}body")
    assert root is not None
    expected = []
    for i in range(count):
        if interval and i % interval == 0:
            expected.append(("image", rf"\boxed{{{i}}}"))
        else:
            sub = 0 if repeat else i % 765
            expected.append(("native", f"x_{{{sub}}}^2"))
    expected.extend(("native", s) for s in ["z^2", "x_{0}^2", "x_{0}^2", "x_{1}^2"])
    if mode == "images":
        expected = [("image", s) for _, s in expected]

    def text(node):
        return "".join(t.text or "" for t in node.findall(".//{*}t"))

    actual = []
    pictures = {}
    for node in root.iter():
        if node.tag.endswith("}oMath"):
            sub = node.find(".//{*}sub")
            sup = node.find(".//{*}sup")
            base = node.find(".//{*}e")
            assert sup is not None and base is not None
            suffix = "_{" + text(sub) + "}" if sub is not None else ""
            actual.append(("native", text(base) + suffix + "^" + text(sup)))
        elif node.tag.endswith("}docPr"):
            alt = node.get("descr", "")
            if alt.startswith("owb:math:"):
                marker, source = alt.split(" ", 1)
                key = marker.split(":")[2]
                assert pictures.setdefault(key, source) == source
                actual.append(("image", source))
    assert len(actual) == len(expected), (len(actual), len(expected))
    for i, (observed, wanted) in enumerate(zip(actual, expected)):
        assert observed == wanted, (i, observed, wanted)
    if pictures:
        parts = document.CustomXMLParts.SelectByNamespace("urn:obsidian-in-word:sidecar:v1")
        assert parts.Count == 1
        entries = json.loads(unquote(ET.fromstring(parts.Item(1).XML).text))
        assert all(entries[key]["latex"] == source for key, source in pictures.items())
    content = document.Content.Text
    assert re.findall(r"Line (\d+) bold ", content) == list(map(str, range(count)))
    assert re.findall(r"Chapter (\d+)", content) == list(map(str, range(0, count, 40)))
    if fill:
        endings = re.findall(r"본문(가+)(\d{5})끝", content)
        assert [int(i) for _, i in endings] == list(range(count))
        assert max(len(t) for t,_ in endings) - min(len(t) for t,_ in endings) <= 1
