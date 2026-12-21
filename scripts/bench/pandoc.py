import json
import os
import re
import subprocess
import sys
from collections import Counter
from io import BytesIO
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

# Pandoc is an optional developer tool. Only Math nodes go to its DOCX writer.
def run(args, data=b""):
    result = subprocess.run(args, input=data, capture_output=True, timeout=120)
    if result.returncode:
        raise RuntimeError("Conversion process failed. Source diagnostics suppressed.")
    return result.stdout

def coverage(equations):
    exe = os.getenv("PANDOC", "pandoc")
    doc = json.loads(run([exe, "-f", "markdown", "-t", "json"]))
    for eq in equations:
        kind = "DisplayMath" if eq["display"] else "InlineMath"
        doc["blocks"].append({"t":"Para", "c":[{"t":"Math", "c":[{"t":kind}, eq["latex"]]}]})
    data = run([exe, "--sandbox", "-f", "json", "-t", "docx", "-o", "-"], json.dumps(doc).encode())
    with ZipFile(BytesIO(data)) as archive:
        body = ET.fromstring(archive.read("word/document.xml")).find("{*}body")
    rows = body.findall("{*}p")
    if len(rows) != len(equations):
        raise RuntimeError("Pandoc paragraph count mismatch")
    return [p.find(".//{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath") is not None for p in rows]

def compare(items):
    groups = {}
    for eq in items:
        key = (eq["latex"], eq["display"])
        groups.setdefault(key, dict(eq, count=0))["count"] += 1
    # Fixed labels only: never log private formulas, arbitrary macros or paths.
    patterns = {
        "mathcal": r"\\mathcal(?![A-Za-z])",
        "not-in": r"\\not\s*\\in(?![A-Za-z])",
        "vertical-bars": r"\\[lr]vert(?![A-Za-z])",
        "leading-script": r"^\s*[_^]",
        "boxed": r"\\boxed(?![A-Za-z])",
    }
    counts, unique, candidates = Counter(), Counter(), Counter()
    for eq, pandoc in zip(groups.values(), coverage(groups.values())):
        label = ("both" if eq["native"] else "pandoc_only") if pandoc else ("native_only" if eq["native"] else "neither")
        counts[label] += eq["count"]
        unique[label] += 1
        if label == "pandoc_only":
            for name, pattern in patterns.items():
                if re.search(pattern, eq["latex"]):
                    candidates[name] += eq["count"]
    print("OMML output       occurrences  unique")
    for label in ["both", "pandoc_only", "native_only", "neither"]:
        print(f"{label:16} {counts[label]:10} {unique[label]:7}")
    print(f"{'total':16} {len(items):10} {len(groups):7}")

    if candidates:
        print("Pandoc-only features (overlap possible, not proof of cause)")
        for label, count in candidates.most_common():
            print(f"{label:16} {count:10}")


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit("Usage: python scripts/bench/pandoc.py <note.md>")
    script = Path(__file__).with_name("pandoc.mjs")
    try:
        items = json.loads(run(["node", str(script)], Path(sys.argv[1]).read_bytes()))
        if not items:
            sys.exit("No equations found.")
        compare(items)
    except RuntimeError as error:
        sys.exit(str(error))
    except Exception as error:
        sys.exit(f"Comparison failed ({type(error).__name__}). Check the input, dependencies and Pandoc executable.")
