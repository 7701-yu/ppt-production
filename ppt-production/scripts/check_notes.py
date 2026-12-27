# -*- coding: utf-8 -*-
"""Inspect PPTX slide count and speaker-note length.

Usage:
  python check_notes.py deck.pptx
"""
import re
import sys
import zipfile
import xml.etree.ElementTree as ET

P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def main(path: str) -> None:
    z = zipfile.ZipFile(path)
    root = ET.fromstring(z.read("ppt/presentation.xml"))
    rels = ET.fromstring(z.read("ppt/_rels/presentation.xml.rels"))
    rmap = {x.get("Id"): x.get("Target") for x in rels}

    total = 0
    print(f"file: {path}")
    for idx, slide_id in enumerate(root.find(P + "sldIdLst")):
        slide = "ppt/" + rmap[slide_id.get(R + "id")]
        rel_path = slide.replace("slides/", "slides/_rels/") + ".rels"
        note = ""
        try:
            srels = ET.fromstring(z.read(rel_path))
            for rel in srels:
                if "notesSlide" in rel.get("Target", ""):
                    npath = "ppt/" + rel.get("Target").replace("../", "")
                    nroot = ET.fromstring(z.read(npath))
                    note = "".join(t.text or "" for t in nroot.iter(A + "t"))
        except KeyError:
            pass
        clean = re.sub(r"\s", "", note)
        total += len(clean)
        first = clean[:32]
        print(f"slide {idx + 1:02d}: notes={len(clean):4d}  {first}")

    print(f"slides: {len(root.find(P + 'sldIdLst'))}")
    print(f"notes total: {total}")
    if total == 0:
        print("WARN: no speaker notes found")


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass
    if len(sys.argv) != 2:
        print("usage: python check_notes.py deck.pptx")
        raise SystemExit(2)
    main(sys.argv[1])