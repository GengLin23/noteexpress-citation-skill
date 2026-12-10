#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Inspect NoteExpress citation fields inside a .docx.

Works on any document: the ones this skill generates, or files that
NoteExpress itself formatted.  NE's own output is the ground truth for the
field shape, so this is the fastest way to settle "is the data wrong or is
NE just not refreshing?".

One <Group> per reference is the rule.  A <Group> holding several <Item>
children is read by NE as a single bibliography entry: the text keeps one
number and the bibliography prints the references glued together.

Usage:
    python inspect_ne_fields.py review.docx
    python inspect_ne_fields.py "合成示例.docx" --json
"""

from __future__ import annotations

import argparse
import json
import sys
import zipfile
from xml.etree import ElementTree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
TAGS = ("NE.Ref", "NE.Bib", "NE.Fig", "NE.Cmt", "NE.Cml", "NE.Sec", "NE.Rep")


def read_fields(path: str):
    """Return [(field code, field result text)] in document order."""
    with zipfile.ZipFile(path) as archive:
        root = ET.fromstring(archive.read("word/document.xml"))
    fields = []
    code = None
    result = None
    for node in root.iter():
        if node.tag == W + "fldChar":
            kind = node.get(W + "fldCharType")
            if kind == "begin":
                code, result = [], None
            elif kind == "separate" and code is not None:
                result = ""
            elif kind == "end" and code is not None:
                fields.append(("".join(code), result or ""))
                code, result = None, None
        elif node.tag == W + "instrText" and code is not None:
            code.append(node.text or "")
        elif node.tag == W + "t" and code is not None and result is not None:
            result += node.text or ""
    return fields


def describe(code: str, result: str) -> dict:
    info = {
        "code_head": code[:40],
        "result": result,
        "is_ne": code.startswith(" ADDIN NE."),
        "groups": 0,
        "items_per_group": [],
        "uids": [],
        "problems": [],
    }
    if not info["is_ne"]:
        return info
    info["tag"] = next((tag for tag in TAGS if (" ADDIN " + tag) in code[:40]), "")
    if info["tag"] != "NE.Ref":
        # NE.Bib / NE.Fig / ... are maintained by NE itself; nothing to judge.
        return info
    marker = code.find(".{")
    guid = code[marker + 1:marker + 1 + 38] if marker > 0 else ""
    info["field_guid"] = guid
    if len(guid) != 38:
        info["problems"].append("field GUID is not a 38-char braced GUID")
    data = code[marker + 1 + 38:]
    try:
        root = ET.fromstring(data)
    except ET.ParseError as exc:
        info["problems"].append("data XML does not parse: %s" % exc)
        return info
    info["root_tag"] = root.tag
    groups = root.findall("./Group")
    info["groups"] = len(groups)
    for group in groups:
        items = group.findall("./References/Item")
        info["items_per_group"].append(len(items))
        for item in items:
            info["uids"].append((item.findtext("UID") or "").strip())
    if groups and any(count != 1 for count in info["items_per_group"]):
        info["problems"].append(
            "a <Group> holds %s <Item>; NE reads one Group as one bibliography entry "
            "(one number, references glued together)" % info["items_per_group"])
    if len(info["uids"]) != info["groups"]:
        info["problems"].append(
            "group count %d != item count %d" % (info["groups"], len(info["uids"])))
    if not result.strip():
        info["problems"].append("empty field result (NE treats it as a broken field)")
    return info


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Inspect NoteExpress fields (groups/items/results) in a .docx")
    parser.add_argument("docx")
    parser.add_argument("--json", action="store_true", help="machine-readable output")
    args = parser.parse_args()

    try:
        fields = read_fields(args.docx)
    except (OSError, KeyError, zipfile.BadZipFile) as exc:
        print("ERROR: %s" % exc, file=sys.stderr)
        return 2

    reports = [describe(code, result) for code, result in fields]
    if args.json:
        print(json.dumps(reports, ensure_ascii=False, indent=1))
        return 0

    print("%d field(s) in %s" % (len(reports), args.docx))
    problems = 0
    for index, report in enumerate(reports, 1):
        if not report["is_ne"]:
            print("#%02d  non-NE field: %r" % (index, report["code_head"]))
            continue
        if report.get("tag") != "NE.Ref":
            print("#%02d  %s field (maintained by NE)" % (index, report.get("tag") or "NE"))
            continue
        print("#%02d  groups=%d per_group=%s result=%r uids=%d"
              % (index, report["groups"], report["items_per_group"],
                 report["result"], len(report["uids"])))
        for problem in report["problems"]:
            problems += 1
            print("     PROBLEM: %s" % problem)
        for uid in report["uids"]:
            if uid:
                print("       %s" % uid)
    ne_refs = sum(1 for r in reports if r.get("tag") == "NE.Ref")
    print("summary: %d NE.Ref field(s), %d problem(s)" % (ne_refs, problems))
    return 0


if __name__ == "__main__":
    sys.exit(main())
