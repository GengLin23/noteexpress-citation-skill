#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Structural check for NoteExpress citation fields in a generated .docx.

The checker examines the field code, GUIDs and the compatible Item structure
used by this project. It can also read a citation payload stored in a document
variable of the form NE.Ref{GUID}.

    python verify_ne_docx.py review.docx --expect-fields 4 --sample 3
    python verify_ne_docx.py review.docx --expect-fields 4 --require-bib
    python verify_ne_docx.py review.docx --expect-dbuid "{00000000-0000-4000-8100-000000000100}"  # synthetic example

Exit code 0 = checks passed; 1 = one or more problems.
This verifies only the package structure, not Word/WPS rendering, live library
membership, citation substance or a NoteExpress add-in refresh.
"""

from __future__ import annotations

import argparse
import re
import sys
import zipfile
from xml.etree import ElementTree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
ITEM_ORDER = ["ID", "UID", "Title", "Template", "Star", "Tag",
              "Author", "Year", "Details", "Extra"]
GUID_RE = re.compile(
    r"^\{[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}\}$"
)


class Report:
    def __init__(self):
        self.problems: list[str] = []
        self.warnings: list[str] = []
        self.lines: list[str] = []

    def check(self, ok: bool, message: str) -> bool:
        prefix = "ok   " if ok else "FAIL "
        self.lines.append(prefix + message)
        if not ok:
            self.problems.append(message)
        return ok

    def warn(self, message: str) -> None:
        """Data-quality note from the library, not a structural defect."""
        self.warnings.append(message)
        self.lines.append("warn " + message)


def decode_fields(document_xml: bytes) -> list[str]:
    root = ET.fromstring(document_xml)
    codes: list[str] = []
    current = None
    for node in root.iter():
        if node.tag == W + "fldChar":
            kind = node.get(W + "fldCharType")
            if kind == "begin":
                current = []
            elif kind == "separate" and current is not None:
                codes.append("".join(current))
                current = None
        elif node.tag == W + "instrText" and current is not None:
            current.append(node.text or "")
    return codes


def decode_docvars(settings_xml: bytes) -> dict:
    """Read document variables as a mapping from name to value."""
    variables: dict = {}
    try:
        root = ET.fromstring(settings_xml)
    except ET.ParseError:
        return variables
    for node in root.iter(W + "docVar"):
        name = node.get(W + "name") or ""
        if name:
            variables[name] = node.get(W + "val") or ""
    return variables


def field_data(code: str, field_guid: str, docvars: dict) -> tuple:
    """Return (data_xml, source) for one NE.Ref field: 'inline', 'docvar' or ''."""
    marker = code.find(".{")
    inline = code[marker + 1 + 38:] if marker > 0 else ""
    if inline.strip().startswith("<"):
        return inline, "inline"
    value = docvars.get("NE.Ref" + field_guid, "")
    if value:
        cut = value.find("<Citation")
        if cut >= 0:
            return value[cut:], "docvar"
    return "", ""


def normalize_guid(value: str) -> str:
    value = (value or "").strip()
    if value.startswith("{") and value.endswith("}"):
        return value.upper()
    return "{" + value.upper() + "}" if value else ""


def main() -> int:
    parser = argparse.ArgumentParser(description="Verify NE.Ref fields in a .docx")
    parser.add_argument("docx")
    parser.add_argument("--expect-fields", dest="expect_fields", type=int, default=None)
    parser.add_argument("--expect-dbuid", dest="expect_dbuid", default="")
    parser.add_argument("--sample", type=int, default=0, help="print N sample titles")
    parser.add_argument("--require-bib", dest="require_bib", action="store_true",
                        help="fail unless an NE.Bib bibliography field exists (post-format check)")
    args = parser.parse_args()

    report = Report()
    try:
        archive = zipfile.ZipFile(args.docx)
    except (OSError, zipfile.BadZipFile) as exc:
        print("FAIL cannot open %s: %s" % (args.docx, exc))
        return 1

    names = archive.namelist()
    report.check("word/document.xml" in names, "word/document.xml present")
    if "word/document.xml" not in names:
        print("\n".join(report.lines))
        return 1

    bad_parts = []
    for name in names:
        if name.endswith(".xml") or name.endswith(".rels"):
            try:
                ET.fromstring(archive.read(name))
            except ET.ParseError:
                bad_parts.append(name)
    report.check(not bad_parts, "every xml/rels part parses%s" % (" (%s)" % bad_parts if bad_parts else ""))

    document = archive.read("word/document.xml")
    text = document.decode("utf-8", "replace")
    begins = text.count('fldCharType="begin"')
    separates = text.count('fldCharType="separate"')
    ends = text.count('fldCharType="end"')
    report.check(begins == separates == ends, "fldChar triples balanced (begin=%d separate=%d end=%d)"
                 % (begins, separates, ends))

    try:
        codes = decode_fields(document)
    except ET.ParseError:
        codes = []
    settings = archive.read("word/settings.xml") if "word/settings.xml" in names else b""
    docvars = decode_docvars(settings) if settings else {}
    # A formatted document also contains one NE.Bib field (bibliography) with no
    # GUID/Data; only NE.Ref fields carry citation Data.
    ref_codes = [code for code in codes if code.startswith(" ADDIN NE.Ref.")]
    bib_codes = [code for code in codes if code.startswith(" ADDIN NE.Bib")]
    other_codes = [code for code in codes
                   if code not in ref_codes and code not in bib_codes]
    report.check(len(codes) == begins and len(codes) > 0,
                 "decoded %d field(s)" % len(codes))
    report.check(not other_codes,
                 "every field is NE.Ref/NE.Bib%s" % ("" if not other_codes
                                                    else " (unexpected: %s)" % other_codes[:3]))
    if args.expect_fields is not None:
        report.check(len(ref_codes) == args.expect_fields,
                     "NE.Ref count matches --expect-fields (%d)" % args.expect_fields)
    if args.require_bib:
        report.check(len(bib_codes) >= 1,
                     "NE.Bib bibliography field present (%d)" % len(bib_codes))

    guids: list[str] = []
    data_sources: list[str] = []
    items_total = 0
    item_uids: list[str] = []
    dbuids: set[str] = set()
    samples: list[str] = []
    for index, code in enumerate(ref_codes, 1):
        if not report.check(code.startswith(" ADDIN NE.Ref."), "field %d prefix ' ADDIN NE.Ref.'" % index):
            break
        if "\r" in code or "\n" in code:
            report.check(False, "field %d has CR/LF in code" % index)
        marker = code.find(".{")
        field_guid = code[marker + 1:marker + 1 + 38] if marker > 0 else ""
        report.check(bool(GUID_RE.match(field_guid)), "field %d shell GUID is 38-char braced" % index)
        guids.append(field_guid)
        data, source = field_data(code, field_guid, docvars)
        if not data:
            report.check(False,
                         "field %d carries citation Data (inline or docVar)" % index)
            continue
        data_sources.append(source)
        try:
            root = ET.fromstring(data)
        except ET.ParseError:
            report.check(False, "field %d data XML parses" % index)
            continue
        report.check(root.tag == "Citation", "field %d data root is <Citation>" % index)
        groups = root.findall("./Group")
        items = root.findall("./Group/References/Item")
        report.check(bool(items), "field %d has <Item> entries" % index)
        # NoteExpress writes one <Group> per reference.  Several <Item> in one
        # <Group> is read as ONE bibliography entry: the text keeps a single
        # number and the bibliography prints the references glued together.
        per_group = [len(g.findall("./References/Item")) for g in groups]
        report.check(bool(per_group) and all(count == 1 for count in per_group),
                     "field %d has one <Item> per <Group> (got %s)" % (index, per_group))
        report.check(len(items) == len(groups),
                     "field %d group count matches item count" % index)
        for item in items:
            items_total += 1
            children = [child.tag for child in list(item)]
            if not report.check(len(children) >= 10 and children[:10] == ITEM_ORDER,
                                "field %d Item has 10 positional nodes in order" % index):
                break
            title = (item.findtext("Title") or "").strip()
            author = (item.findtext("Author") or "").strip()
            year = (item.findtext("Year") or "").strip()
            uid = (item.findtext("UID") or "").strip()
            report.check(bool(GUID_RE.match(uid)), "field %d Item UID is braced GUID" % index)
            report.check(bool(title), "field %d Item title present" % index)
            # Year 0 / empty year is how NoteExpress reloads 网络首发 or undated
            # records from the library: metadata quality, not a broken field.
            if not author:
                report.warn("field %d Item UID %s has no Author" % (index, uid))
            if year in ("", "0"):
                report.warn("field %d Item UID %s has no Year (%r)" % (index, uid, year))
            dbuid = item.findtext("./Extra/DBUID") or ""
            if dbuid:
                dbuids.add(normalize_guid(dbuid))
            item_uids.append(uid)
            if len(samples) < args.sample:
                samples.append("%s | %s | %s" % (title[:40], author[:30], year))

    report.check(len(set(guids)) == len(guids) and bool(guids), "field GUIDs unique (%d)" % len(set(guids)))
    if args.expect_dbuid:
        wanted = normalize_guid(args.expect_dbuid)
        found = ", ".join(sorted(dbuids)) or "none"
        report.check(dbuids == {wanted}, "DBUID matches active library (found: %s)" % found)
    else:
        report.lines.append("info DBUID set: %s" % (", ".join(sorted(dbuids)) or "none"))

    if data_sources:
        report.lines.append(
            "info citation Data: %d inline / %d in document variables"
            % (data_sources.count("inline"), data_sources.count("docvar")))
    style = docvars.get("ne_stylename") or docvars.get("ne_stylename.Full") or ""
    if style:
        report.lines.append("info ne_stylename: %s" % style)
    report.lines.append("info %d NE.Ref + %d NE.Bib field(s), %d Item(s), %d unique reference(s)"
                        % (len(ref_codes), len(bib_codes), items_total, len(set(item_uids))))
    for line in report.lines:
        if line.startswith("ok "):
            continue
        print(line)
    for sample in samples:
        print("sample " + sample)
    if report.warnings:
        print("(%d data-quality warning(s) above; the library record itself is missing that field)"
              % len(report.warnings))
    print("\n%s: %d problem(s)" % ("FAIL" if report.problems else "PASS", len(report.problems)))
    return 1 if report.problems else 0


if __name__ == "__main__":
    sys.exit(main())
