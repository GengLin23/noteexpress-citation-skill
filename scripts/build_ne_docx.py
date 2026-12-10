#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build a Word .docx literature review carrying real NoteExpress citation fields.

The script is intentionally dependency-free (Python standard library only).  It
writes a complex WordprocessingML field to keep its
"ADDIN NE.Ref.<field-guid><xml>" instruction and visible result together.

Usage:
    python build_ne_docx.py --review review.md --refs refs.json --out review.docx
    python build_ne_docx.py --selftest

Review syntax:
    [[cite:{REF-UID}]]                     one reference
    [[cite:{REF-UID}, {REF-UID2}]]         one citation cluster
    [[cite:{REF-UID}|pages=12-13]]         per-reference pages
    [[cite:{REF-UID}|prefix=see |suffix=]] group prefix / suffix

Reference JSON:
    {"references": {"{REF-UID}": {...normalized fields...}}}
or a bare list of reference objects.  Every reference may instead carry
"raw_item_xml": "<Item>...</Item>" produced by NoteExpress itself.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
import tempfile
import uuid
import zipfile
from datetime import datetime, timezone
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

from new_docx_output import new_docx_output

CITE_RE = re.compile(r"\[\[cite:([^\]]+)\]\]")
GUID_RE = re.compile(
    r"^[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-"
    r"[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}$"
)
XML_NAME_RE = re.compile(r"^[A-Za-z_][A-Za-z0-9_.-]*$")

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
CP = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
DC = "http://purl.org/dc/elements/1.1/"
DCTERMS = "http://purl.org/dc/terms/"
XSI = "http://www.w3.org/2001/XMLSchema-instance"
EP = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
VT = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"

TEMPLATE_ALIASES = {
    "期刊": "Journal Article",
    "期刊论文": "Journal Article",
    "期刊文章": "Journal Article",
    "journal": "Journal Article",
    "journalarticle": "Journal Article",
    "article": "Journal Article",
    "图书": "Book",
    "专著": "Book",
    "book": "Book",
    "学位论文": "Thesis",
    "毕业论文": "Thesis",
    "thesis": "Thesis",
    "会议论文": "Conference Paper",
    "会议": "Conference Paper",
    "conference": "Conference Paper",
    "conferencepaper": "Conference Paper",
    "网页": "Web Page",
    "网站": "Web Page",
    "webpage": "Web Page",
    "报告": "Report",
    "report": "Report",
    "报纸": "Newspaper Article",
    "newspaper": "Newspaper Article",
    "专利": "Patent",
    "patent": "Patent",
}

DETAIL_ALIASES = {
    "journal": "_journal",
    "期刊": "_journal",
    "刊名": "_journal",
    "publication": "_journal",
    "source": "_journal",
    "volume": "_volume",
    "卷": "_volume",
    "issue": "_issue",
    "number": "_issue",
    "期": "_issue",
    "pages": "_pages",
    "page": "_pages",
    "页码": "_pages",
    "publisher": "_publisher",
    "出版社": "_publisher",
    "出版者": "_publisher",
    "doi": "_doi",
    "url": "_url",
    "链接": "_url",
    "language": "_language",
    "语言": "_language",
    "editor": "_editor",
    "编者": "_editor",
    "isbn": "_isbn",
    "issn": "_issn",
    "edition": "_edition",
    "版次": "_edition",
    "address": "_address",
    "出版地": "_address",
    "school": "_school",
    "学校": "_school",
    "degree": "_degree",
    "学位": "_degree",
    "conference": "_conference",
    "会议名称": "_conference",
    "translated_author": "_translated_author",
    "translated_title": "_translated_title",
}

EXTRA_ALIASES = {
    "dbuid": "DBUID",
    "db_uid": "DBUID",
    "databaseuid": "DBUID",
    "libraryuid": "DBUID",
    "citpages": "CitPages",
    "citprefix": "CitPrefix",
    "citsuffix": "CitSuffix",
    "citomitauthors": "CitOmitAuthors",
    "citomityear": "CitOmitYear",
}

# noteexpress_get_ref (ne-mcp 4.4) returns a flat "fields" map keyed by the
# template's *display* labels ("Author", "Journal", "Year", ...) instead of the
# NE internal "_journal"/"_volume" names.  Header labels belong on <Item>
# (Title/Author/Year) and must never be copied into <Details>; the rest of the
# labels either map to a Details field or carry no NE meaning at all.
HEADER_LABELS = {
    "title": "title", "题名": "title", "标题": "title",
    "author": "author", "authors": "author", "作者": "author",
    "year": "year", "年份": "year", "出版年": "year",
    "star": "star", "评级": "star",
    "tag": "tag", "标签": "tag",
    "template": "template", "reference": "template", "类型": "template",
    "文献类型": "template",
}

# Display labels that carry no NE <Details> field: metadata about the record
# (impact factor, collection, database) or about the user's workflow (read
# state, priority, tags).  Dropping them keeps <Details> to real NE fields.
IGNORED_LABELS = {
    "abstract", "摘要", "keywords", "关键词", "keyword", "impact", "collection",
    "database", "priority", "read", "date", "tags", "social", "notes", "note",
    "attachments", "attachment", "folders", "translated", "translatedtitle",
    "translatedabstract", "语言备注", "备注",
}

LANGUAGE_ALIASES = {
    "chi": "Chinese",
    "zh": "Chinese",
    "zh-cn": "Chinese",
    "chinese": "Chinese",
    "中文": "Chinese",
    "汉语": "Chinese",
    "eng": "English",
    "en": "English",
    "english": "English",
    "英文": "English",
    "英语": "English",
}


class BuildError(Exception):
    pass


def warn(message: str) -> None:
    print("WARN: " + message, file=sys.stderr)


def text_of(value) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return "1" if value else "0"
    if isinstance(value, (int, float)):
        return str(value)
    return str(value).strip()


def get_any(mapping: dict, names, default=None):
    if not isinstance(mapping, dict):
        return default
    lowered = {str(k).lower(): v for k, v in mapping.items()}
    for name in names:
        value = lowered.get(str(name).lower())
        if value is not None and value != "":
            return value
    return default


def normalize_uid(value) -> str:
    raw = text_of(value)
    if not raw:
        raise BuildError("reference UID is empty")
    if raw.startswith("{") and raw.endswith("}"):
        inner = raw[1:-1]
    else:
        inner = raw
    if "-" not in inner and re.fullmatch(r"[0-9A-Fa-f]{32}", inner):
        inner = (
            inner[0:8] + "-" + inner[8:12] + "-" + inner[12:16] + "-"
            + inner[16:20] + "-" + inner[20:32]
        )
    if not GUID_RE.match(inner):
        raise BuildError("not a GUID: %r" % raw)
    return "{" + inner.upper() + "}"


def as_int(value, default: int = 0) -> int:
    try:
        return int(str(value).strip())
    except (TypeError, ValueError):
        return default


def normalize_language(value) -> str:
    raw = text_of(value)
    if not raw:
        return ""
    return LANGUAGE_ALIASES.get(raw.lower(), raw)


def normalize_author(value) -> str:
    if value is None:
        return ""
    if isinstance(value, str):
        return value.strip()
    if isinstance(value, dict):
        name = text_of(get_any(value, ["name", "fullName", "displayName", "姓名"]))
        if name:
            return name
        last = text_of(get_any(value, ["lastName", "last", "family", "姓"]))
        first = text_of(get_any(value, ["firstName", "first", "given", "名"]))
        if last and first:
            return last + ", " + first
        return last or first
    if isinstance(value, (list, tuple)):
        parts = [normalize_author(item) for item in value]
        return "; ".join(part for part in parts if part)
    return text_of(value)


def normalize_template(value) -> str:
    raw = text_of(value)
    if not raw:
        return ""
    compact = raw.lower().replace(" ", "").replace("-", "").replace("_", "")
    return TEMPLATE_ALIASES.get(compact, TEMPLATE_ALIASES.get(raw.lower(), raw))


def header_value(raw: dict, labels, default=""):
    """Read a record header field from top level, then from the MCP fields map."""
    value = get_any(raw, labels)
    if value not in (None, ""):
        return value
    nested = get_any(raw, ["fields", "details", "metadata", "字段"])
    if isinstance(nested, dict):
        value = get_any(nested, labels, default)
        if value not in (None, ""):
            return value
    return default


def flatten_details(raw: dict) -> dict:
    details = {}
    nested = get_any(raw, ["details", "fields", "metadata", "字段"])
    if isinstance(nested, dict):
        for key, value in nested.items():
            lowered = str(key).lower()
            if value in (None, ""):
                continue
            if lowered in HEADER_LABELS or lowered in IGNORED_LABELS:
                continue
            if lowered in DETAIL_ALIASES:
                details.setdefault(DETAIL_ALIASES[lowered], value)
            elif str(key).startswith("_"):
                details.setdefault(str(key), value)
            # Anything else is a template display label with no NE Details
            # counterpart; dropping it keeps <Details> valid for NE.
    for key, value in raw.items():
        lowered = str(key).lower()
        mapped = DETAIL_ALIASES.get(lowered)
        if mapped and mapped not in details and value not in (None, ""):
            details[mapped] = value
        elif str(key).startswith("_") and str(key) not in details:
            details[str(key)] = value
    for key in list(details):
        target = DETAIL_ALIASES.get(str(key).lower(), str(key))
        if target != key:
            details.setdefault(target, details.pop(key))
    if "_language" in details:
        details["_language"] = normalize_language(details["_language"])
    return details


def flatten_extra(raw: dict, dbuid: str) -> dict:
    extra = {}
    nested = get_any(raw, ["extra", "Extra"])
    if isinstance(nested, dict):
        for key, value in nested.items():
            target = EXTRA_ALIASES.get(str(key).lower(), str(key))
            if value not in (None, ""):
                extra[target] = value
    nested_fields = get_any(raw, ["details", "fields", "metadata", "字段"])
    if isinstance(nested_fields, dict):
        for key, value in nested_fields.items():
            target = EXTRA_ALIASES.get(str(key).lower())
            if target and value not in (None, ""):
                extra.setdefault(target, value)
    for key, value in raw.items():
        lowered = str(key).lower()
        target = EXTRA_ALIASES.get(lowered)
        if target and value not in (None, ""):
            extra.setdefault(target, value)
        elif lowered in ("dbuid", "db_uid", "databaseuid", "libraryuid"):
            extra.setdefault("DBUID", value)
    if dbuid:
        extra["DBUID"] = dbuid
    elif "DBUID" in extra:
        extra["DBUID"] = normalize_uid(extra["DBUID"])
    return extra


def parse_raw_item(xml_text: str) -> str:
    cleaned = re.sub(r"[\r\n\t]+", "", xml_text).strip()
    try:
        root = ET.fromstring(cleaned)
    except ET.ParseError as exc:
        raise BuildError("raw_item_xml is not well-formed XML: %s" % exc)
    if root.tag not in ("Item", "Reference", "ReferenceItem"):
        raise BuildError("raw_item_xml root must be <Item>, got <%s>" % root.tag)
    if len(list(root)) < 10:
        raise BuildError(
            "raw_item_xml must contain at least 10 child nodes "
            "(ID/UID/Title/Template/Star/Tag/Author/Year/Details/Extra)"
        )
    if root.tag != "Item":
        root.tag = "Item"
    return ET.tostring(root, encoding="unicode").replace("\n", "")


def normalize_reference(key: str, raw, default_dbuid: str) -> dict:
    if not isinstance(raw, dict):
        raise BuildError("reference %r must be an object" % key)

    raw_item = get_any(raw, ["raw_item_xml", "rawItemXml", "itemXml", "item_xml"])
    if raw_item:
        item_xml = parse_raw_item(text_of(raw_item))
        uid = normalize_uid(key)
        return {"uid": uid, "item_xml": item_xml, "title": "", "template": ""}

    uid = normalize_uid(get_any(raw, ["uid", "UID", "refUid", "referenceUid",
                                     "uuid", "guid", "题录UID"], key))
    dbuid = get_any(raw, ["dbuid", "DBUID", "db_uid", "databaseUid",
                          "libraryUid", "库UID"], default_dbuid or "")
    if dbuid:
        try:
            dbuid = normalize_uid(dbuid)
        except BuildError:
            warn("reference %s has a non-GUID DBUID %r; dropping it" % (key, dbuid))
            dbuid = ""
    else:
        dbuid = ""

    title = text_of(header_value(raw, ["title", "Title", "题名", "标题"], ""))
    template = normalize_template(header_value(
        raw, ["template", "type", "refType", "referenceType", "itemType",
              "文献类型", "类型", "reference"], ""))
    if not template:
        warn("reference %s has no template/type; falling back to 'Journal Article'" % uid)
        template = "Journal Article"
    author = normalize_author(header_value(
        raw, ["author", "authors", "Author", "作者"], ""))
    year_raw = header_value(raw, ["year", "Year", "年份", "date", "出版年"], "")
    year = as_int(year_raw, 0)
    if not year:
        match = re.search(r"(1[89]\d{2}|20\d{2})", text_of(year_raw))
        year = int(match.group(1)) if match else 0

    return {
        "uid": uid,
        "id": as_int(get_any(raw, ["id", "ID", "refId", "referenceId",
                                   "recordId", "编号"], 0), 0),
        "dbuid": dbuid,
        "title": title,
        "template": template,
        "star": as_int(header_value(raw, ["star", "Star"], 0), 0),
        "tag": as_int(header_value(raw, ["tag", "Tag"], 0), 0),
        "author": author,
        "year": year,
        "details": flatten_details(raw),
        "extra": flatten_extra(raw, dbuid),
        "item_xml": "",
    }


def build_item(ref: dict, pages: str = "") -> str:
    cached = ref.get("item_xml")
    if cached:
        if pages:
            raise BuildError(
                "pages= is not supported together with raw_item_xml for %s" % ref["uid"]
            )
        return cached
    details = ref.get("details") or {}
    extra = dict(ref.get("extra") or {})
    if pages:
        extra["CitPages"] = pages

    parts = ["<Item>"]
    parts.append("<ID>%s</ID>" % escape(text_of(ref.get("id", 0))))
    parts.append("<UID>%s</UID>" % escape(ref["uid"]))
    parts.append("<Title>%s</Title>" % escape(text_of(ref.get("title"))))
    parts.append("<Template>%s</Template>" % escape(text_of(ref.get("template"))))
    parts.append("<Star>%s</Star>" % escape(text_of(ref.get("star", 0))))
    parts.append("<Tag>%s</Tag>" % escape(text_of(ref.get("tag", 0))))
    parts.append("<Author>%s</Author>" % escape(text_of(ref.get("author"))))
    parts.append("<Year>%s</Year>" % escape(text_of(ref.get("year", 0))))

    parts.append("<Details>")
    for key, value in details.items():
        name = str(key)
        if not XML_NAME_RE.match(name):
            warn("skip invalid Details key %r for %s" % (name, ref["uid"]))
            continue
        parts.append("<%s>%s</%s>" % (name, escape(text_of(value)), name))
    parts.append("</Details>")

    parts.append("<Extra>")
    for key, value in extra.items():
        name = str(key)
        if not XML_NAME_RE.match(name):
            warn("skip invalid Extra key %r for %s" % (name, ref["uid"]))
            continue
        parts.append("<%s>%s</%s>" % (name, escape(text_of(value)), name))
    parts.append("</Extra>")
    parts.append("</Item>")
    return "".join(parts)


def build_citation_xml(cluster: dict, refs: dict) -> str:
    """Emit the one-Group-per-reference layout validated by the offline checker."""
    groups = []
    last = len(cluster["uids"]) - 1
    for index, uid in enumerate(cluster["uids"]):
        pages = cluster["pages"] if index == 0 else ""
        item = build_item(refs[uid], pages)
        parts = ["<Group>"]
        if cluster["prefix"] and index == 0:
            parts.append("<Prefix>%s</Prefix>" % escape(cluster["prefix"]))
        if cluster["suffix"] and index == last:
            parts.append("<Suffix>%s</Suffix>" % escape(cluster["suffix"]))
        parts.append("<References>%s</References></Group>" % item)
        groups.append("".join(parts))
    data = "<Citation>%s</Citation>" % "".join(groups)
    return re.sub(r"[\r\n]+", "", data)


def make_field_guid() -> str:
    return "{" + str(uuid.uuid4()).upper() + "}"


def field_code(field_guid: str, data_xml: str) -> str:
    return " ADDIN NE.Ref." + field_guid + data_xml


def run_text(text: str, bold: bool = False, italic: bool = False,
             size: int = 0, font: str = "") -> str:
    props = []
    if bold:
        props.append("<w:b/>")
    if italic:
        props.append("<w:i/>")
    if size:
        props.append('<w:sz w:val="%d"/><w:szCs w:val="%d"/>' % (size, size))
    if font:
        props.append('<w:rFonts w:ascii="%s" w:hAnsi="%s" w:eastAsia="%s"/>'
                     % (escape(font, {'"': "&quot;"}), escape(font, {'"': "&quot;"}),
                        escape(font, {'"': "&quot;"})))
    rpr = "<w:rPr>%s</w:rPr>" % "".join(props) if props else ""
    return '<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>' % (rpr, escape(text))


def field_runs(code: str, placeholder: str = "[?]") -> str:
    chunks = [code[i:i + 200] for i in range(0, len(code), 200)] or [""]
    out = ['<w:r><w:fldChar w:fldCharType="begin"/></w:r>']
    for chunk in chunks:
        out.append(
            '<w:r><w:instrText xml:space="preserve">%s</w:instrText></w:r>'
            % escape(chunk)
        )
    out.append('<w:r><w:fldChar w:fldCharType="separate"/></w:r>')
    out.append(run_text(placeholder))
    out.append('<w:r><w:fldChar w:fldCharType="end"/></w:r>')
    return "".join(out)


def parse_cite(inner: str) -> dict:
    pieces = inner.split("|")
    uids = [p.strip() for p in pieces[0].split(",") if p.strip()]
    if not uids:
        raise BuildError("empty citation placeholder: [[cite:%s]]" % inner)
    cluster = {
        "uids": [normalize_uid(uid) for uid in uids],
        "pages": "",
        "prefix": "",
        "suffix": "",
    }
    for option in pieces[1:]:
        if not option.strip():
            continue
        if "=" not in option:
            raise BuildError("bad citation option %r (expected key=value)" % option)
        key, value = option.split("=", 1)
        key = key.strip().lower()
        # A cluster prefix/suffix is literal text; a trailing space ("参见 ")
        # is part of what the user wants before/after the citation.
        value = value.lstrip() if key in ("prefix", "pre", "前缀", "suffix", "suf", "后缀") else value.strip()
        if key in ("pages", "p", "page", "页码"):
            cluster["pages"] = value.strip()
        elif key in ("prefix", "pre", "前缀"):
            cluster["prefix"] = value
        elif key in ("suffix", "suf", "后缀"):
            cluster["suffix"] = value
        else:
            raise BuildError("unknown citation option %r" % key)
    if cluster["pages"] and len(cluster["uids"]) > 1:
        raise BuildError("pages= only supports a single-reference cluster")
    return cluster


def assign_numbers(markdown: str, refs: dict) -> dict:
    """Number references by first appearance in the document (顺序编码制)."""
    numbering = {}
    for match in CITE_RE.finditer(markdown):
        for uid in parse_cite(match.group(1))["uids"]:
            if uid in refs and uid not in numbering:
                numbering[uid] = len(numbering) + 1
    return numbering


def citation_result_text(cluster: dict, placeholder: str, stats: dict) -> str:
    """Text shown inside the field result before NoteExpress formats the document.

    With display="numbers" the placeholder is replaced by the sequential number
    this reference would get in a numeric style (first-appearance order), so the
    draft reads [8,22] instead of [?].  NE overwrites it on Quick Format.
    """
    if stats.get("display") != "numbers":
        return placeholder
    numbering = stats.get("numbering") or {}
    missing = [uid for uid in cluster["uids"] if uid not in numbering]
    if missing:
        return placeholder
    numbers = sorted(numbering[uid] for uid in cluster["uids"])
    return "%s[%s]%s" % (cluster["prefix"] or "",
                         ",".join(str(n) for n in numbers),
                         cluster["suffix"] or "")


def inline_runs(text: str, refs: dict, stats: dict, placeholder: str) -> str:
    out = []
    position = 0
    for match in re.finditer(r"(\*\*[^*]+\*\*|__[^_]+__|" + CITE_RE.pattern + r")", text):
        if match.start() > position:
            out.append(run_text(text[position:match.start()]))
        token = match.group(0)
        if token.startswith("[[cite:"):
            cluster = parse_cite(CITE_RE.match(token).group(1))
            missing = [uid for uid in cluster["uids"] if uid not in refs]
            if missing:
                raise BuildError("unknown reference UID(s): " + ", ".join(missing))
            data = build_citation_xml(cluster, refs)
            code = field_code(make_field_guid(), data)
            out.append(field_runs(code, citation_result_text(cluster, placeholder, stats)))
            stats["fields"] += 1
            for uid in cluster["uids"]:
                stats["cited"].add(uid)
        else:
            inner = token[2:-2]
            out.append(run_text(inner, bold=True))
        position = match.end()
    if position < len(text):
        out.append(run_text(text[position:]))
    return "".join(out)


def paragraph(style: str, runs: str, jc: str = "both", indent: bool = False,
              before: int = 0, after: int = 0) -> str:
    props = []
    if style:
        props.append('<w:pStyle w:val="%s"/>' % style)
    if before or after:
        props.append('<w:spacing w:before="%d" w:after="%d"/>' % (before, after))
    if indent:
        props.append('<w:ind w:firstLineChars="200"/>')
    if jc:
        props.append('<w:jc w:val="%s"/>' % jc)
    ppr = "<w:pPr>%s</w:pPr>" % "".join(props) if props else ""
    return "<w:p>%s%s</w:p>" % (ppr, runs)


def markdown_body(markdown: str, refs: dict, stats: dict, placeholder: str,
                  display: str = "placeholder") -> str:
    markdown = markdown.replace("\r\n", "\n").replace("\r", "\n")
    stats["display"] = display
    stats["numbering"] = assign_numbers(markdown, refs) if display == "numbers" else {}
    blocks = re.split(r"\n[ \t]*\n", markdown.strip())
    body = []
    first_heading = True

    for block in blocks:
        lines = [line.rstrip() for line in block.split("\n") if line.strip()]
        if not lines:
            continue
        if len(lines) == 1:
            line = lines[0].strip()
            heading = re.match(r"^(#{1,6})\s+(.*)$", line)
            if heading:
                level = len(heading.group(1))
                text = heading.group(2).strip()
                if level == 1 and first_heading:
                    body.append(paragraph("Title", inline_runs(text, refs, stats, placeholder),
                                          jc="center", after=240))
                    first_heading = False
                else:
                    style = "Heading%d" % min(level, 3)
                    body.append(paragraph(style, inline_runs(text, refs, stats, placeholder),
                                          jc="left", before=240, after=120))
                continue
            if re.match(r"^(-{3,}|\*{3,}|_{3,})$", line):
                continue
            bullet = re.match(r"^[-*+]\s+(.*)$", line)
            if bullet:
                body.append(paragraph(
                    "ListParagraph",
                    run_text("• ") + inline_runs(bullet.group(1), refs, stats, placeholder),
                    jc="both", indent=False))
                continue
            numbered = re.match(r"^(\d+)[.)]\s+(.*)$", line)
            if numbered:
                body.append(paragraph(
                    "ListParagraph",
                    run_text(numbered.group(1) + ". ")
                    + inline_runs(numbered.group(2), refs, stats, placeholder),
                    jc="both", indent=False))
                continue
            if line.startswith(">"):
                body.append(paragraph(
                    "Quote", inline_runs(line.lstrip(">").strip(), refs, stats, placeholder),
                    jc="both", indent=False))
                continue
            body.append(paragraph("Normal", inline_runs(line, refs, stats, placeholder),
                                  indent=True))
            first_heading = False
            continue

        # Several lines without a blank line: treat them as one paragraph
        # unless every line is a list item.
        if all(re.match(r"^([-*+]|\d+[.)])\s+", line.strip()) for line in lines):
            for line in lines:
                numbered = re.match(r"^(\d+)[.)]\s+(.*)$", line.strip())
                if numbered:
                    marker = numbered.group(1) + ". "
                    text = numbered.group(2)
                else:
                    marker = "• "
                    text = re.sub(r"^[-*+]\s+", "", line.strip())
                body.append(paragraph(
                    "ListParagraph",
                    run_text(marker) + inline_runs(text, refs, stats, placeholder),
                    jc="both"))
            first_heading = False
            continue

        merged = " ".join(line.strip() for line in lines)
        body.append(paragraph("Normal", inline_runs(merged, refs, stats, placeholder),
                              indent=True))
        first_heading = False

    if not body:
        body.append(paragraph("Normal", run_text(""), indent=False))
    return "".join(body)


def styles_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="{w}">
  <w:docDefaults>
    <w:rPrDefault><w:rPr>
      <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体" w:cs="Times New Roman"/>
      <w:sz w:val="24"/><w:szCs w:val="24"/>
      <w:lang w:val="en-US" w:eastAsia="zh-CN"/>
    </w:rPr></w:rPrDefault>
    <w:pPrDefault><w:pPr>
      <w:spacing w:after="120" w:line="360" w:lineRule="auto"/>
    </w:pPr></w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/><w:qFormat/>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Title">
    <w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>
    <w:pPr><w:jc w:val="center"/><w:spacing w:before="240" w:after="240"/></w:pPr>
    <w:rPr><w:rFonts w:eastAsia="黑体"/><w:b/><w:sz w:val="36"/><w:szCs w:val="36"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>
    <w:pPr><w:keepNext/><w:spacing w:before="360" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr>
    <w:rPr><w:rFonts w:eastAsia="黑体"/><w:b/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>
    <w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/><w:outlineLvl w:val="1"/></w:pPr>
    <w:rPr><w:rFonts w:eastAsia="黑体"/><w:b/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading3">
    <w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>
    <w:pPr><w:keepNext/><w:spacing w:before="200" w:after="100"/><w:outlineLvl w:val="2"/></w:pPr>
    <w:rPr><w:rFonts w:eastAsia="黑体"/><w:b/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="ListParagraph">
    <w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/>
    <w:pPr><w:ind w:leftChars="200"/><w:jc w:val="both"/></w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Quote">
    <w:name w:val="Quote"/><w:basedOn w:val="Normal"/>
    <w:pPr><w:ind w:leftChars="400" w:rightChars="400"/><w:jc w:val="both"/></w:pPr>
    <w:rPr><w:i/><w:color w:val="595959"/></w:rPr>
  </w:style>
</w:styles>
""".format(w=W)


def settings_xml(doc_vars: dict) -> str:
    entries = []
    for name, value in doc_vars.items():
        entries.append('<w:docVar w:name="%s" w:val="%s"/>'
                       % (escape(name, {'"': "&quot;"}),
                          escape(value, {'"': "&quot;"})))
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="{w}">
  <w:compat/>
  <w:docVars>{entries}</w:docVars>
</w:settings>
""".format(w=W, entries="".join(entries))


def document_xml(body: str) -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{w}" xmlns:r="{r}">
  <w:body>
    {body}
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800"
               w:header="851" w:footer="992" w:gutter="0"/>
      <w:cols w:space="425"/>
      <w:docGrid w:linePitch="312"/>
    </w:sectPr>
  </w:body>
</w:document>
""".format(w=W, r=R, body=body)


def content_types_xml(has_settings: bool) -> str:
    settings = ""
    if has_settings:
        settings = (
            '<Override PartName="/word/settings.xml" ContentType="application/'
            'vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'
        )
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="{ct}">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  {settings}
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>
""".format(ct=CT, settings=settings)


def package_rels_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="{pkg}">
  <Relationship Id="rId1" Type="{r}/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="{pkg}/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="{r}/extended-properties" Target="docProps/app.xml"/>
</Relationships>
""".format(pkg=PKG_REL, r=R)


def document_rels_xml(has_settings: bool) -> str:
    settings = ""
    if has_settings:
        settings = ('<Relationship Id="rId2" Type="%s/settings" Target="settings.xml"/>' % R)
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="{pkg}">
  <Relationship Id="rId1" Type="{r}/styles" Target="styles.xml"/>
  {settings}
</Relationships>
""".format(pkg=PKG_REL, r=R, settings=settings)


def core_xml(title: str) -> str:
    now = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="{cp}" xmlns:dc="{dc}" xmlns:dcterms="{dcterms}" xmlns:xsi="{xsi}">
  <dc:title>{title}</dc:title>
  <dc:creator>NeCode noteexpress-citation</dc:creator>
  <cp:lastModifiedBy>NeCode noteexpress-citation</cp:lastModifiedBy>
  <dcterms:created xsi:type="dcterms:W3CDTF">{now}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">{now}</dcterms:modified>
</cp:coreProperties>
""".format(cp=CP, dc=DC, dcterms=DCTERMS, xsi=XSI,
           title=escape(title), now=now)


def app_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="{ep}" xmlns:vt="{vt}">
  <Application>NeCode noteexpress-citation</Application>
</Properties>
""".format(ep=EP, vt=VT)


def write_docx(path: str, body: str, title: str, doc_vars: dict) -> None:
    has_settings = bool(doc_vars)
    parts = {
        "[Content_Types].xml": content_types_xml(has_settings),
        "_rels/.rels": package_rels_xml(),
        "word/document.xml": document_xml(body),
        "word/styles.xml": styles_xml(),
        "word/_rels/document.xml.rels": document_rels_xml(has_settings),
        "docProps/core.xml": core_xml(title),
        "docProps/app.xml": app_xml(),
    }
    if has_settings:
        parts["word/settings.xml"] = settings_xml(doc_vars)
    directory = os.path.dirname(os.path.abspath(path))
    if directory and not os.path.isdir(directory):
        os.makedirs(directory, exist_ok=True)
    with new_docx_output(path) as staged:
        with zipfile.ZipFile(staged, "w", zipfile.ZIP_DEFLATED) as archive:
            for name, content in parts.items():
                archive.writestr(name, content.encode("utf-8"))


UID_KEYS = ["uid", "UID", "refUid", "referenceUid", "uuid", "guid", "题录UID"]


def list_to_ref_map(items) -> dict:
    result = {}
    for item in items:
        if not isinstance(item, dict):
            raise BuildError("each entry in the references list must be an object")
        uid = get_any(item, UID_KEYS)
        if not uid:
            raise BuildError("reference object is missing uid")
        result[normalize_uid(uid)] = item
    return result


def unwrap_refs(data, depth: int = 0) -> dict:
    """Accept our normalized JSON, a bare list, or an MCP tool response wrapper."""
    if depth > 4:
        raise BuildError("could not find a reference list in the refs JSON")
    if isinstance(data, list):
        return list_to_ref_map(data)
    if not isinstance(data, dict):
        raise BuildError("refs JSON must be an object or a list")
    for key in ("references", "refs"):
        if key in data:
            value = data[key]
            if isinstance(value, dict):
                if get_any(value, UID_KEYS):
                    uid = normalize_uid(get_any(value, UID_KEYS))
                    return {uid: value}
                return value
            if isinstance(value, list):
                return list_to_ref_map(value)
    if get_any(data, UID_KEYS):
        return {normalize_uid(get_any(data, UID_KEYS)): data}
    for key in ("data", "result", "items", "reference", "item", "referencesInfo"):
        if key in data:
            try:
                return unwrap_refs(data[key], depth + 1)
            except BuildError:
                pass
    raise BuildError(
        "refs JSON does not contain 'references' (or a bare list / MCP data wrapper)"
    )


def library_dbuid(data) -> str:
    """ne_mcp_client writes {"library": {"id": ...}}; accept that as the default."""
    if not isinstance(data, dict):
        return ""
    for holder in ("library", "current_library"):
        lib = data.get(holder)
        if not isinstance(lib, dict):
            continue
        for key in ("id", "library_id", "libraryId", "uid", "DBUID"):
            value = lib.get(key)
            if value not in (None, ""):
                return str(value)
    return ""


def load_refs(path: str, default_dbuid: str) -> dict:
    with open(path, "r", encoding="utf-8-sig") as handle:
        data = json.load(handle)
    raw_refs = unwrap_refs(data)
    default_dbuid = default_dbuid or library_dbuid(data)
    refs = {}
    for key, raw in raw_refs.items():
        try:
            ref = normalize_reference(str(key), raw, default_dbuid)
        except BuildError as exc:
            raise BuildError("reference %r: %s" % (key, exc))
        if not ref.get("item_xml") and not ref.get("title"):
            warn("reference %s has no title; formatting may look empty" % ref["uid"])
        refs[ref["uid"]] = ref
    if not refs:
        raise BuildError("no references found in " + path)
    return refs


def first_title(markdown: str, fallback: str) -> str:
    for line in markdown.splitlines():
        match = re.match(r"^#\s+(.+)$", line.strip())
        if match:
            return re.sub(r"\[\[cite:[^\]]+\]\]", "", match.group(1)).strip() or fallback
    return fallback


def build(review_path: str, refs_path: str, out_path: str, dbuid: str,
          style_name: str, placeholder: str, display: str = "placeholder") -> dict:
    with open(review_path, "r", encoding="utf-8-sig") as handle:
        markdown = handle.read()
    refs = load_refs(refs_path, dbuid)
    stats = {"fields": 0, "cited": set()}
    body = markdown_body(markdown, refs, stats, placeholder, display)
    title = first_title(markdown, os.path.splitext(os.path.basename(out_path))[0])
    doc_vars = {}
    if style_name:
        doc_vars["ne_stylename"] = style_name
        doc_vars["ne_stylename.Full"] = style_name
    write_docx(out_path, body, title, doc_vars)
    return {
        "fields": stats["fields"],
        "cited": sorted(stats["cited"]),
        "refs": len(refs),
        "out": os.path.abspath(out_path),
    }


def selftest() -> int:
    with tempfile.TemporaryDirectory() as temp:
        refs_path = os.path.join(temp, "refs.json")
        review_path = os.path.join(temp, "review.md")
        out_path = os.path.join(temp, "review.docx")
        refs = {
            "references": {
                "{00000000-0000-4000-8000-000000000001}": {
                    "id": 1,
                    "uid": "{00000000-0000-4000-8000-000000000001}",
                    "dbuid": "{00000000-0000-4000-8100-000000000100}",
                    "title": "Test title one",
                    "template": "Journal Article",
                    "author": "Example, A; Fixture, B",
                    "year": 1926,
                    "details": {
                        "_journal": "Example Self-Test Journal",
                        "_volume": "10",
                        "_issue": "2",
                        "_pages": "100-110",
                        "_language": "English",
                    },
                },
                "{00000000-0000-4000-8000-000000000002}": {
                    "id": 2,
                    "uid": "{00000000-0000-4000-8000-000000000002}",
                    "title": "测试题录二",
                    "type": "期刊论文",
                    "authors": [{"lastName": "林", "firstName": "甲"}],
                    "date": "2011-03-20",
                    "details": {"期刊": "测试期刊", "卷": "3", "期": "1", "页码": "1-9"},
                },
            }
        }
        review = (
            "# Test review\n\n"
            "This is a citation [[cite:{00000000-0000-4000-8000-000000000001}]].\n\n"
            "## Section\n\n"
            "- A cluster [[cite:{00000000-0000-4000-8000-000000000001},"
            "{00000000-0000-4000-8000-000000000002}|prefix=see ]].\n"
            "- Pages [[cite:{00000000-0000-4000-8000-000000000002}|pages=12-13]].\n"
        )
        with open(refs_path, "w", encoding="utf-8") as handle:
            json.dump(refs, handle, ensure_ascii=False)
        with open(review_path, "w", encoding="utf-8") as handle:
            handle.write(review)

        result = build(review_path, refs_path, out_path, "", "GBT7714", "[?]")
        assert result["fields"] == 3, result
        with zipfile.ZipFile(out_path) as archive:
            names = set(archive.namelist())
            for required in ("[Content_Types].xml", "word/document.xml",
                             "word/styles.xml", "word/settings.xml",
                             "word/_rels/document.xml.rels"):
                assert required in names, required
            for name in names:
                if name.endswith(".xml") or name.endswith(".rels"):
                    ET.fromstring(archive.read(name))
            document = archive.read("word/document.xml").decode("utf-8")
        assert document.count('w:fldCharType="begin"') == 3, "field count"
        assert document.count('w:fldCharType="separate"') == 3
        assert document.count('w:fldCharType="end"') == 3
        root = ET.fromstring(document.encode("utf-8"))
        instruction = "".join(
            node.text or "" for node in root.iter("{%s}instrText" % W))
        assert instruction.count(" ADDIN NE.Ref.{") == 3
        assert "<NECitation>" not in instruction
        assert "<Citation><Group>" in instruction
        assert "\r" not in instruction and "\n" not in instruction
        assert instruction.count("<Item>") == 4, instruction.count("<Item>")

        # The verifier checks a braced 38-character field GUID after the prefix.
        fields = []
        current = None
        for node in root.iter():
            if node.tag == "{%s}fldChar" % W:
                kind = node.get("{%s}fldCharType" % W)
                if kind == "begin":
                    current = []
                elif kind == "separate" and current is not None:
                    fields.append("".join(current))
                    current = None
            elif node.tag == "{%s}instrText" % W and current is not None:
                current.append(node.text or "")
        assert len(fields) == 3, fields
        for code in fields:
            assert code.startswith(" ADDIN NE.Ref."), code[:40]
            marker = code.find(".{")
            assert marker > 0, code
            uid = code[marker + 1:marker + 1 + 38]
            assert normalize_uid(uid) == uid, uid
            data = code[marker + 1 + 38:]
            root = ET.fromstring(data)
            assert root.tag == "Citation", root.tag
            groups = root.findall("./Group")
            assert groups, "citation has no <Group>"
            # NE writes one <Group> per reference; a Group with two Items is
            # read as a single bibliography entry (the [22] bug).
            for group in groups:
                group_items = group.findall("./References/Item")
                assert len(group_items) == 1, \
                    "each <Group> must hold exactly one <Item>, got %d" % len(group_items)
            items = root.findall("./Group/References/Item")
            assert len(items) == len(groups), (len(items), len(groups))
            for item in items:
                assert len(list(item)) >= 10, "Item has fewer than 10 children"
                names = [child.tag for child in list(item)[:10]]
                assert names == ["ID", "UID", "Title", "Template", "Star",
                                 "Tag", "Author", "Year", "Details", "Extra"], names
        print("selftest OK: 3 fields, 4 reference items, docx parts valid")

        # --display numbers: field results carry provisional sequential numbers
        num_path = os.path.join(temp, "review_numbers.docx")
        build(review_path, refs_path, num_path, "", "GBT7714", "[?]", "numbers")
        with zipfile.ZipFile(num_path) as archive:
            doc = archive.read("word/document.xml").decode("utf-8")
        results = re.findall(r'<w:fldChar w:fldCharType="separate"/></w:r>'
                             r'<w:r><w:t xml:space="preserve">([^<]*)</w:t></w:r>', doc)
        assert results == ["[1]", "see [1,2]", "[2]"], results
        assert "<w:t xml:space=\"preserve\">[8,22]</w:t>" not in doc
        print("selftest OK: display=numbers writes %s" % results)
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Build a .docx review with real NoteExpress NE.Ref fields")
    parser.add_argument("--review", help="Markdown review with [[cite:UID]] placeholders")
    parser.add_argument("--refs", help="Reference JSON produced from NoteExpress MCP")
    parser.add_argument("--out", help="New .docx path (existing files are protected)")
    parser.add_argument("--dbuid", default="",
                        help="Default library DBUID applied to all references")
    parser.add_argument("--style-name", default="",
                        help="Optional NE style name written to ne_stylename (e.g. GBT7714)")
    parser.add_argument("--placeholder", default="[?]",
                        help="Field result placeholder before NE formats (default: [?])")
    parser.add_argument("--display", choices=("placeholder", "numbers"),
                        default="placeholder",
                        help="Field result text: 'placeholder' writes [?]; 'numbers' writes "
                             "the sequential number of a numeric style ([8,22]), which NE "
                             "recomputes on Quick Format")
    parser.add_argument("--selftest", action="store_true", help="Run built-in self test")
    args = parser.parse_args()

    if args.selftest:
        return selftest()
    if not (args.review and args.refs and args.out):
        parser.error("--review, --refs and --out are required (or use --selftest)")

    try:
        result = build(args.review, args.refs, args.out, args.dbuid,
                       args.style_name, args.placeholder, args.display)
    except (BuildError, OSError, json.JSONDecodeError) as exc:
        print("ERROR: " + str(exc), file=sys.stderr)
        return 2

    print("OK: wrote %s" % result["out"])
    print("  references in JSON : %d" % result["refs"])
    print("  citation fields    : %d" % result["fields"])
    print("  cited references   : %d" % len(result["cited"]))
    if result["fields"] == 0:
        warn("no [[cite:...]] placeholders were found; the document has no NE fields")
    print("Next: open the .docx in Word, keep NoteExpress running, then run "
          "NoteExpress 'Quick Format' / '格式化参考文献'.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
