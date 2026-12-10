"""Format only the displayed entries of a single live NoteExpress bibliography."""
from __future__ import annotations

import argparse
from copy import copy
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
import json
from pathlib import Path
import re
import shutil
import sys
import unicodedata
from xml.etree import ElementTree as ET
from xml.sax.saxutils import quoteattr
from zipfile import BadZipFile, ZipFile

from citation_document import Part, W, patch
from field_scan import scan_story
from ne_bibliography_format_check import verify as verify_effective_format
from new_docx_output import new_docx_output
from protect_citation_fields import MAIN, archive_names

NS = W[1:-1]
BIB = re.compile(r"^\s*ADDIN\s+NE\.Bib(?:\s|$)", re.I)
NUMBER = re.compile(r"^(?:\[\s*([0-9]+)\s*\]|【\s*([0-9]+)\s*】|([0-9]+)[.)、])\s*(?=\S)")
DATE = re.compile(r"(?<![\w.])(?:[12]\d{3}[a-z]?|n\.\s*d\.)(?!\d)", re.I)
HEADINGS = {"参考文献", "參考文獻", "引用文献", "引用文獻", "参考书目", "參考書目",
            "references", "bibliography", "workscited", "literaturecited"}
PARAGRAPH_ORDER = (
    "pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers "
    "pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE "
    "autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents "
    "suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle "
    "rPr sectPr pPrChange"
).split()
RUN_ORDER = (
    "rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof "
    "snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd "
    "fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange"
).split()
RUN_CONTENT = {W + n for n in ("rPr", "t", "tab", "softHyphen", "noBreakHyphen")}
CONTROL_TAGS = {W + n for n in ("rPr", "fldChar")}
THEMES = ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme", "csTheme")


@dataclass
class Bib:
    begin: ET.Element
    code: list[str]
    separate: ET.Element | None = None
    end: ET.Element | None = None


def clean_heading(text):
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", text)).casefold().rstrip(":")


def leaf_xml(name, attrs):
    pairs = "".join(f" w:{key}={quoteattr(value)}" for key, value in sorted(attrs.items()))
    return f'<w:{name} xmlns:w="{NS}"{pairs}/>'.encode()


def one(node, name):
    children = node.findall(W + name)
    if len(children) > 1:
        raise ValueError(f"Duplicate {name} in bibliography formatting")
    return children[0] if children else None


def locate(part, records):
    """Find only native complex NE.Bib. Never use heading text as the field boundary."""
    stack, found = [], []
    for node in part.root.iter():
        if node.tag == W + "fldSimple" and BIB.match(node.get(W + "instr", "")):
            raise ValueError("An inline simple NE.Bib is not supported")
        if node.tag == W + "fldChar":
            kind = node.get(W + "fldCharType")
            if kind == "begin":
                stack.append(Bib(node, []))
            elif kind == "separate":
                stack[-1].separate = node
            elif kind == "end":
                field = stack.pop()
                field.end = node
                if BIB.match("".join(field.code)):
                    found.append(field)
        if node.tag == W + "instrText" and stack and stack[-1].separate is None:
            stack[-1].code.append(node.text or "")
    if len(found) != 1:
        raise ValueError("Expected exactly one native NE.Bib field; run NoteExpress Quick Format first")
    field = found[0]
    if field.separate is None:
        raise ValueError("NE.Bib has no displayed result; run NoteExpress Quick Format first")
    body = part.root.find(W + "body")
    if part.root.tag != W + "document" or body is None:
        raise ValueError("Expected a standard transitional Word DOCX")
    for mark in (field.begin, field.separate, field.end):
        run = part.parent[mark]
        para = part.parent[run]
        if (run.tag != W + "r" or para.tag != W + "p" or part.parent[para] is not body
                or any(n.tag not in CONTROL_TAGS for n in run) or len(run.findall(W + "fldChar")) != 1):
            raise ValueError("NE.Bib is not isolated in ordinary body paragraphs")
    lo = part.spans[part.parent[field.begin]][0]
    hi = part.spans[part.parent[field.end]][2]
    for kind, _, _, first, _, last, _ in records:
        a, b = part.resolve(first), part.resolve(last)
        if a is field.begin and b is field.end:
            continue
        if kind == "complex":
            a, b = part.parent[a], part.parent[b]
        if part.spans[a][0] < hi and part.spans[b][2] > lo:
            raise ValueError("NE.Bib overlaps another field or protected range")
    return body, field


def list_number(para):
    props = one(para, "pPr")
    if props is None:
        return None
    num = one(props, "numPr")
    n = one(num, "numId") if num is not None else None
    val = n.get(W + "val", "") if n is not None else ""
    return int(val) if val.isascii() and val.isdigit() and int(val) else None


def styled_heading(para):
    props = one(para, "pPr")
    if props is None:
        return False
    style = one(props, "pStyle")
    level = one(props, "outlineLvl")
    name = style.get(W + "val", "") if style is not None else ""
    return ((level is not None and level.get(W + "val") in set("012345678"))
            or bool(re.match(r"^(heading|title|标题|標題)(?:[\s_-]*\d+)?$", name, re.I)))


def entries(part, records, mode, heading_text):
    body, field = locate(part, records)
    first, last = (part.parent[part.parent[n]] for n in (field.separate, field.end))
    start, stop = part.spans[part.parent[field.separate]][2], part.spans[part.parent[field.end]][0]
    children = list(body)
    first_i, last_i = children.index(first), children.index(last)
    accepted_headings = HEADINGS | ({clean_heading(heading_text)} if heading_text else set())
    prev = children[first_i - 1] if first_i else None
    known_before = (prev is not None and prev.tag == W + "p" and
                    clean_heading("".join(t.text or "" for t in prev.iter(W + "t"))) in accepted_headings)
    heading_count, selected, number_kinds, nums = 0, [], set(), []
    for para in children[first_i:last_i + 1]:
        if para.tag != W + "p":
            raise ValueError("NE.Bib contains non-paragraph content")
        runs, chunks = [], []
        for child in para:
            a, _, b = part.spans[child]
            if not (start <= a and b <= stop):
                continue
            if child.tag in {W + "pPr", W + "proofErr"}:
                continue
            if child.tag == W + "hyperlink":
                if any(n.tag != W + "r" for n in child):
                    raise ValueError("Unsupported non-text hyperlink inside NE.Bib")
                candidate = list(child)
            elif child.tag == W + "r":
                candidate = [child]
            else:
                raise ValueError("NE.Bib contains revisions or other protected content")
            for run in candidate:
                if any(n.tag not in RUN_CONTENT for n in run):
                    raise ValueError("NE.Bib must use one ordinary paragraph per entry")
                chunks.extend((n.text or "") if n.tag == W + "t" else "\t" if n.tag == W + "tab"
                              else "\u2011" if n.tag == W + "noBreakHyphen" else ""
                              for n in run if n.tag != W + "rPr")
                if any((n.text or "") for n in run.findall(W + "t")):
                    runs.append(run)
        visible = unicodedata.normalize("NFKC", "".join(chunks)).strip()
        if not visible:
            continue
        if clean_heading(visible) in accepted_headings:
            if selected or heading_count:
                raise ValueError("Multiple or misplaced NE.Bib headings")
            heading_count += 1
            continue
        if styled_heading(para):
            raise ValueError("Unrecognized heading in NE.Bib; specify its exact text with --heading-text")
        # A paragraph-level edit may not affect independent text outside the field.
        for child in para:
            a, _, b = part.spans[child]
            if start <= a and b <= stop:
                continue
            if child.tag in {W + "pPr", W + "proofErr"}:
                continue
            if child.tag != W + "r" or any(n.tag not in CONTROL_TAGS | {W + "instrText"} for n in child):
                raise ValueError("A bibliography entry shares a paragraph with non-result content")
        if mode == "numbered":
            literal = NUMBER.match(visible)
            num_id = list_number(para)
            if literal and not num_id:
                num = int(next(x for x in literal.groups() if x is not None))
                if num <= 0 or (nums and num <= nums[-1]):
                    raise ValueError("Bibliography numbers must be positive and increasing")
                number_kinds.add("literal")
                nums.append(num)
            elif num_id and not literal:
                number_kinds.add(num_id)
            else:
                raise ValueError("Expected a numbered bibliography entry; unsupported or ambiguous entry/title")
        elif not (heading_count or known_before) or not DATE.search(visible):
            raise ValueError("Author-date mode needs a recognized heading and a date on each entry")
        selected.append((para, runs))
    if not selected:
        raise ValueError("NE.Bib has no recognized entries; run NoteExpress Quick Format first")
    if len(number_kinds) > 1:
        raise ValueError("Mixed numbering in NE.Bib is not supported")
    return selected, heading_count


def update_properties(part, owner, name, order, updates):
    if not updates:
        return []
    container = one(owner, name)
    edits = sorted(updates, key=order.index)
    if container is None:
        pos = part.spans[owner][1]
        children = b"".join(leaf_xml(key, updates[key][0]) for key in edits)
        wrapper = f'<w:{name} xmlns:w="{NS}">'.encode() + children + f'</w:{name}>'.encode()
        return [(pos, pos, wrapper)]
    start, inner, end = part.spans[container]
    if any(n.tag in {W + "pPrChange", W + "rPrChange"} for n in container):
        raise ValueError("Existing revision in bibliography formatting")
    if part.xml[inner - 2:inner] == b"/>":
        prefix = re.match(rb"<([^\s/>]+)", part.xml[start:inner])[1]
        children = b"".join(leaf_xml(key, updates[key][0]) for key in edits)
        return [(start, end, part.xml[start:inner - 2] + b">" + children + b"</" + prefix + b">")]
    close = part.xml.rindex(b"</", inner, end)
    children = list(container)
    changes = []
    for key in edits:
        values, remove = updates[key]
        node = one(container, key)
        if node is not None:
            if list(node) or (node.text or "").strip() or any(not attr.startswith(W) for attr in node.attrib):
                raise ValueError(f"Unsupported extension on bibliography {key}")
            old = {k[len(W):]: v for k, v in node.attrib.items()}
            attrs = {k: v for k, v in old.items() if k not in remove}
            attrs.update(values)
            if old != attrs:
                a, _, b = part.spans[node]
                changes.append((a, b, leaf_xml(key, attrs)))
        else:
            later = next((n for n in children if n.tag.startswith(W) and n.tag[len(W):] in order
                          and order.index(n.tag[len(W):]) > order.index(key)), None)
            pos = part.spans[later][0] if later is not None else close
            changes.append((pos, pos, leaf_xml(key, values)))
    return changes


def format_xml(xml, mode, heading, paragraph, run):
    _, records = scan_story(xml)
    part = Part(xml)
    selected, heading_count = entries(part, records, mode, heading)
    changes = []
    for para, runs in selected:
        changes.extend(update_properties(part, para, "pPr", PARAGRAPH_ORDER, paragraph))
        for text_run in runs:
            changes.extend(update_properties(part, text_run, "rPr", RUN_ORDER, run))
    result = patch(xml, sorted(changes, key=lambda c: (c[0], c[1])))
    if changes:
        scan_story(result)
    return result, {"entries": len(selected), "heading_paragraphs_preserved": heading_count,
                    "changed": bool(changes)}


def process(source, out, mode, heading, paragraph, run):
    with ZipFile(source) as original:
        names = archive_names(original)
        if any(n.lower().startswith("_xmlsignatures/") for n in names):
            raise ValueError("Signed DOCX is not supported")
        source_xml = original.read(MAIN)
        if out is None:
            _, records = scan_story(source_xml)
            part = Part(source_xml)
            selected, heading_count = entries(part, records, mode, heading)
            verify_effective_format(original, part.root, selected, paragraph, run)
            return {"entries": len(selected), "heading_paragraphs_preserved": heading_count,
                    "changed": False, "verification": "effective_format"}
        xml, receipt = format_xml(source_xml, mode, heading, paragraph, run)
        with new_docx_output(out) as staged:
            with ZipFile(staged, "w") as target:
                target.comment = original.comment
                for info in original.infolist():
                    if info.filename == MAIN:
                        target.writestr(copy(info), xml)
                    else:
                        with original.open(info) as src, target.open(copy(info), "w") as dst:
                            shutil.copyfileobj(src, dst)
            with ZipFile(staged) as saved:
                if saved.testzip():
                    raise ValueError("Invalid output ZIP")
    return receipt


def decimal_value(arg, minimum, maximum):
    try:
        value = Decimal(arg)
    except InvalidOperation as exc:
        raise argparse.ArgumentTypeError("expected a decimal number") from exc
    if not value.is_finite() or not Decimal(minimum) <= value <= Decimal(maximum):
        raise argparse.ArgumentTypeError(f"expected a value between {minimum} and {maximum}")
    return value


def font_name(arg):
    name = arg.strip()
    if not name or len(name) > 63 or any(ord(c) < 32 for c in name):
        raise argparse.ArgumentTypeError("expected a nonempty installed font name")
    return name


def integer_string(value):
    return str(value.quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def main(argv=None):
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("source", type=Path)
    output = p.add_mutually_exclusive_group(required=True)
    output.add_argument("--out", type=Path, help="A new .docx path")
    output.add_argument("--check", action="store_true", help="Read only: check effective formatting in the saved Word document")
    p.add_argument("--entry-mode", choices=("numbered", "author-date"), default="numbered")
    p.add_argument("--heading-text", help="Additional exact title to preserve (never reformatted)")
    p.add_argument("--font", type=font_name, help="Font name for Latin and other scripts; default also for East Asian")
    p.add_argument("--east-asia-font", type=font_name, help="Override only the East Asian font")
    p.add_argument("--font-size-pt", type=lambda s: decimal_value(s, "1", "1638"))
    line = p.add_mutually_exclusive_group()
    line.add_argument("--line-spacing", type=lambda s: decimal_value(s, "0.5", "10"),
                      help="Line multiplier, e.g. 1.5")
    line.add_argument("--line-spacing-pt", type=lambda s: decimal_value(s, "1", "144"),
                      help="Exact line height in points")
    p.add_argument("--hanging-cm", type=lambda s: decimal_value(s, "0", "10"),
                   help="Hanging indent in cm; first line starts at the left text margin")
    a = p.parse_args(argv)
    paragraph, run = {}, {}
    fonts = dict.fromkeys(("ascii", "hAnsi", "cs", "eastAsia"), a.font) if a.font else {}
    if a.east_asia_font:
        fonts["eastAsia"] = a.east_asia_font
    if fonts:
        run["rFonts"] = (fonts, THEMES if a.font else ("eastAsiaTheme",))
    if a.font_size_pt is not None:
        n = a.font_size_pt * 2
        if n != n.to_integral_value():
            p.error("--font-size-pt must be in 0.5 point increments")
        for k in ("sz", "szCs"):
            run[k] = ({"val": integer_string(n)}, ())
    if a.line_spacing is not None:
        paragraph["spacing"] = ({"line": integer_string(a.line_spacing * 240), "lineRule": "auto"}, ())
    elif a.line_spacing_pt is not None:
        paragraph["spacing"] = ({"line": integer_string(a.line_spacing_pt * 20), "lineRule": "exact"}, ())
    if a.hanging_cm is not None:
        n = integer_string(a.hanging_cm * 1440 / Decimal("2.54"))
        paragraph["ind"] = ({"left": n, "hanging": n},
                            ("start", "startChars", "leftChars", "firstLine", "firstLineChars", "hangingChars"))
    if not (paragraph or run):
        p.error("select at least one formatting option")
    if a.source.suffix.lower() != ".docx" or (a.out and a.out.suffix.lower() != ".docx"):
        p.error("source and output must be .docx paths")
    try:
        receipt = process(a.source, a.out, a.entry_mode, a.heading_text, paragraph, run)
    except (OSError, ValueError, KeyError, IndexError, ET.ParseError, BadZipFile) as exc:
        print(str(exc), file=sys.stderr)
        return 1
    print(json.dumps(receipt, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
