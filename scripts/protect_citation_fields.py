"""Edit ordinary body text in a DOCX while keeping field XML and other parts intact."""

import argparse
from collections import defaultdict
from copy import copy
import json
import os
from pathlib import Path
import re
import shutil
import sys
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

from field_scan import scan_story
from new_docx_output import new_docx_output


MAIN = 'word/document.xml'
DOCUMENT_ROOTS = {
    '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}document',
    '{http://purl.oclc.org/ooxml/wordprocessingml/main}document',
}
ATTR = re.compile(rb'''\s+([^\s=/>]+)\s*=\s*(["'])(.*?)\2''', re.DOTALL)
ENTITY = re.compile(r'&(?:amp|lt|gt|apos|quot|#[0-9]+|#x[0-9a-fA-F]+);')
ENTITY_TEXT = {'&amp;': '&', '&lt;': '<', '&gt;': '>', '&apos;': "'", '&quot;': '"'}


def archive_names(archive):
    names = archive.namelist()
    if len(set(names)) != len(names) or len(set(name.casefold() for name in names)) != len(names):
        raise ValueError('文档包含重名或仅大小写不同的 ZIP 部件。')
    if MAIN not in names or '[Content_Types].xml' not in names or '_rels/.rels' not in names:
        raise ValueError('需要具有标准主正文部件的 Word DOCX。')
    if any(info.flag_bits & 1 for info in archive.infolist()):
        raise ValueError('不支持加密的 DOCX 部件。')
    return set(names)


def start_tag_offset(xml, start):
    tag_start = xml.rfind(b'<', 0, start)
    if tag_start < 0 or xml[start - 1:start] != b'>':
        raise ValueError('无法定位文字节点的开始标签。')
    return tag_start


def space_attribute(tag, preserve):
    # Tokenize complete attributes so quoted text in another attribute cannot
    # be mistaken for xml:space. Remove it for comparison, set it for editing.
    for match in ATTR.finditer(tag):
        if match[1] == b'xml:space':
            if preserve:
                return tag[:match.start(3)] + b'preserve' + tag[match.end(3):]
            return tag[:match.start()] + tag[match.end():]
    return tag[:-1] + b' xml:space="preserve">' if preserve else tag


def masked_xml(xml, segments):
    # Preserve exact markup, order and all noneditable content. Disregard just
    # the ordinary text and its xml:space flag, including expanded empty nodes.
    pieces, last = [], 0
    for segment in segments:
        for start, end, _ in segment:
            opening = start_tag_offset(xml, start)
            if opening < last:
                raise ValueError('文字节点范围重叠或顺序异常。')
            pieces.extend((xml[last:opening], space_attribute(xml[opening:start], False), b'\x00'))
            last = end
    pieces.append(xml[last:])
    return b''.join(pieces)


def parts_equal(first, second, name):
    if first.getinfo(name).file_size != second.getinfo(name).file_size:
        return False
    with first.open(name) as left, second.open(name) as right:
        while True:
            chunk = left.read(256 * 1024)
            if chunk != right.read(256 * 1024):
                return False
            if not chunk:
                return True


def verify_documents(source, candidate):
    with ZipFile(source) as first, ZipFile(candidate) as second:
        names = archive_names(first)
        if names != archive_names(second):
            raise ValueError('DOCX 部件清单有变化。')
        for name in sorted(names - {MAIN}):
            if not parts_equal(first, second, name):
                raise ValueError(f'正文以外的部件发生变化：{name}')
        original, modified = first.read(MAIN), second.read(MAIN)
        old_segments, old_fields = scan_story(original)
        new_segments, new_fields = scan_story(modified)
        if old_fields != new_fields:
            raise ValueError('主正文中的域标识、内容或顺序发生变化。')
        if masked_xml(original, old_segments) != masked_xml(modified, new_segments):
            raise ValueError('可编辑文本以外的正文结构发生变化，可能移动了域或改写了受保护内容。')
        return len(old_fields), len(names) - 1


def paragraph_texts(xml):
    root = ET.fromstring(xml)
    if root.tag not in DOCUMENT_ROOTS:
        raise ValueError('仅支持常规 WordprocessingML 正文。')
    ns = root.tag[:-len('document')]

    def visible_nodes(node):
        for child in node:
            if child.tag == ns + 'p':
                continue  # A paragraph in a text box is enumerated independently.
            if child.tag in (ns + 't', ns + 'delText'):
                yield child.text or ''
            elif child.tag in (ns + 'tab', ns + 'br', ns + 'cr'):
                yield '\x00'
            else:
                yield from visible_nodes(child)

    return [''.join(visible_nodes(p)) for p in root.iter(ns + 'p')]


def occurrences(text, old):
    start = text.find(old)
    while start >= 0:
        yield start
        start = text.find(old, start + 1)


def raw_boundaries(raw, expected):
    """Map decoded XML characters to byte offsets and preserve original entities."""
    string = raw.decode('utf-8')
    decoded, boundaries = [], [0]
    i = 0
    while i < len(string):
        token = char = string[i]
        if char == '&':
            match = ENTITY.match(string, i)
            if not match:
                raise ValueError('文字节点包含未支持的 XML 实体。')
            token = match.group()
            if token.startswith('&#x'):
                char = chr(int(token[3:-1], 16))
            elif token.startswith('&#'):
                char = chr(int(token[2:-1]))
            else:
                char = ENTITY_TEXT[token]
        elif char == '\r':
            token = '\r\n' if string.startswith('\r\n', i) else '\r'
            char = '\n'
        elif char == '<':
            raise ValueError('无法直接修改带子标记的文字节点。')
        i += len(token)
        decoded.append(char)
        boundaries.append(boundaries[-1] + len(token.encode('utf-8')))
    if ''.join(decoded) != expected:
        raise ValueError('原 XML 与解析的文字不一致。')
    return boundaries


def encode_text(text):
    return text.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;').encode('utf-8')


def plan_edits(segments, paragraphs, edits):
    per_node = defaultdict(list)
    for old, new in edits:
        if sum(1 for text in paragraphs for _ in occurrences(text, old)) != 1:
            raise ValueError(f'原文字在正文中缺失或不唯一：{old!r}')
        matches = [(segment, offset) for segment in segments
                   for offset in occurrences(''.join(node[2] for node in segment), old)]
        if len(matches) != 1:
            raise ValueError(f'原文字位于受保护内容、跨边界或不能唯一定位：{old!r}')
        segment, begin = matches[0]
        end = begin + len(old)
        offset = used = 0
        for node in segment:
            text = node[2]
            left = max(0, begin - offset)
            right = min(len(text), end - offset)
            offset += len(text)
            if left >= right:
                continue
            # Keep each fragment in its original run when possible. An expansion
            # takes the formatting of the last character of the original phrase.
            portion = new[used:] if offset >= end else new[used:used + right - left]
            used += len(portion)
            per_node[node].append((left, right, portion))
    return per_node


def apply_edits(xml, per_node):
    replacements = []
    for (start, end, original), modifications in sorted(per_node.items()):
        raw = xml[start:end]
        boundaries = raw_boundaries(raw, original)
        pieces, visible, last = [], [], 0
        for left, right, replacement in sorted(modifications):
            if left < last:
                raise ValueError('同一批修改中有重叠的原文范围。')
            pieces.extend((raw[boundaries[last]:boundaries[left]], encode_text(replacement)))
            visible.extend((original[last:left], replacement))
            last = right
        pieces.append(raw[boundaries[last]:])
        visible.append(original[last:])
        new_text = ''.join(visible)
        opening = start_tag_offset(xml, start)
        tag = xml[opening:start]
        if new_text[:1].isspace() or new_text[-1:].isspace():
            tag = space_attribute(tag, True)
        replacements.append((opening, end, tag + b''.join(pieces)))
    result, last = [], 0
    for opening, end, replacement in replacements:
        result.extend((xml[last:opening], replacement))
        last = end
    result.append(xml[last:])
    return b''.join(result)


def edit_document(source, output, edits):
    if os.path.normcase(os.path.realpath(source)) == os.path.normcase(os.path.realpath(output)):
        raise ValueError('输出必须是新文件，请保留原稿。')
    with new_docx_output(output) as staged:
        with ZipFile(source) as original:
            names = archive_names(original)
            if any(name.lower().startswith('_xmlsignatures/') for name in names):
                raise ValueError('修改会使文档数字签名失效。')
            xml = original.read(MAIN)
            segments, _ = scan_story(xml)
            changed = apply_edits(xml, plan_edits(segments, paragraph_texts(xml), edits))
            with ZipFile(staged, 'w') as target:
                target.comment = original.comment
                for info in original.infolist():
                    if info.filename == MAIN:
                        target.writestr(copy(info), changed)
                    else:
                        with original.open(info) as reader, target.open(copy(info), 'w') as writer:
                            shutil.copyfileobj(reader, writer, 256 * 1024)
        result = verify_documents(source, staged)
    return result


def read_edits(args):
    if args.edits is not None:
        if args.old is not None or args.new is not None:
            raise ValueError('--edits 与 --old/--new 只能选用一组。')
        rows = json.loads(Path(args.edits).read_text(encoding='utf-8-sig'))
        if not isinstance(rows, list) or not rows or any(not isinstance(row, dict) or set(row) != {'old', 'new'} for row in rows):
            raise ValueError('--edits 文件应为非空 JSON 数组，每项包含 old 和 new。')
        edits = [(row['old'], row['new']) for row in rows]
    else:
        edits = [(args.old, args.new)]
    for old, new in edits:
        if not isinstance(old, str) or not old or not isinstance(new, str):
            raise ValueError('每项修改都需要非空 --old 和字符串 --new。')
        if any(ord(c) < 32 or 0xd800 <= ord(c) <= 0xdfff or ord(c) in (0xfffe, 0xffff) for c in old + new):
            raise ValueError('仅支持同段普通文字，不能插入控制字符。')
        if old == new:
            raise ValueError('原文和新文相同。')
    return edits


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest='command', required=True)
    edit = commands.add_parser('edit', help='在新副本上替换唯一的普通正文文字')
    edit.add_argument('source', type=Path)
    edit.add_argument('--out', type=Path, required=True)
    edit.add_argument('--old')
    edit.add_argument('--new')
    edit.add_argument('--edits', metavar='JSON_FILE', help='UTF-8 JSON 数组，每项含 old 与 new，按原稿定位')
    verify = commands.add_parser('verify', help='严格核验仅修改正文文字的两个 DOCX')
    verify.add_argument('source', type=Path)
    verify.add_argument('candidate', type=Path)
    args = parser.parse_args()
    try:
        if args.command == 'edit':
            count, parts = edit_document(args.source, args.out, read_edits(args))
            print(f'已生成 {args.out}')
        else:
            count, parts = verify_documents(args.source, args.candidate)
        print(f'PASS：主正文的 {count} 个受保护对象与原始结构匹配，其他 {parts} 个部件内容逐字节一致。')
        if args.command == 'verify':
            print('本校验面向局部文字编辑；引用是否仍支撑改写后的语句、加载项能否刷新，需要单独核实。')
    except (OSError, ValueError, KeyError, BadZipFile, ET.ParseError, RuntimeError, NotImplementedError) as error:
        print(f'失败：{error}', file=sys.stderr)
        return 1
    return 0


if __name__ == '__main__':
    sys.exit(main())
