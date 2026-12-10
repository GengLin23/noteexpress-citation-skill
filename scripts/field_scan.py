"""Locate editable UTF-8 Word text without flattening fields or other protected markup."""

from dataclasses import dataclass, field
from hashlib import sha256
from xml.parsers import expat


_WORD = {
    'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'http://purl.oclc.org/ooxml/wordprocessingml/main',
}
_MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
_ROOTS = {'w:document', 'w:hdr', 'w:ftr', 'w:footnotes', 'w:endnotes', 'w:comments', 'w:glossaryDocument'}
_STORIES = {'w:footnote', 'w:endnote', 'w:comment', 'w:txbxContent', 'w:docPartBody', 'mc:Choice', 'mc:Fallback'}
_BLOCK_PATH = {'w:document', 'w:body', 'w:tbl', 'w:tr', 'w:tc'}
_RANGES = {
    'w:bookmark', 'w:commentRange', 'w:perm', 'w:moveFromRange', 'w:moveToRange',
    'w:customXmlInsRange', 'w:customXmlDelRange', 'w:customXmlMoveFromRange', 'w:customXmlMoveToRange',
}


def _name(expanded):
    ns, sep, local = expanded.rpartition(' ')
    if sep and ns in _WORD:
        return 'w:' + local
    if ns == _MC:
        return 'mc:' + local
    # A foreign name can never equal one of our recognized w:... names.
    return expanded


def _opening_end(data, offset):
    """Expat supplies the tag start. A quoted attribute may itself contain >."""
    pos = offset + 1
    quote = None
    while pos < len(data):
        ch = data[pos]
        pos += 1
        if quote is not None:
            if ch == quote:
                quote = None
        elif ch in (34, 39):
            quote = ch
        elif ch == 62:
            return pos
    raise ValueError('Unterminated XML tag')


@dataclass
class _Element:
    name: str
    path: tuple
    start: int
    content_start: int
    empty: bool
    children: int = 0
    paragraph: int = -1
    eligible: bool = False
    text: list = field(default_factory=list)
    nodes: list = field(default_factory=list)
    finishes: list = field(default_factory=list)
    simple: object = None


@dataclass
class _Region:
    number: int
    kind: str
    start: int
    path: tuple
    paragraph: int
    separated: bool = False


@dataclass
class _Story:
    path: tuple
    count: int = 0
    simple: int = 0
    complex: list = field(default_factory=list)
    ranges: dict = field(default_factory=dict)
    bookmarks: set = field(default_factory=set)


def scan_story(data):
    """Return (editable groups, protected fingerprints). Raise ValueError on unsafe XML.

    Each group is a sequence of adjacent, isolated ordinary text nodes. A node
    is (start, end, decoded_text); [start:end] covers the original inner bytes.
    Only main-body paragraphs and table cells can contribute editable text.
    Field/bookmark fingerprints include source order, both structural paths
    and exact source bytes, so changed text lengths outside them are harmless.
    """
    if not isinstance(data, bytes) or b'\x00' in data:
        raise ValueError('Expected UTF-8 OOXML bytes')
    parser = expat.ParserCreate(namespace_separator=' ')
    elements = []
    stories = []
    runs = []
    groups = []
    current = []
    records = []

    def split():
        if current:
            groups.append(current.copy())
            current.clear()

    def region(kind, element, start=None):
        result = _Region(len(records), kind, element.start if start is None else start,
                         element.path, element.paragraph)
        records.append(None)
        return result

    def finish(item, element, end):
        records[item.number] = (item.kind, stories[-1].path, item.paragraph, item.path,
                                element.paragraph, element.path,
                                sha256(memoryview(data)[item.start:end]).hexdigest())

    def start(expanded, attrs):
        name = _name(expanded)
        parent = elements[-1] if elements else None
        if parent is None and name not in _ROOTS:
            raise ValueError('Unsupported Word story root: ' + name)
        path = parent.path + (parent.children,) if parent is not None else ()
        if parent is not None:
            parent.children += 1
        pos = parser.CurrentByteIndex
        content_start = _opening_end(data, pos)
        el = _Element(name, path, pos, content_start, data[content_start - 2] == 47)
        if parent is None or name in _STORIES:
            stories.append(_Story(path))
            split()
        else:
            el.paragraph = parent.paragraph
        story = stories[-1]
        if name == 'w:p':
            split()
            el.paragraph = story.count
            story.count += 1
        if parent and parent.name == 'w:p' and name != 'w:r':
            split()
        if runs and parent:
            if (parent.name == 'w:r' and name not in {'w:t', 'w:rPr'}) or parent.name == 'w:t':
                runs[-1].eligible = False
            if name in {'w:vanish', 'w:specVanish', 'w:webHidden', 'w:rPrChange'}:
                runs[-1].eligible = False
        if name == 'w:r':
            el.eligible = (parent is not None and parent.name == 'w:p' and len(elements) >= 3
                           and elements[0].name == 'w:document' and elements[1].name == 'w:body'
                           and all(e.name in _BLOCK_PATH for e in elements[:-1])
                           and not (story.complex or story.simple or story.ranges))
            runs.append(el)
        elif name == 'w:t' and runs and parent is runs[-1]:
            el.eligible = runs[-1].eligible and not el.empty
        elif name == 'w:fldSimple':
            el.simple = (region('simple', el), tuple(f.number for f in story.complex))
            story.simple += 1
        elif name == 'w:fldChar':
            if parent is None or parent.name != 'w:r':
                raise ValueError('Field marker outside a Word run')
            wattrs = {_name(k): v for k, v in attrs.items()}
            marker = wattrs.get('w:fldCharType')
            if marker == 'begin':
                story.complex.append(region('complex', el, parent.start))
            elif marker == 'separate' and story.complex and not story.complex[-1].separated:
                story.complex[-1].separated = True
            elif marker == 'end' and story.complex:
                # Include formatting and the run that encloses the last marker.
                parent.finishes.append((story.complex.pop(), el))
            else:
                raise ValueError('Unmatched, duplicate, or unknown Word field marker: ' + str(marker))
        elif name in {'w:instrText', 'w:delInstrText'} and not story.complex:
            raise ValueError('Field instruction outside a complex field')
        elif name.endswith(('Start', 'End')):
            suffix = 'Start' if name.endswith('Start') else 'End'
            kind = name[:-len(suffix)]
            if kind in _RANGES:
                attrs = {_name(k): v for k, v in attrs.items()}
                key = (kind, attrs.get('w:id'))
                if key[1] is None:
                    raise ValueError('Missing Word range ID: ' + kind)
                if suffix == 'Start':
                    if key in story.ranges or (kind == 'w:bookmark' and key in story.bookmarks):
                        raise ValueError('Duplicate Word range ID: ' + str(key))
                    if kind == 'w:bookmark':
                        story.bookmarks.add(key)
                    story.ranges[key] = region(kind, el)
                else:
                    if key not in story.ranges:
                        raise ValueError('Unmatched end of Word range: ' + str(key))
                    el.finishes.append((story.ranges.pop(key), el))
        elements.append(el)

    def end(_):
        el = elements.pop()
        story = stories[-1]
        close = parser.CurrentByteIndex
        stop = el.content_start if el.empty else data.index(b'>', close) + 1
        if el.simple is not None:
            item, enclosing = el.simple
            if tuple(f.number for f in story.complex) != enclosing:
                raise ValueError('Crossed simple and complex field boundaries')
            finish(item, el, stop)
            story.simple -= 1
        for item, last_marker in el.finishes:
            finish(item, last_marker, stop)
        if el.name == 'w:t' and el.eligible and runs:
            runs[-1].nodes.append((el.content_start, close, ''.join(el.text)))
        elif el.name == 'w:r':
            runs.pop()
            if el.eligible and el.nodes:
                current.extend(el.nodes)
            else:
                split()
        elif el.name == 'w:p':
            split()
        if not elements or el.name in _STORIES:
            if story.complex or story.simple or story.ranges:
                raise ValueError('Unclosed Word field, bookmark, or protected range in story')
            stories.pop()
            split()

    def characters(text):
        if elements and elements[-1].name == 'w:t' and elements[-1].eligible:
            elements[-1].text.append(text)

    def opaque(*_):
        if runs:
            runs[-1].eligible = False
        split()

    def reject_doctype(*_):
        raise ValueError('Word XML with a DTD is unsupported')

    def declaration(version, encoding, standalone):
        if encoding and encoding.lower() not in {'utf-8', 'utf8'}:
            raise ValueError('Only UTF-8 Word XML is supported')

    parser.XmlDeclHandler = declaration
    parser.StartDoctypeDeclHandler = reject_doctype
    parser.StartElementHandler = start
    parser.EndElementHandler = end
    parser.CharacterDataHandler = characters
    parser.CommentHandler = opaque
    parser.ProcessingInstructionHandler = opaque
    parser.StartCdataSectionHandler = opaque
    try:
        parser.Parse(data, True)
    except expat.ExpatError as exc:
        raise ValueError('Invalid Word XML: ' + str(exc)) from exc
    return groups, tuple(records)
