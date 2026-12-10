"""Locate original Word XML bytes for local edits without reserializing the package."""
from dataclasses import dataclass
from xml.etree import ElementTree as ET
from xml.parsers import expat
import re

from field_scan import scan_story, _opening_end
from protect_citation_fields import raw_boundaries, space_attribute
from build_ne_docx import normalize_uid

W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
FIELD=re.compile(r'^\s*ADDIN\s+NE\.Ref\.(\{[0-9a-fA-F-]{36}\})',re.I)


class Part:
    def __init__(self,data):
        if b'\0' in data or b'<!DOCTYPE' in data:
            raise ValueError('Only UTF-8 Word XML is supported')
        self.xml=data
        self.root=ET.fromstring(data)
        sequence=iter(self.root.iter())
        self.spans={}
        self.parent={child:n for n in self.root.iter() for child in n}
        stack=[]
        parser=expat.ParserCreate()

        def start(name,attrs):
            node=next(sequence)
            begin=parser.CurrentByteIndex
            inner=_opening_end(data,begin)
            stack.append((node,begin,inner))

        def end(name):
            node,begin,inner=stack.pop()
            stop=inner if data[inner-2:inner]==b'/>' else data.index(b'>',parser.CurrentByteIndex)+1
            self.spans[node]=(begin,inner,stop)

        def unsupported(*args):
            raise ValueError('DOCTYPE in Word XML')
        parser.StartDoctypeDeclHandler=unsupported
        parser.StartElementHandler=start
        parser.EndElementHandler=end
        parser.Parse(data,True)

    def bytes(self,node):
        begin,_,end=self.spans[node]
        return self.xml[begin:end]

    def resolve(self,path):
        n=self.root
        for i in path: n=n[i]
        return n


@dataclass
class ReferenceField:
    guid:str
    code:str
    begin:int
    end:int
    editable:bool
    paragraph:int


class Body(Part):
    def __init__(self,data):
        self.groups,records=scan_story(data)
        super().__init__(data)
        if self.root.tag!=W+'document':
            raise ValueError('Expected a transitional Word DOCX')
        self.text_nodes={span[1]:node for node,span in self.spans.items() if node.tag==W+'t'}
        self.fields=[]
        self.intervals=[]
        for kind,story,p,start_path,_,end_path,_ in records:
            first=self.resolve(start_path)
            last=self.resolve(end_path)
            if kind=='complex':
                first=self.parent[first]
                last=self.parent[last]
            begin=self.spans[first][0]
            end=self.spans[last][2]
            self.intervals.append((begin,end,kind))
            if kind not in ('complex','simple'): continue
            parent=self.parent[first]
            same_parent=self.parent[last] is parent
            if kind=='simple':
                code=first.get(W+'instr','')
                clean=all(child.tag in {W+'r',W+'rPr',W+'t'} or self.parent[child].tag==W+'rPr'
                          for child in first.iter() if child is not first)
            elif same_parent:
                children=list(parent)
                runs=children[children.index(first):children.index(last)+1]
                code=''.join(n.text or '' for r in runs for n in r.iter(W+'instrText'))
                clean=all(r.tag==W+'r' and all(n.tag in {W+'rPr',W+'fldChar',W+'instrText',W+'t'} for n in r) for r in runs)
                clean=clean and all(n.tag in {W+'rPr',W+'fldChar'} for r in (first,last) for n in r)
            else:
                continue  # Cross-paragraph fields are protected by scan_story.
            match=FIELD.match(code)
            if not match: continue
            anc=parent
            while anc is not self.root:
                clean=clean and anc.tag in {W+'p',W+'body',W+'tbl',W+'tr',W+'tc'}
                anc=self.parent[anc]
            self.fields.append(ReferenceField(normalize_uid(match[1]),code,begin,end,
                                              clean and not story and parent.tag==W+'p',p))
        # Overlapping fields, bookmark/annotation ranges and unpaired structural
        # edits must never be erased when deleting or replacing a citation.
        for f in self.fields:
            for start,end,kind in self.intervals:
                if start>=f.end or end<=f.begin or (start,end)==(f.begin,f.end): continue
                if kind in ('complex','simple') or not (start<=f.begin and f.end<=end):
                    f.editable=False

    def text_changes(self,ops):
        """Queue replacements against original coordinates, including split text runs."""
        changes={}
        for op,field in ops:
            needle=op.get('anchor')
            if not isinstance(needle,str) or not needle: raise ValueError('Expected a nonempty anchor')
            hits=[]
            for group in self.groups:
                text=''.join(n[2] for n in group)
                at=text.find(needle)
                while at>=0:
                    hits.append((group,at))
                    at=text.find(needle,at+1)
            occurrence=op.get('occurrence')
            if occurrence is None and len(hits)!=1:
                raise ValueError(f'Anchor {needle!r} has {len(hits)} eligible matches; specify occurrence')
            index=1 if occurrence is None else occurrence
            if type(index)!=int or index<1 or index>len(hits): raise ValueError('Invalid anchor occurrence')
            group,begin=hits[index-1]
            end=begin+len(needle)
            offset=0
            for start,stop,value in group:
                left=max(begin-offset,0)
                right=min(end-offset,len(value))
                offset+=len(value)
                if left>=right: continue
                if op['action']=='insert':
                    pos=op.get('position','after')
                    if pos not in ('before','after'): raise ValueError('Expected before or after')
                    if pos=='before' and offset-len(value)+left==begin:
                        changes.setdefault(start,[]).append((left,left,field))
                    if pos=='after' and offset-len(value)+right==end:
                        changes.setdefault(start,[]).append((right,right,field))
                else:
                    add=field if offset-len(value)+left==begin else b''
                    changes.setdefault(start,[]).append((left,right,add))
        patches=[]
        for start,ops_here in changes.items():
            node=self.text_nodes[start]
            run=self.parent[node]
            open_pos,_,stop=self.spans[node]
            raw=self.xml[start:self.xml.rindex(b'<',start,stop)]
            bounds=raw_boundaries(raw,node.text or '')
            r_open,r_inner,_=self.spans[run]
            rpr=run.find(W+'rPr')
            props=b'' if rpr is None else self.bytes(rpr)
            t_open=space_attribute(self.xml[open_pos:start],True)
            run_name=re.match(rb'<([^\s/>]+)',self.xml[r_open:r_inner])[1]
            text_name=re.match(rb'<([^\s/>]+)',t_open)[1]
            text_end=b'</'+text_name+b'>'
            run_end=b'</'+run_name+b'>'
            data=[t_open]
            cursor=0
            previous=None
            for left,right,field in sorted(ops_here,key=lambda o:(o[0],o[1])):
                if left<cursor or previous==left: raise ValueError('Overlapping anchors in plan')
                data.append(raw[bounds[cursor]:bounds[left]])
                if field:
                    data.extend((text_end,run_end,field,self.xml[r_open:r_inner],props,t_open))
                cursor=right
                previous=left
            data.extend((raw[bounds[cursor]:],text_end))
            patches.append((open_pos,stop,b''.join(data)))
        return patches


def patch(data,changes):
    cursor=0
    output=[]
    for start,end,new in sorted(changes,key=lambda c:c[0]):
        if start<cursor: raise ValueError('Overlapping document changes')
        output.extend((data[cursor:start],new))
        cursor=end
    return b''.join(output)+data[cursor:]

