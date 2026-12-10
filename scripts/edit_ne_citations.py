"""Plan and apply native NoteExpress citation edits to a new copy of a DOCX."""
import argparse
from collections import Counter
from copy import copy, deepcopy
import hashlib
import json
from pathlib import Path
import re
import shutil
import sys
from xml.etree import ElementTree as ET
from zipfile import ZipFile, BadZipFile

from build_ne_docx import (BuildError, build_citation_xml, field_code, field_runs,
                           library_dbuid, make_field_guid, normalize_reference, normalize_uid, unwrap_refs)
from citation_document import Body, Part, W, patch
from match_references import numbered
from new_docx_output import new_docx_output
from protect_citation_fields import MAIN, archive_names

SETTINGS='word/settings.xml'
MARKER=re.compile(r'[\[［](\d+(?:\s*[-–—,，、]\s*\d+)*)[\]］]')
HEADER={'参考文献','references','bibliography','引用文献'}
NS=W[1:-1]


def text_of(p):
    return ''.join(t.text or '' for t in p.iter(W+'t')).strip()


def signature(xml):
    return hashlib.sha256(xml).hexdigest()


def runs(code):
    # Each inserted run declares its own prefix so the host may use any prefix.
    return field_runs(code).replace('<w:r>',f'<w:r xmlns:w="{NS}">').encode()


def plain_bibliography(body):
    children=list(body.root.find(W+'body'))
    headings=[i for i,p in enumerate(children) if p.tag==W+'p' and text_of(p).casefold() in HEADER]
    if len(headings)!=1: raise ValueError('Expected one plain 参考文献 / References heading')
    heading=children[headings[0]]
    def plain(p):
        return (all(n.tag in {W+'pPr',W+'r'} for n in p)
                and all(n.tag in {W+'rPr',W+'t'} for r in p.findall(W+'r') for n in r))
    if not plain(heading):
        raise ValueError('Bibliography heading contains protected objects; use a custom plan')
    refs=[]
    for p in children[headings[0]+1:]:
        if p.tag!=W+'p': break
        text=text_of(p)
        if not text and not refs and plain(p): continue
        entry=numbered(text)
        if not entry: break
        if not plain(p):
            raise ValueError('Bibliography contains protected objects; specify an explicit conversion plan')
        refs.append((p,*entry))
    if not refs or len({r[1] for r in refs})!=len(refs):
        raise ValueError('Missing or duplicate numbered bibliography entries')
    return heading,refs


def marker_keys(text):
    keys=[]
    for part in re.split(r'[,，、]',text):
        ends=re.split(r'[-–—]',part.strip())
        if len(ends)>2: raise ValueError('Invalid citation range')
        first,last=int(ends[0]),int(ends[-1])
        if first<1 or last<first or last-first>1000: raise ValueError('Invalid citation range')
        keys.extend(str(i) for i in range(first,last+1))
    return keys


def prepare(body):
    heading,refs=plain_bibliography(body)
    keys={key for p,key,raw in refs}
    operations=[]
    counts=Counter()
    for g in body.groups:
        if g[0][0]>=body.spans[heading][0]: continue
        for m in MARKER.finditer(''.join(n[2] for n in g)):
            anchor=m[0]
            ids=marker_keys(m[1])
            counts[anchor]+=1
            operations.append(dict(action='convert',anchor=anchor,occurrence=counts[anchor],keys=ids))
            if not set(ids)<=keys: raise ValueError(f'{anchor} contains a missing bibliography number')
    if not operations: raise ValueError('No eligible numbered body markers')
    used={key for op in operations for key in op['keys']}
    notes=[]
    if used==keys:
        operations.append({'action':'bibliography','keys':[k for _,k,_ in refs]})
    else:
        notes.append('Uncited entries remain: '+', '.join(sorted(keys-used))+
                     '. Original bibliography is preserved. Resolve before refreshing.')
    return {'source_body_sha256':signature(body.xml),'references':[dict(key=k,raw=r) for _,k,r in refs],
            'operations':operations,'notes':notes}


class References:
    def __init__(self,path):
        self.by_uid={}
        self.keys={}
        if path is None: return
        obj=json.loads(path.read_text(encoding='utf-8-sig'))
        for key,value in unwrap_refs(obj).items():
            ref=normalize_reference(key,value,library_dbuid(obj))
            if not ref.get('dbuid') or not ref.get('title'):
                raise ValueError('Each selected reference needs its title, UID and library DBUID')
            if ref['uid']!=normalize_uid(key) or ref['uid'] in self.by_uid:
                raise ValueError('Inconsistent or duplicate record UID')
            self.by_uid[ref['uid']]=ref
        dbs={ref['dbuid'] for ref in self.by_uid.values()}
        if len(dbs)>1 or (dbs and library_dbuid(obj) and normalize_uid(library_dbuid(obj)) not in dbs):
            raise ValueError('Reference snapshot must belong to the selected library')
        if isinstance(obj,dict):
            rows=obj.get('matches',[])
            if len({str(r['key']) for r in rows})!=len(rows): raise ValueError('Duplicate reference mapping')
            self.keys={str(row['key']):normalize_uid(row['uid']) for row in rows if row['status']=='matched'}

    def payload(self,op):
        if ('keys' in op)==('uids' in op): raise ValueError('Specify either keys or uids')
        ids=op.get('keys',op.get('uids'))
        if not isinstance(ids,list) or not ids: raise ValueError('Expected a nonempty reference list')
        uids=[self.keys[str(i)] for i in ids] if 'keys' in op else [normalize_uid(i) for i in ids]
        if len(set(uids))!=len(uids): raise ValueError('Duplicate reference in citation cluster')
        cluster={'uids':uids,'pages':'','prefix':'','suffix':''}
        return ET.fromstring(build_citation_xml(cluster,self.by_uid))


def options(payload,op):
    groups=payload.findall('Group')
    if not groups: raise ValueError('Empty citation')
    for key,group,tag in [('prefix',groups[0],'Prefix'),('suffix',groups[-1],'Suffix')]:
        if key not in op: continue
        for g in groups:
            old=g.find(tag)
            if old is not None: g.remove(old)
        if op[key]:
            node=ET.Element(tag)
            node.text=op[key]
            group.insert(0,node)
    if 'pages' in op:
        pages=op['pages']
        if isinstance(pages,str):
            if len(groups)!=1: raise ValueError('For a cluster, specify pages as a UID-to-pages object')
            pages={groups[0].findtext('References/Item/UID'):pages}
        if not isinstance(pages,dict): raise ValueError('Invalid pages')
        items={normalize_uid(g.findtext('References/Item/UID')):g.find('References/Item') for g in groups}
        for uid,value in pages.items():
            item=items[normalize_uid(uid)]
            extra=item.find('Extra')
            if extra is None: extra=ET.SubElement(item,'Extra')
            page=extra.find('CitPages')
            if value:
                if page is None: page=ET.SubElement(extra,'CitPages')
                page.text=value
            elif page is not None: extra.remove(page)
    xml=ET.tostring(payload,encoding='unicode',short_empty_elements=False)
    if '\n' in xml or '\r' in xml: raise ValueError('Unexpected line break in citation data')
    return xml


def original_payload(f,variables):
    key=('ne.ref'+f.guid).casefold()
    value=variables.get(key,f.code)
    start=value.find('<Citation')
    end=value.rfind('</Citation>')
    if start<0 or end<start: raise ValueError('Cannot resolve existing field data for '+f.guid)
    payload=ET.fromstring(value[start:end+11])
    if payload.tag!='Citation': raise ValueError('Unexpected field data')
    return payload


def replace_payload(old,new):
    """Keep cluster affixes and locators for references that remain in the cluster."""
    for where,tag in ((0,'Prefix'),(-1,'Suffix')):
        previous=old.findall('Group')[where].find(tag)
        if previous is not None:
            new.findall('Group')[where].insert(0,deepcopy(previous))
    locators={}
    for item in old.findall('./Group/References/Item'):
        pages=item.find('Extra/CitPages')
        if pages is not None:
            locators[normalize_uid(item.findtext('UID'))]=pages
    for item in new.findall('./Group/References/Item'):
        uid=normalize_uid(item.findtext('UID'))
        if uid in locators:
            ext=item.find('Extra')
            if ext is None: ext=ET.SubElement(item,'Extra')
            old_pages=ext.find('CitPages')
            if old_pages is not None: ext.remove(old_pages)
            ext.append(deepcopy(locators[uid]))
    return new


def variable_index(part):
    values={}
    if part:
        for n in part.root.iter(W+'docVar'):
            name=n.get(W+'name','').strip().casefold()
            if name in values and ('ne.ref' in name or 'ne.cacheref' in name): raise ValueError('Duplicate NE variable')
            values[name]=n.get(W+'val','')
    return values


def change_parts(archive,plan,refs):
    names=archive_names(archive)
    if any(n.lower().startswith('_xmlsignatures/') for n in names): raise ValueError('Signed DOCX')
    body=Body(archive.read(MAIN))
    if plan.get('source_body_sha256',signature(body.xml))!=signature(body.xml):
        raise ValueError('Plan is for a different document revision')
    settings=Part(archive.read(SETTINGS)) if SETTINGS in names else None
    variables=variable_index(settings)
    changed_vars=set()
    patches=[]
    anchors=[]
    touched=set()
    operations=plan.get('operations')
    if not isinstance(operations,list) or not operations: raise ValueError('Empty operation list')
    def take_field(raw_guid):
        guid=normalize_uid(raw_guid)
        found=[f for f in body.fields if f.guid==guid]
        if len(found)!=1 or not found[0].editable or guid in touched:
            raise ValueError('Missing, repeated or protected citation: '+guid)
        touched.add(guid)
        changed_vars.update([('ne.ref'+guid).casefold(),('addin ne.cacheref.'+guid).casefold()])
        return found[0]

    options_by_action={
        'insert':{'anchor','position','occurrence','keys','uids','pages','prefix','suffix'},
        'convert':{'anchor','occurrence','keys','uids','pages','prefix','suffix'},
        'bibliography':{'keys'},
        'replace':{'guid','keys','uids','pages','prefix','suffix'},
        'merge':{'guid','keys','uids','from_guids','pages','prefix','suffix'},
        'properties':{'guid','pages','prefix','suffix'},
        'delete':{'guid'},
    }
    for op in operations:
        act=op['action']
        if act not in options_by_action or set(op)-{'action'}-options_by_action[act]:
            raise ValueError(f'Unknown action or option in {act}')
        if act=='properties' and not any(k in op for k in ('pages','prefix','suffix')):
            raise ValueError('No citation properties specified')
        if act=='bibliography':
            if any('addin ne.bib' in (n.text or '').lower() for n in body.root.iter(W+'instrText')) or any(
                    'addin ne.bib' in n.get(W+'instr','').lower() for n in body.root.iter(W+'fldSimple')):
                raise ValueError('Existing NE bibliography; refresh it in the plugin')
            heading,entries=plain_bibliography(body)
            if [k for _,k,_ in entries]!=list(map(str,op['keys'])): raise ValueError('Bibliography range differs from plan')
            converted={str(key) for row in operations if row['action']=='convert' for key in row.get('keys',[])}
            if not set(map(str,op['keys']))<=converted:
                raise ValueError('Uncited bibliography entries would be lost')
            # Native Quick Format supplies a style-specific heading, so include
            # the existing plain heading and avoid a second one on refresh.
            start=body.spans[heading.find(W+'r')][0]
            end=body.spans[entries[-1][0].findall(W+'r')[-1]][2]
            if any(a<end and b>start for a,b,_ in body.intervals):
                raise ValueError('Protected range intersects bibliography')
            bib=runs(' ADDIN NE.Bib')
            head,rest=bib.split(b'<w:t xml:space="preserve">[?]</w:t>')
            # Split at complete runs; preserve original entry text, paragraphs and appendix.
            head=head[:head.rfind(b'<w:r ')]
            tail=rest[rest.index(b'</w:r>')+len(b'</w:r>'):]
            patches.append((start,end,head+body.xml[start:end]+tail))
            continue
        if act in ('insert','convert'):
            data=options(refs.payload(op),op)
            anchors.append((op,runs(field_code(make_field_guid(),data))))
            continue
        if act not in ('delete','replace','merge','properties'): raise ValueError(f'Unknown action {act}')
        f=take_field(op['guid'])
        guid=f.guid
        new=b''
        if act!='delete':
            payload=original_payload(f,variables)
            if act=='replace':
                payload=replace_payload(payload,refs.payload(op))
            if act=='merge':
                if 'from_guids' in op:
                    ids=op['from_guids']
                    if not isinstance(ids,list) or not ids or 'keys' in op or 'uids' in op:
                        raise ValueError('Supply source field GUIDs or new references, not both')
                    extra=ET.Element('Citation')
                    for source_guid in ids:
                        source=take_field(source_guid)
                        data=original_payload(source,variables)
                        for group in data.findall('Group'):
                            for tag in ('Prefix','Suffix'):
                                node=group.find(tag)
                                if node is not None and node.text and tag.lower() not in op:
                                    raise ValueError(f'Specify the merged {tag.lower()} explicitly')
                        extra.extend(data.findall('Group'))
                        patches.append((source.begin,source.end,b''))
                else:
                    extra=refs.payload(op)
                previous={normalize_uid(n.text) for n in payload.findall('./Group/References/Item/UID')}
                for item in extra.findall('./Group/References/Item/UID'):
                    uid=normalize_uid(item.text)
                    if uid in previous: raise ValueError('Reference already in the merged cluster')
                    previous.add(uid)
                old_suffix=payload[-1].find('Suffix')
                if old_suffix is not None:
                    payload[-1].remove(old_suffix)
                    extra[-1].insert(0,old_suffix)
                payload.extend(list(extra))
            new=runs(field_code(guid,options(payload,op)))
        patches.append((f.begin,f.end,new))
    patches.extend(body.text_changes(anchors))
    xml=patch(body.xml,patches)
    Body(xml)  # A malformed result must never be published.
    result={MAIN:xml}
    if settings and changed_vars:
        removals=[]
        for n in settings.root.iter(W+'docVar'):
            if n.get(W+'name','').strip().casefold() in changed_vars:
                begin,_,end=settings.spans[n]
                removals.append((begin,end,b''))
        if removals:
            # A duplicate GUID in another story cannot safely share a removed variable.
            for name in names:
                if name!=MAIN and re.match(r'word/(?:header|footer|footnotes|endnotes|comments).*\.xml$',name):
                    content=ET.fromstring(archive.read(name))
                    codes=''.join(n.text or '' for n in content.iter(W+'instrText'))
                    codes+=' '.join(n.get(W+'instr','') for n in content.iter(W+'fldSimple'))
                    if any(guid.casefold() in codes.casefold() for guid in touched):
                        raise ValueError('Citation GUID shared across Word stories')
            result[SETTINGS]=patch(settings.xml,removals)
    return result


def apply(source,out,plan,refs=None):
    with new_docx_output(out) as temp:
        with ZipFile(source) as archive:
            parts=change_parts(archive,plan,References(refs))
            with ZipFile(temp,'w') as target:
                target.comment=archive.comment
                for info in archive.infolist():
                    if info.filename in parts:
                        target.writestr(copy(info),parts[info.filename])
                    else:
                        with archive.open(info) as src,target.open(copy(info),'w') as dest:
                            shutil.copyfileobj(src,dest)
        with ZipFile(temp) as saved:
            if saved.testzip(): raise ValueError('Invalid output ZIP')


def main():
    p=argparse.ArgumentParser(description=__doc__)
    sub=p.add_subparsers(dest='command',required=True)
    for command in ('list','prepare','apply'):
        cmd=sub.add_parser(command)
        cmd.add_argument('source',type=Path)
        if command!='list': cmd.add_argument('--out',type=Path,required=True)
        if command=='apply':
            cmd.add_argument('--plan',type=Path,required=True)
            cmd.add_argument('--refs',type=Path)
    a=p.parse_args()
    try:
        if a.command=='apply':
            apply(a.source,a.out,json.loads(a.plan.read_text(encoding='utf-8-sig')),a.refs)
        else:
            with ZipFile(a.source) as z:
                body=Body(z.read(MAIN))
                if a.command=='list':
                    settings=Part(z.read(SETTINGS)) if SETTINGS in z.namelist() else None
                    vars_=variable_index(settings)
                    for f in body.fields:
                        try: uids=[n.text for n in original_payload(f,vars_).findall('./Group/References/Item/UID')]
                        except ValueError: uids=None
                        print(json.dumps(dict(guid=f.guid,paragraph=f.paragraph+1,editable=f.editable,uids=uids),ensure_ascii=False))
                else:
                    plan=prepare(body)
                    with new_docx_output(a.out) as t:
                        t.write_text(json.dumps(plan,ensure_ascii=False,indent=2),encoding='utf8')
    except (OSError,ValueError,KeyError,TypeError,ET.ParseError,BadZipFile,BuildError) as e:
        print(str(e),file=sys.stderr); return 1
    return 0

if __name__=='__main__':
    sys.exit(main())

