"""Match bibliographic descriptions to real references from one NoteExpress library."""
import argparse
from difflib import SequenceMatcher
import json
from pathlib import Path
import re
import sys
import unicodedata

from build_ne_docx import BuildError, library_dbuid, normalize_reference, normalize_uid, unwrap_refs
from ne_mcp_client import MCP, MCPError
from new_docx_output import new_docx_output

DOI = re.compile(r'10\.\d{4,9}/[^\s<>"，。；]+', re.I)
YEAR = re.compile(r'(?<!\d)(?:18|19|20)\d{2}(?!\d)')
NUMBER = re.compile(r'^\s*(?:\[(\d+)\]|【(\d+)】|(\d+)[.)、])\s*(.+)$')


def norm(value):
    return ''.join(c for c in unicodedata.normalize('NFKC', str(value or '')).casefold() if c.isalnum())


def doi_of(value):
    match = DOI.search(str(value or ''))
    if not match:
        return ''
    doi = match.group().casefold().rstrip('.,;')
    while doi.endswith(')') and doi.count(')') > doi.count('('):
        doi = doi[:-1]
    return doi


def numbered(line):
    match = NUMBER.match(line)
    if match:
        return next(x for x in match.groups()[:3] if x), match[4].strip()
    return None


def read_queries(path):
    value = path.read_text(encoding='utf-8-sig')
    if path.suffix.lower()=='.json':
        rows = json.loads(value)
        if isinstance(rows, dict):
            rows = rows.get('references', rows)
        if isinstance(rows, dict):
            rows = [dict(v if isinstance(v, dict) else {'raw':v}, key=k) for k,v in rows.items()]
    else:
        rows = []
        for line in value.splitlines():
            if line.strip():
                parsed = numbered(line)
                rows.append({'key':parsed[0], 'raw':parsed[1]} if parsed else {'raw':line.strip()})
    if not isinstance(rows, list) or not rows:
        raise ValueError('Expected a nonempty reference list')
    queries = []
    for i,row in enumerate(rows,1):
        row = {'raw':row} if isinstance(row,str) else row
        if not isinstance(row,dict) or not any(row.get(k) for k in ('title','doi','raw')):
            raise ValueError(f'Row {i} needs a DOI, title, or raw reference')
        queries.append(dict(row,key=str(row.get('key',i))))
    if len({q['key'] for q in queries})!=len(queries):
        raise ValueError('Duplicate reference key')
    return queries


def library_status(client):
    lib = client.call('noteexpress_get_server_status',{}).get('current_library') or {}
    return normalize_uid(lib.get('library_id')), int(lib['ref_count'])


def live_records(client,initial):
    records = []
    page = 1
    seen = set()
    while True:
        result = client.call('noteexpress_list_refs',{'category_id':-3,'recursive':True,
            'summary_mode':True,'page':page,'page_size':500})
        batch = result['items']
        for ref in batch:
            uid = normalize_uid(ref['uid'])
            if uid in seen:
                raise ValueError('Library changed during paging; retry')
            seen.add(uid)
            records.append((uid,ref))
        if int(result['total'])!=initial[1]:
            raise ValueError('Active library count changed during matching')
        if len(records)==initial[1]:
            return records
        if not batch or len(records)>initial[1]:
            raise ValueError('Incomplete library page sequence')
        page+=1


def describe(key,raw,db):
    if 'title' in raw and not any(k in raw for k in ('fields','details','extra','template','dbuid')):
        uid=normalize_uid(raw['uid'])
        if uid!=normalize_uid(key): raise ValueError('Reference identity changed')
        return dict(uid=uid,title=str(raw['title'] or ''),author=str(raw.get('author') or ''),
                    year=str(raw.get('year') or '0'),doi=doi_of(raw.get('_doi') or raw.get('doi')),journal='')
    ref=normalize_reference(key,raw,db)
    if ref['uid']!=normalize_uid(key) or ref.get('dbuid')!=db:
        raise ValueError('Reference identity or library mismatch')
    return dict(uid=ref['uid'],title=ref['title'],author=ref['author'],year=str(ref['year']),
                doi=doi_of(ref['details'].get('_doi') or raw.get('_doi') or raw.get('doi')),journal=ref['details'].get('_journal',''))


def match(query,records):
    raw=str(query.get('raw','')).strip()
    raw_norm=norm(raw)
    title_hint=str(query.get('title') or '').strip()
    if not title_hint and raw:
        # Common GB/T entry: authors. Title[J]. Journal, year ... . Ignore
        # initials in the author list by using the final period before [J].
        type_mark=re.search(r'\[(?:J|M|D|C|EB|R|S)(?:/OL)?\]',raw,re.I)
        if type_mark:
            pieces=re.split(r'[.。]\s*',raw[:type_mark.start()])
            title_hint=pieces[-1].strip()
    title=norm(title_hint)
    requested_doi=doi_of(query.get('doi') or raw)
    author=norm(query.get('author'))
    years=set(YEAR.findall(str(query.get('year') or DOI.sub('',raw))))
    candidates=[]
    for ref in records:
        target=norm(ref['title'])
        if not target:
            continue
        same_doi=bool(requested_doi and requested_doi==ref['doi'])
        same_title=title==target or (not query.get('title') and (raw_norm==target or (len(target)>=8 and target in raw_norm)))
        similarity=0.0
        if title and (same_doi or min(len(title),len(target))*2 >= .84*(len(title)+len(target))):
            comp=SequenceMatcher(None,title,target,autojunk=False)
            if comp.quick_ratio()>=.84: similarity=comp.ratio()
        if not (same_doi or same_title or similarity>=0.84):
            continue
        names=[norm(x) for x in re.split(r'[;；]',ref['author']) if norm(x)]
        author_ok=bool(author and any(n==author or (len(author)>=2 and author in n) for n in names))
        raw_author=any(len(n)>=2 and n in raw_norm for n in names)
        year_ok=ref['year'] in years
        conflicts=[]
        if requested_doi and ref['doi'] and not same_doi: conflicts.append('DOI')
        if same_doi and title and not same_title and similarity<0.90: conflicts.append('title')
        if same_doi and raw and not title and norm(raw) not in {norm(requested_doi),norm('https://doi.org/'+requested_doi),norm('doi:'+requested_doi)} and not same_title:
            conflicts.append('raw title unconfirmed')
        if years and ref['year']!='0' and not year_ok: conflicts.append('year')
        if author and names and not author_ok: conflicts.append('author')
        if query.get('journal') and ref['journal'] and norm(query['journal'])!=norm(ref['journal']): conflicts.append('journal')
        fuzzy_ok=similarity>=0.94 and (author_ok or raw_author) and year_ok
        reliable=not conflicts and (same_doi or same_title or fuzzy_ok)
        candidates.append(dict(ref,evidence='doi' if same_doi else 'title' if same_title else 'fuzzy',
                               conflicts=conflicts,reliable=reliable))
    winners=[c for c in candidates if c['reliable']]
    doi_winners=[c for c in winners if c['evidence']=='doi']
    if sum(c['evidence']=='doi' for c in candidates)>1:
        winners=[]
    elif doi_winners:
        winners=doi_winners
    elif len(winners)==1 and any(c['evidence']=='doi' for c in candidates if c not in winners):
        winners=[]
    status='matched' if len(winners)==1 else 'ambiguous' if candidates else 'unmatched'
    return dict(key=query['key'],status=status,uid=winners[0]['uid'] if status=='matched' else None,
                candidates=candidates)


def run(input_path,output,offline=None,client=None):
    queries=read_queries(input_path)
    if offline:
        data=json.loads(offline.read_text(encoding='utf-8-sig'))
        raw=unwrap_refs(data)
        dbs={normalize_uid(r.get('dbuid') or library_dbuid(data)) for r in raw.values()}
        if len(dbs)!=1: raise ValueError('Offline snapshot must identify one DBUID')
        db=dbs.pop()
    else:
        client=client or MCP()
        state=library_status(client)
        db=state[0]
        raw=dict(live_records(client,state))
    raw={normalize_uid(k):r for k,r in raw.items()}
    records=[describe(k,r,db) for k,r in raw.items()]
    rows=[match(q,records) for q in queries]
    selected={}
    for q,row in zip(queries,rows):
        uid=row['uid']
        if not uid: continue
        if uid not in selected:
            full=raw[uid] if offline else client.call('noteexpress_get_ref',{'uid':uid,'main_fields_only':False})
            selected[uid]=dict(full)
            selected[uid].setdefault('dbuid',db)
        if match(q,[describe(uid,selected[uid],db)])['uid']!=uid:
            raise ValueError('Full reference changed since search; retry')
    if not offline and library_status(client)!=state:
        raise ValueError('Active library changed; retry')
    result={'library':{'id':db},'matches':rows,'items':list(selected.values())}
    with new_docx_output(output) as temp:
        temp.write_text(json.dumps(result,ensure_ascii=False,indent=2),encoding='utf-8')
    return result


def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('input',type=Path)
    p.add_argument('--out',type=Path,required=True)
    p.add_argument('--refs',type=Path,help='Optional one-library offline snapshot')
    a=p.parse_args()
    try:
        report=run(a.input,a.out,a.refs)
        print(' '.join(f"{s}={sum(r['status']==s for r in report['matches'])}" for s in ('matched','ambiguous','unmatched')))
    except (ValueError,KeyError,OSError,MCPError,BuildError) as exc:
        print(str(exc),file=sys.stderr); return 1
    return 0

if __name__=='__main__':
    sys.exit(main())

