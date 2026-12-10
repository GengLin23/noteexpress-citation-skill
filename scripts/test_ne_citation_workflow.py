"""Regression coverage for reference resolution and edits to an existing manuscript."""
from pathlib import Path
import json
import tempfile
import unittest
from xml.etree import ElementTree as ET

from match_references import describe, match, run
from edit_ne_citations import apply, prepare, Body, MAIN, original_payload, W
from format_ne_docx import refresh
from unittest.mock import patch
from test_citation_guard import (GUID, FIRST_UID, citation, citation_xml, document,
    field, model_parts, open_docx, paragraph, run_xml, save_docx, settings)

SAMPLE=Path(__file__).with_name('example_refs.json')
RAW=json.loads(SAMPLE.read_text(encoding='utf8'))['references']
A,B,C=RAW
DB=RAW[A]['dbuid']


class CitationWorkflowTests(unittest.TestCase):
    def setUp(self):
        work=tempfile.TemporaryDirectory()
        self.addCleanup(work.cleanup)
        self.folder=Path(work.name)
        self.src=self.folder/'source.docx'
        self.out=self.folder/'new.docx'

    def make(self,paras,vars_=None):
        parts=model_parts(document(*paras),vars_)
        parts['word/media/image1.bin']=b'illustration'
        save_docx(self.src,parts)

    def apply(self,ops,refs=SAMPLE):
        before=self.src.read_bytes()
        apply(self.src,self.out,{'operations':ops},refs)
        self.assertEqual(before,self.src.read_bytes())
        parts=open_docx(self.out)
        self.assertEqual(parts['word/media/image1.bin'],b'illustration')
        return Body(parts[MAIN])

    def test_numeric_plain_manifest_to_native_with_appendix(self):
        p=lambda text:paragraph(run_xml(text))
        self.make([p('One [1,2], again [1].'),p('References'),
                   p('[1] '+RAW[A]['title']),p('[2] '+RAW[B]['title']),p('Appendix A'),p('Figure 8.')])
        body=Body(open_docx(self.src)[MAIN])
        plan=prepare(body)
        q=self.folder/'q.json'
        q.write_text(json.dumps(plan),encoding='utf8')
        report=self.folder/'refs.json'
        self.assertEqual([r['uid'] for r in run(q,report,SAMPLE)['matches']],[A,B])
        apply(self.src,self.out,plan,report)
        updated=Body(open_docx(self.out)[MAIN])
        self.assertEqual(len(updated.fields),2)
        self.assertEqual(updated.xml.count(b'ADDIN NE.Bib'),1)
        self.assertIn(p('Appendix A').encode(),updated.xml)
        self.assertEqual([x.text for x in original_payload(updated.fields[0],{}).findall('.//UID')],[A,B])
        bib=[i for i in updated.intervals if b'ADDIN NE.Bib' in updated.xml[i[0]:i[1]]]
        self.assertEqual(len(bib),1)
        self.assertIn(b'References',updated.xml[bib[0][0]:bib[0][1]])
        self.assertNotIn(b'Appendix',updated.xml[bib[0][0]:bib[0][1]])

    def test_insert_before_after_and_convert_across_runs(self):
        self.make([paragraph(run_xml('One ') + run_xml('(Li, ') + run_xml('2011) and two.'))])
        out=self.apply([dict(action='insert',anchor='One',position='before',uids=[A]),
                        dict(action='convert',anchor='(Li, 2011)',uids=[B]),
                        dict(action='insert',anchor='two.',uids=[C])])
        self.assertEqual([original_payload(f,{}).findtext('.//UID') for f in out.fields],[A,B,C])
        self.assertEqual(''.join(n.text or '' for n in out.root.iter(W+'t')),'[?]One [?] and two.[?]')

    def test_stored_field_merge_local_page_and_cache_removal(self):
        original=citation_xml().replace('<Group>','<Group><Prefix>见 </Prefix><Suffix> 等</Suffix>')
        variables=settings(('NE.Ref'+GUID,original),(' ADDIN NE.CacheRef.'+GUID,'cached'),('keep','keep'))
        self.make([paragraph(citation(inline=False)+run_xml(' Text.'))],variables)
        out=self.apply([dict(action='merge',guid=GUID,uids=[B],pages={FIRST_UID:'4',B:'67-69'})])
        payload=original_payload(out.fields[0],{})
        self.assertEqual([n.text for n in payload.findall('.//CitPages')],['4','67-69'])
        self.assertEqual(payload.findall('Group')[-1].findtext('Suffix'),' 等')
        sets=open_docx(self.out)['word/settings.xml']
        self.assertNotIn(GUID.encode(),sets)
        self.assertIn(b'keep',sets)

    def test_properties_without_fetch(self):
        self.make([paragraph(citation())])
        out=self.apply([dict(action='properties',guid=GUID,prefix='see ',suffix='!',pages='25')],None)
        data=original_payload(out.fields[0],{})
        self.assertEqual(data.findtext('./Group/Prefix'),'see ')
        self.assertEqual(data.findtext('.//CitPages'),'25')

    def test_merge_two_existing_fields_keeps_their_pages(self):
        first=citation_xml(A).replace('<Extra/>','<Extra><CitPages>8</CitPages></Extra>')
        second=citation_xml(B).replace('<Extra/>','<Extra><CitPages>24</CitPages></Extra>')
        self.make([paragraph(field(' ADDIN NE.Ref.'+GUID+first,'[1]')+
                             field(' ADDIN NE.Ref.'+C+second,'[2]'))])
        out=self.apply([dict(action='merge',guid=GUID,from_guids=[C])],None)
        self.assertEqual([f.guid for f in out.fields],[GUID])
        data=original_payload(out.fields[0],{})
        self.assertEqual([n.text for n in data.findall('.//CitPages')],['8','24'])

    def test_replacement_preserves_existing_locator_and_affixes(self):
        payload=citation_xml(A).replace('<Extra/>','<Extra><CitPages>15</CitPages></Extra>')
        payload=payload.replace('<Group>','<Group><Prefix>see </Prefix><Suffix>!</Suffix>')
        self.make([paragraph(field(' ADDIN NE.Ref.'+GUID+payload,'[1]'))])
        out=self.apply([dict(action='replace',guid=GUID,uids=[B,A])])
        data=original_payload(out.fields[0],{})
        self.assertEqual(data[0].findtext('Prefix'),'see ')
        self.assertEqual(data[-1].findtext('Suffix'),'!')
        self.assertEqual(data[-1].findtext('References/Item/Extra/CitPages'),'15')

    def test_auto_retries_on_fresh_host_but_explicit_host_is_respected(self):
        self.make([paragraph(citation())])
        with patch('format_ne_docx.refresh_one',side_effect=[TimeoutError('busy'),{'engine':'word'}]) as worker:
            result=refresh(self.src,self.out)
            self.assertEqual([call.args[2] for call in worker.call_args_list],['wps','word'])
            self.assertIn('wps',result['previous_attempts'])
        with patch('format_ne_docx.refresh_one',side_effect=TimeoutError) as worker:
            with self.assertRaises(TimeoutError): refresh(self.src,self.out,'word')
            self.assertEqual(worker.call_count,1)

    def test_replace_and_delete_keep_other_word_field(self):
        foreign=field(' PAGE ','7')
        self.make([paragraph(citation()+foreign)])
        out=self.apply([dict(action='replace',guid=GUID,uids=[A,B])])
        self.assertIn(foreign.encode(),out.xml)
        self.assertEqual(out.fields[0].guid,GUID)
        self.src=self.out
        self.out=self.folder/'deleted.docx'
        out=self.apply([dict(action='delete',guid=GUID)],None)
        self.assertFalse(out.fields)
        self.assertIn(foreign.encode(),out.xml)

    def test_protected_ambiguous_and_conflicting_anchors(self):
        self.make([paragraph(run_xml('same same')+citation())])
        for ops in ([dict(action='insert',anchor='same',uids=[A])],
                    [dict(action='convert',anchor='[1]',uids=[A])],
                    [dict(action='convert',anchor='same same',uids=[A]),dict(action='insert',anchor='same',occurrence=1,uids=[B])]):
            with self.assertRaises(ValueError): self.apply(ops)
            self.assertFalse(self.out.exists())
        out=self.apply([dict(action='insert',anchor='same',occurrence=2,uids=[A])])
        self.assertEqual(len(out.fields),2)

    def test_matching_conflicts_ambiguity_and_fuzzy(self):
        one=dict(uid=A,title='A comprehensive history of old trees',author='Smith, A',year='2020',doi='10.1234/trees',journal='Nature')
        two=dict(one,uid=B)
        def state(query,records):
            return match(dict(key='1',**query),records)['status']
        self.assertEqual(state({'doi':'https://doi.org/10.1234/TREES'},[one]),'matched')
        self.assertEqual(state({'doi':one['doi']},[one,two]),'ambiguous')
        self.assertEqual(state({'title':one['title'],'year':1990},[one]),'ambiguous')
        self.assertEqual(state({'doi':one['doi'],'title':'Other unrelated paper'},[one]),'ambiguous')
        self.assertEqual(state({'title':'A comprehensive history of old tree','author':'Smith','year':2020},[one]),'matched')
        self.assertEqual(state({'title':'Other unrelated paper'},[one]),'unmatched')

    def test_live_adapter_pages_and_full_record(self):
        class Client:
            def __init__(self): self.calls=[]
            def call(self,name,args):
                self.calls.append((name,args))
                if name.endswith('status'): return {'current_library':{'library_id':DB,'ref_count':2}}
                if name.endswith('list_refs'):
                    uid=[A,B][args['page']-1]
                    return {'total':2,'items':[dict(uid=uid,title=RAW[uid]['title'],_doi='')]}
                return RAW[args['uid']]
        client=Client()
        q=self.folder/'input.txt'
        q.write_text('[7] '+RAW[A]['title'],encoding='utf8')
        r=run(q,self.folder/'report.json',client=client)
        self.assertEqual(r['matches'][0]['uid'],A)
        self.assertEqual(r['items'][0]['dbuid'],DB)
        self.assertEqual([n for n,a in client.calls],['noteexpress_get_server_status','noteexpress_list_refs','noteexpress_list_refs','noteexpress_get_ref','noteexpress_get_server_status'])

if __name__=='__main__':
    unittest.main()

