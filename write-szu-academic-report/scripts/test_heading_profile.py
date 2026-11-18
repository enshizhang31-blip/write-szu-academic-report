"""Three-level heading migration and numbering regressions; no private fixtures."""
import unittest
from copy import deepcopy
import test_report_tools as shared
from report_core import *
from report_headings import headings
from report_tools import rendered_numbering_issues


class HeadingProfileTests(unittest.TestCase):
    setUp=shared.ReportTests.setUp
    tearDown=shared.ReportTests.tearDown

    def fixture(self):
        d=Document();ensure_styles(d);n=new_numbering(d)
        for title,lev in [('实验方法',1),('训练设置',2),('参数选择',3)]:
            apply_heading(d.add_paragraph(title),lev,n)
        d.add_paragraph('受保护的正文，不得随标题迁移而改变。')
        s=self.root/'source.docx';d.save(s)
        w=self.root/'prepared.docx';mp=self.root/'manifest.json';prepare(s,w,mp)
        d=Document(w)
        plan={'source_sha256':digest(w),'headings':[
            {'paragraph_id':pid(p._p),'expected_text':p.text,'level':i+1,
             'question':'本节讨论什么','parent_index':i-1 if i else None,'authorize_protected':True}
            for i,p in enumerate(d.paragraphs[:3])]}
        return w,load_manifest(mp),plan

    def test_migration_preserves_text_body_history_and_audits_protected_headings(self):
        s,m,plan=self.fixture();before=deepcopy(m);o=self.root/'out.docx';mo=self.root/'new.json'
        headings(s,o,plan,m,mo);d=Document(o);after=load_manifest(mo)
        self.assertEqual([p.text for p in d.paragraphs],[p.text for p in Document(s).paragraphs])
        self.assertEqual(m,before);self.assertEqual(after['paragraphs'][-1],m['paragraphs'][-1])
        self.assertEqual(audit_protection(d,after,o),[])
        self.assertEqual(audit(d,after,o)['errors'],0)
        self.assertEqual(len(after['transformations'][-1]['paragraphs']),3)
        d.paragraphs[1].runs[0].bold=False
        self.assertIn('heading_bold',{x['rule'] for x in audit(d,after)['issues']})

    def test_stale_unauthorized_and_duplicate_plans_fail_without_output(self):
        s,m,plan=self.fixture()
        for mode in ['hash','text','permission','duplicate']:
            bad=deepcopy(plan)
            if mode=='hash':bad['source_sha256']='wrong'
            if mode=='text':bad['headings'][0]['expected_text']='wrong'
            if mode=='permission':bad['headings'][0]['authorize_protected']=False
            if mode=='duplicate':bad['headings'].append(bad['headings'][0])
            out=self.root/(mode+'.docx')
            with self.assertRaises(ValueError):headings(s,out,bad,m,self.root/(mode+'.json'))
            self.assertFalse(out.exists())

    def test_shared_style_missing_target_is_rejected(self):
        s,m,plan=self.fixture();plan['headings']=plan['headings'][:2]
        with self.assertRaisesRegex(ValueError,'Shared'):headings(s,self.root/'out.docx',plan,m,self.root/'new.json')

    def test_deep_or_missing_parent_requires_review(self):
        s,m,plan=self.fixture()
        for level in [4,5,True]:
            bad=deepcopy(plan);bad['headings'][-1]['level']=level
            with self.assertRaises(ValueError):headings(s,self.root/'out.docx',bad,m,self.root/'new.json')
        plan['headings'][-1]['parent_index']=0
        with self.assertRaisesRegex(ValueError,'tree'):headings(s,self.root/'out.docx',plan,m,self.root/'new.json')

    def test_number_font_and_hanging_override_detected(self):
        d=Document();ensure_styles(d);n=new_numbering(d);apply_heading(d.add_paragraph('实验方法'),1,n)
        ab=d.part.numbering_part.element.findall(qn('w:abstractNum'))[-1];lv=ab.find(qn('w:lvl'))
        node(lv.find(qn('w:rPr')),'sz',val=28)
        self.assertIn('heading_number_font',{x['rule'] for x in audit(d)['issues']})
        d.paragraphs[0].paragraph_format.left_indent=Pt(24)
        self.assertIn('heading_indent',{x['rule'] for x in audit(d)['issues']})

    def test_actual_decimal_restart_labels(self):
        levels=[1,2,3,3,2,3,1,2,3]
        labels=['1','1.1','1.1.1','1.1.2','1.2','1.2.1','2','2.1','2.1.1']
        r={'backend':'wps','headings':[{'level':l,'label':n+'\u3000'} for l,n in zip(levels,labels)]}
        self.assertEqual(rendered_numbering_issues(r),[])
        r['headings'][-1]['label']='2.1.2'
        self.assertTrue(rendered_numbering_issues(r))

    def test_style_spacing_and_direct_overrides_replaced(self):
        d=Document();ensure_styles(d);n=new_numbering(d)
        for level,size,before in [(1,30,240),(2,28,180),(3,24,120)]:
            p=d.add_paragraph('多行标题应保留相同的左边界');pr=p._p.get_or_add_pPr()
            node(pr,'ind',left=420,leftChars=200,hanging=240)
            node(pr,'spacing',beforeLines=100,afterLines=100)
            apply_heading(p,level,n)
            self.assertEqual(effective_p(p,'ind','left'),'0')
            self.assertEqual(effective_p(p,'spacing','before'),str(before))
            self.assertIsNone(effective_p(p,'spacing','beforeLines'))
            self.assertEqual(effective_run(d,p,p.runs[0])['size'],str(size))
        self.assertEqual(audit(d)['errors'],0)

if __name__=='__main__':unittest.main()
