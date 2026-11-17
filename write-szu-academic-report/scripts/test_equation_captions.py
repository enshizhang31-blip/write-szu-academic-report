"""Scope and mutation regressions; mock conversion does not certify Office rendering."""
import unittest
from unittest.mock import patch
from copy import deepcopy
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from report_core import *
from report_elements import captions,metadata,audit_elements
from report_equations import equations,inventory,validate_math
import test_report_tools


def native():
    return parse_xml('<m:oMath '+nsdecls('m','w')+'><m:sSup><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup></m:oMath>')


class ElementTests(unittest.TestCase):
    setUp=test_report_tools.ReportTests.setUp
    tearDown=test_report_tools.ReportTests.tearDown

    def fixture(self,protect=False):
        d=Document();ensure_styles(d)
        d.add_paragraph('x^2',style='SZUBody')
        d.add_paragraph('由式 REF 可得。',style='SZUBody')
        t=d.add_table(rows=2,cols=2)
        for r in t.rows:
            for c in r.cells:c.text='数值'
        format_table(t,'data')
        d.add_paragraph('表1数值比较',style='SZUCaption')
        d.add_paragraph('注：仅为工具测试。',style='SZUBody')
        s=self.root/'source.docx';d.save(s)
        if protect:
            out=self.root/'prepared.docx';mf=self.root/'m.json';prepare(s,out,mf)
            return out,load_manifest(mf)
        return s,None

    def equation_plan(self,s,protected=False):
        return {'source_sha256':digest(s),'equations':[{'paragraph_index':0,'expected_text':'x^2','source':'x^2','syntax':'latex','id':'square','referenced':True,'authorize_protected':protected}],
                'references':[{'paragraph_index':1,'expected_text':'由式 REF 可得。','equation_id':'square','start':3,'end':6,'authorize_protected':protected}]}

    def caption_plan(self,s,protected=False):
        return {'source_sha256':digest(s),'captions':[{'paragraph_index':6,'expected_text':'表1数值比较','table_index':0,'authorize_protected':protected,
                 'notes':[{'paragraph_index':7,'expected_text':'注：仅为工具测试。','authorize_protected':protected}]}]}

    def convert(self,s,m=None):
        out=self.root/'equations.docx';mf=self.root/'equations.json'
        with patch('report_equations.run_pandoc',return_value=([native()],{'version':'mock'})):
            equations(s,out,self.equation_plan(s,bool(m)),manifest=m,manifest_out=mf,generated_all=not m)
        return out,load_manifest(mf) if m else None

    def test_native_equation_number_reference_and_format_preserved(self):
        s,_=self.fixture();out,_=self.convert(s);d=Document(out)
        self.assertEqual(len(inventory(d)),1);self.assertEqual(audit_elements(d),[])
        after=self.root/'formatted.docx';format_document(out,after,generated_all=True)
        self.assertEqual(audit_elements(Document(after)),[])
        self.assertEqual(inventory(d),inventory(Document(after)))

    def test_protected_equation_history_and_reaudit(self):
        s,m=self.fixture(True);out,m2=self.convert(s,m)
        self.assertEqual(audit_protection(Document(out),m2,out),[])
        self.assertEqual(len(m['paragraphs']),len(m2['paragraphs']))
        self.assertEqual(m2['transformations'][0]['paragraphs'][0]['before'],m['paragraphs'][0])
        d=Document(out);d.paragraphs[0]._p.xpath('.//m:t')[0].text='y'
        self.assertTrue(audit_protection(d,m2));self.assertTrue(audit_elements(d))

    def test_protected_caption_move_only_authorized_order(self):
        s,m=self.fixture(True);out=self.root/'caption.docx';mf=self.root/'caption.json'
        captions(s,out,self.caption_plan(s,True),m,mf)
        d=Document(out);updated=load_manifest(mf)
        self.assertEqual(audit_protection(d,updated,out),[])
        self.assertEqual(audit_elements(d),[])
        self.assertEqual(len(updated['paragraphs']),len(m['paragraphs']))
        cap=next(p for p in d.paragraphs if p.text.startswith('表1'))
        self.assertIs(cap._p.getnext(),d.tables[0]._tbl)
        self.assertEqual(effective_run(d,cap,cap.runs[0])['size'],'18')
        d.paragraphs[0].text='unauthorized'
        self.assertTrue(audit_protection(d,updated))

    def test_caption_below_wrong_size_and_note_position_detected(self):
        s,_=self.fixture();out=self.root/'caption.docx';captions(s,out,self.caption_plan(s),generated_all=True)
        d=Document(out);cap=next(p for p in d.paragraphs if p.text.startswith('表1'))
        d.tables[0]._tbl.addnext(cap._p);set_font(cap.runs[0],10.5)
        rules={x['rule'] for x in audit_elements(d)}
        self.assertIn('table_caption_not_above',rules);self.assertIn('caption_font_size_or_bold',rules);self.assertIn('table_note_not_below',rules)

    def test_protected_edit_requires_explicit_authorization(self):
        s,m=self.fixture(True)
        with self.assertRaises(ValueError):captions(s,self.root/'bad.docx',self.caption_plan(s),m,self.root/'m2.json')
        self.assertFalse((self.root/'bad.docx').exists())

    def test_stale_hash_and_text_rejected(self):
        s,_=self.fixture();plan=self.caption_plan(s);plan['source_sha256']='old'
        with self.assertRaises(ValueError):captions(s,self.root/'bad.docx',plan,generated_all=True)
        plan=self.caption_plan(s);plan['captions'][0]['expected_text']='表1旧文字'
        with self.assertRaises(ValueError):captions(s,self.root/'bad.docx',plan,generated_all=True)

    def test_caption_text_never_inferred_from_table_note(self):
        s,_=self.fixture();plan=self.caption_plan(s);plan['captions'][0].update(paragraph_index=7,expected_text='注：仅为工具测试。')
        with self.assertRaises(ValueError):captions(s,self.root/'bad.docx',plan,generated_all=True)

    def test_native_math_outside_authorized_region_detected(self):
        s,m=self.fixture(True);d=Document(s);d.add_paragraph()._p.append(native())
        self.assertIn('generated_content_outside_allowed_region',{i['rule'] for i in audit_protection(d,m)})

    def test_missing_converter_no_output(self):
        s,_=self.fixture()
        with patch('report_equations.run_pandoc',side_effect=RuntimeError('missing')):
            with self.assertRaises(RuntimeError):equations(s,self.root/'bad.docx',self.equation_plan(s),generated_all=True)
        self.assertFalse((self.root/'bad.docx').exists())

    def test_unconverted_caret_and_fraction_rejected(self):
        eq=native();next(eq.iter(qn('m:t'))).text='x^2'
        with self.assertRaises(ValueError):validate_math(eq,'x^2')
        with self.assertRaises(ValueError):validate_math(native(),r'\frac{x^2}{2}')

    def test_unaudited_special_style_rejected(self):
        d=Document();ensure_styles(d);d.add_paragraph('表1未关联表格',style='SZUTableCaption')
        self.assertIn('element_style_without_plan',{i['rule'] for i in audit_elements(d)})

    def test_hash_fingerprint_includes_math_roundtrip(self):
        from report_verify import render_fingerprint
        a={'roundtrip':{'equations_stable':True}}
        b=deepcopy(a);b['roundtrip']['equations_stable']=False
        self.assertNotEqual(render_fingerprint(a),render_fingerprint(b))

    def test_prepare_keeps_native_element_identity(self):
        s,_=self.fixture();math,_=self.convert(s)
        out=self.root/'again.docx';mf=self.root/'again.json';prepare(math,out,mf)
        self.assertEqual(audit_elements(Document(out)),[])
        self.assertEqual(audit_protection(Document(out),load_manifest(mf),out),[])

    def test_only_minus_alias_tolerated_with_explicit_review_record(self):
        from report_equations import compare_inventory
        a=[{'text':'x−1','structures':{'f':0}}];b=deepcopy(a);b[0]['text']='x-1'
        stable,changes=compare_inventory(a,b)
        self.assertTrue(stable);self.assertEqual(len(changes),1)
        b[0]['text']='y-1';self.assertFalse(compare_inventory(a,b)[0])
        b=deepcopy(a);b[0]['structures']['f']=1;self.assertFalse(compare_inventory(a,b)[0])

    def test_native_equations_cannot_pass_without_actual_roundtrip(self):
        from report_verify import verify
        from test_wps_workflow import WorkflowTests
        s,_=self.fixture();math,_=self.convert(s)
        def fake(src,out,editor,*args,**kwargs):return WorkflowTests.fake_render(self,src,out,editor)
        with patch('report_verify.render',side_effect=fake):
            result,code=verify(math,None,self.root/'renders')
        self.assertEqual(code,1);self.assertFalse(result['dual_editor_verified'])
        self.assertIn('equation_roundtrip_missing_or_changed',{i['rule'] for i in result['issues']})

    def test_format_caption_plan_cli_is_callable(self):
        from report_tools import main
        s,_=self.fixture();plan=self.root/'plan.json';write_json(plan,self.caption_plan(s))
        out=self.root/'cli.docx'
        self.assertEqual(main(['format',str(s),'--caption-plan',str(plan),'--generated-all','--output',str(out)]),0)
        self.assertEqual(audit_elements(Document(out)),[])


if __name__=='__main__':unittest.main()
