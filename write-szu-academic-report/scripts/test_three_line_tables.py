"""Three-line formatting, explicit migrations and negative acceptance cases."""
import tempfile
import unittest
from pathlib import Path
from copy import deepcopy
from unittest.mock import patch
from docx import Document
from docx.oxml.ns import qn
from docx.shared import Pt
from PIL import Image, ImageDraw
from report_core import (canon, node, value, prepare, load_manifest, digest, paragraphs,
                         audit_protection, effective_run, tables, table_id)
from report_tables import format_data_table, audit_data_table, migrate_tables, available_width
from report_elements import audit_elements
from report_visual import line_risks

class ThreeLineTests(unittest.TestCase):
    def setUp(self): self.tmp=tempfile.TemporaryDirectory();self.root=Path(self.tmp.name)
    def tearDown(self): self.tmp.cleanup()
    def table(self):
        d=Document();t=d.add_table(rows=4,cols=3)
        for i,row in enumerate(t.rows):
            for j,c in enumerate(row.cells):c.text=['编号','值 / s','说明'][j] if i==0 else [str(i),'0.50','中文说明 English'][j]
        return d,t
    def rules(self,d,t):return {i['rule'] for i in audit_data_table(d,t,0)}
    def fixture(self):
        d,t=self.table();p=d.add_paragraph('表1匿名数据');t._tbl.addprevious(p._p)
        from code_box import add_code_box
        add_code_box(d,'x = 1\nprint(x)')
        form=d.add_table(rows=1,cols=1);form.cell(0,0).text='指导教师签字：'
        image=self.root/'image.png';Image.new('RGB',(20,20),'blue').save(image);d.add_picture(str(image))
        src=self.root/'original.docx';d.save(src);pre=self.root/'prepared.docx';mf=self.root/'m.json'
        prepare(src,pre,mf);m=load_manifest(mf);d=Document(pre)
        p=next(p for p in paragraphs(d) if p.text=='表1匿名数据')
        plan={'source_sha256':digest(pre),'tables':[{'table_id':table_id(d.tables[0]),'authorize_protected':True,
             'header_rows':1,'column_alignments':['center','center','left'],
             'caption':{'paragraph_id':p._p.get(qn('w14:paraId')),'expected_text':p.text,'authorize_protected':True}}]}
        return pre,m,plan
    def test_rules_and_idempotence(self):
        d,t=self.table();opts={'column_alignments':['center','center','left']}
        format_data_table(t,opts);self.assertEqual(self.rules(d,t),set())
        before=canon(t._tbl);format_data_table(t);self.assertEqual(canon(t._tbl),before)
        self.assertEqual(t.cell(1,1).text,'0.50')
    def test_width_fit_and_nested_width(self):
        d,t=self.table();format_data_table(t,{'column_widths_pt':[400,200,200]})
        self.assertLessEqual(sum(int(c.get(qn('w:w'))) for c in t._tbl.tblGrid),available_width(t))
        nested=t.cell(1,2).add_table(rows=2,cols=2);format_data_table(nested)
        self.assertEqual(audit_data_table(d,nested,1),[])
    def test_multiple_header_and_horizontal_merge(self):
        d,t=self.table();t.cell(0,1).merge(t.cell(0,2));format_data_table(t,{'header_rows':2})
        self.assertFalse(self.rules(d,t));self.assertEqual(len(t._tbl.xpath('./w:tr/w:trPr/w:tblHeader')),2)
        self.assertFalse(t.rows[0]._tr.xpath('./w:tc/w:tcPr/w:tcBorders'))
        self.assertEqual(len(t.rows[1]._tr.xpath('./w:tc/w:tcPr/w:tcBorders')),3)
    def test_boundary_vertical_merge_rejected(self):
        d,t=self.table();t.cell(0,0).merge(t.cell(1,0))
        with self.assertRaises(ValueError):format_data_table(t)
    def test_data_merge_alignment_conflict_rejected(self):
        d,t=self.table();t.cell(1,1).merge(t.cell(1,2))
        with self.assertRaises(ValueError):format_data_table(t,{'column_alignments':['center','center','left']})
    def test_auxiliary_explicit_and_unapproved_rejected(self):
        d,t=self.table();format_data_table(t,{'auxiliary_after_rows':[2]});self.assertFalse(self.rules(d,t))
        node(node(t.cell(1,0)._tc.tcPr,'tcBorders'),'bottom',val='single',sz=6,color='000000')
        self.assertIn('three_line_cell_border_override',self.rules(d,t))
    def test_injected_border_fill_bold_alignment_color(self):
        mutations=[
          (lambda t:node(node(t._tbl.tblPr,'tblBorders'),'left',val='single',sz=4),'three_line_extra_border'),
          (lambda t:node(node(t._tbl.tblPr,'tblBorders'),'top',val='single',sz=4),'three_line_outer_border'),
          (lambda t:node(node(t.cell(0,0)._tc.tcPr,'tcBorders'),'bottom',val='nil'),'three_line_header_or_auxiliary_border'),
          (lambda t:node(t.cell(1,0)._tc.tcPr,'shd',fill='F2F2F2'),'table_fill'),
          (lambda t:setattr(t.cell(0,0).paragraphs[0].runs[0],'bold',True),'table_font_size_or_bold'),
          (lambda t:setattr(t.cell(1,0).paragraphs[0],'alignment',0),'table_text_alignment'),
          (lambda t:node(t.cell(1,0).paragraphs[0].runs[0]._r.get_or_add_rPr(),'color',val='FF0000'),'table_text_color'),
          (lambda t:node(t.rows[1]._tr.get_or_add_trPr(),'trHeight',val=50,hRule='exact'),'fixed_row_height')]
        for mutate,rule in mutations:
            with self.subTest(rule=rule):
                d,t=self.table();format_data_table(t);mutate(t);self.assertIn(rule,self.rules(d,t))
    def test_inherited_bold_detected(self):
        d,t=self.table();format_data_table(t);p=t.cell(1,0).paragraphs[0];r=p.runs[0]
        d.styles['Normal'].font.bold=True
        r._r.rPr.remove(r._r.rPr.find(qn('w:b')))
        self.assertIn('table_font_size_or_bold',self.rules(d,t))
    def test_editor_equivalents_and_conflicting_row_override(self):
        d,t=self.table();format_data_table(t,{'column_alignments':['center','center','left']})
        t.style='Normal Table'
        rb=node(t.rows[1]._tr,'tblPrEx');rb.append(deepcopy(t._tbl.tblPr.find(qn('w:tblBorders'))))
        p=t.cell(1,2).paragraphs[0];p._p.pPr.remove(p._p.pPr.find(qn('w:jc')))
        self.assertFalse(self.rules(d,t))
        node(rb.find(qn('w:tblBorders')),'insideV',val='single',sz=6,color='000000')
        self.assertIn('table_spacing_or_row_border_override',self.rules(d,t))
        t.style='Table Grid';self.assertIn('table_style_border_conflict',self.rules(d,t))
    def test_hyperlink_runs_are_formatted_and_audited(self):
        from docx.oxml import OxmlElement
        d,t=self.table();p=t.cell(1,2).paragraphs[0]
        link=OxmlElement('w:hyperlink');r=OxmlElement('w:r');txt=OxmlElement('w:t');txt.text='Reference'
        r.append(txt);link.append(r);p._p.append(link)
        format_data_table(t);self.assertFalse(self.rules(d,t))
        node(r.get_or_add_rPr(),'b',val=1)
        self.assertIn('table_font_size_or_bold',self.rules(d,t))
    def test_generic_formatter_preserves_teacher_form(self):
        from report_core import format_document
        d=Document();t=d.add_table(rows=1,cols=1);t.cell(0,0).text='指导教师签字：'
        before=canon(t._tbl);src=self.root/'form.docx';d.save(src)
        out=self.root/'form-copy.docx';format_document(src,out,generated_all=True)
        self.assertEqual(canon(Document(out).tables[0]._tbl),before)
    def test_protected_migration_retains_all_records_and_media(self):
        src,m,plan=self.fixture();out=self.root/'out.docx';mf=self.root/'out.json'
        before=Document(src);other=[canon(t._tbl) for t in before.tables[1:]]
        migrate_tables(src,out,plan,m,mf);d=Document(out);updated=load_manifest(mf)
        self.assertEqual(audit_protection(d,updated,out),[])
        self.assertEqual([p.text for p in paragraphs(before)],[p.text for p in paragraphs(d)])
        self.assertEqual(other,[canon(t._tbl) for t in d.tables[1:]])
        self.assertEqual(len(m['paragraphs']),len(updated['paragraphs']));self.assertEqual(len(m['tables']),len(updated['tables']))
        self.assertEqual(updated['transformations'][-1]['details'][0]['before'],m['tables'][0])
        self.assertFalse(audit_elements(d));self.assertFalse(self.rules(d,d.tables[0]))
        p=d.paragraphs[0];self.assertEqual(effective_run(d,p,p.runs[0])['size'],'21')
        d.tables[0].cell(1,1).paragraphs[0].runs[0].bold=True
        self.assertTrue(audit_protection(d,updated))
    def test_authorization_and_stale_hash_block(self):
        src,m,plan=self.fixture();out=self.root/'out.docx';mf=self.root/'out.json'
        bad=deepcopy(plan);bad['source_sha256']='stale'
        with self.assertRaises(ValueError):migrate_tables(src,out,bad,m,mf)
        bad=deepcopy(plan);bad['tables'][0]['authorize_protected']=False
        with self.assertRaises(ValueError):migrate_tables(src,out,bad,m,mf)
        self.assertFalse(out.exists());self.assertFalse(mf.exists())
    def test_form_and_code_migration_block(self):
        src,m,plan=self.fixture();d=Document(src)
        for idx in (1,2):
            plan['tables']=[{'table_id':table_id(d.tables[idx]),'authorize_protected':True}]
            with self.assertRaises(ValueError):migrate_tables(src,self.root/'bad.docx',plan,m,self.root/'bad.json')
    def test_nested_table_not_implicitly_authorized(self):
        d,t=self.table();nested=t.cell(1,2).add_table(rows=2,cols=2);nested.cell(0,0).text='nested'
        original=canon(nested._tbl);format_data_table(t);self.assertEqual(canon(nested._tbl),original)
    def test_long_row_can_split_and_short_header_follows(self):
        d,t=self.table();t.cell(2,2).text='说明'*600;format_data_table(t)
        self.assertFalse(t.rows[2]._tr.xpath('./w:trPr/w:cantSplit'))
        self.assertTrue(t.rows[1]._tr.xpath('./w:trPr/w:cantSplit'))
        self.assertTrue(t.cell(0,0).paragraphs[0].paragraph_format.keep_with_next)
    def test_gap_detection_without_vertical_borders(self):
        im=Image.new('RGB',(600,800),'white');dr=ImageDraw.Draw(im)
        for y in (100,160,500):dr.line((50,y,550,y),fill='black',width=3)
        self.assertFalse(any(x['rule']=='possible_three_line_rule_gap' for x in line_risks(im)))
        dr.rectangle((290,156,310,165),fill='white')
        self.assertIn('possible_three_line_rule_gap',{x['rule'] for x in line_risks(im)})
    def test_cli_contract(self):
        from report_tools import main
        src,m,plan=self.fixture();from report_core import write_json
        mp=self.root/'manifest.json';pp=self.root/'plan.json';write_json(mp,m);write_json(pp,plan)
        code=main(['tables',str(src),'--manifest',str(mp),'--plan',str(pp),'--output',str(self.root/'out.docx'),
                   '--manifest-out',str(self.root/'new.json'),'--json',str(self.root/'result.json')])
        self.assertEqual(code,0);self.assertTrue((self.root/'result.json').exists())
    def test_roundtrip_data_and_format_changes_detected(self):
        from report_tables import audit_table_roundtrip
        d,t=self.table();format_data_table(t);src=self.root/'table.docx';d.save(src)
        saved=Document(src);self.assertFalse(audit_table_roundtrip(d,saved))
        p=saved.tables[0].cell(1,1).paragraphs[0];r=p.runs[0]
        extra=deepcopy(r._r);r.text='0.';extra.find(qn('w:t')).text='50';r._r.addnext(extra)
        self.assertFalse(audit_table_roundtrip(d,saved))
        saved=Document(src)
        saved.tables[0].cell(1,1).paragraphs[0].runs[0].text='9.99'
        self.assertIn('roundtrip_table_text_changed',{x['rule'] for x in audit_table_roundtrip(d,saved)})
        saved=Document(src);saved.tables[0].cell(0,0).paragraphs[0].runs[0].bold=True
        self.assertIn('table_font_size_or_bold',{x['rule'] for x in audit_table_roundtrip(d,saved)})
    def test_verify_requires_actual_saved_table_copy(self):
        from report_verify import verify
        from report_core import write_json
        d,t=self.table();format_data_table(t);src=self.root/'table.docx';d.save(src)
        def fake(source,rd,editor,*args,**kwargs):
            self.assertTrue(kwargs.get('roundtrip'));rd.mkdir(parents=True)
            (rd/'report.pdf').write_bytes(b'fixture');(rd/'page-1.png').write_bytes(b'fixture')
            return {'backend':editor,'version':'TEST','pages':1,'headings':[],'risks':[],
                    'source_sha256':digest(src),'pdf_sha256':digest(rd/'report.pdf'),'page_image_sha256':{'page-1.png':digest(rd/'page-1.png')}}
        with patch('report_verify.render',side_effect=fake):
            r,code=verify(src,None,self.root/'render',compat='none')
        self.assertFalse(r['delivery_ready']);self.assertIn('table_roundtrip_missing',{i['rule'] for i in r['issues']})

if __name__=='__main__':unittest.main()
