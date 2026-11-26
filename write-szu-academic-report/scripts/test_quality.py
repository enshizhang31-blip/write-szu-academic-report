"""Legacy-report regressions; synthetic images are detector tests, not Office QA."""
import unittest,tempfile
from pathlib import Path
from PIL import Image,ImageDraw
from docx import Document
from docx.shared import Pt
from report_core import ensure_styles,format_document,format_table,prepare,load_manifest,audit_protection,digest,effective_run
from report_elements import captions
from report_quality import inventory,audit_quality,bind_risks,review_pending
from report_visual import line_risks

class QualityTests(unittest.TestCase):
    def setUp(self): self.temp=tempfile.TemporaryDirectory();self.root=Path(self.temp.name)
    def tearDown(self): self.temp.cleanup()
    def fixture(self,cap=True):
        d=Document();ensure_styles(d);t=d.add_table(rows=3,cols=2);format_table(t,'data')
        t.cell(0,0).text='指标';t.cell(1,0).text='结果';format_table(t,'data')
        if cap:
            p=d.add_paragraph('表1指标比较',style='SZUCaption');p.runs[0].font.size=Pt(12)
        d.add_paragraph('见表1可知结果。');d.add_paragraph('表1显示了结果，以下逐项分析。')
        return d
    def test_unmanaged_caption_and_missing_table(self):
        d=self.fixture();self.assertEqual(len(inventory(d)['captions']),1)
        rules={x['rule'] for x in audit_quality(d)}
        self.assertTrue({'discovered_caption_font_size_or_bold','discovered_table_caption_not_above'}<=rules)
        d=self.fixture(False);self.assertIn('data_table_caption_missing',{x['rule'] for x in audit_quality(d)})
    def test_formatter_never_inflates_legacy_caption(self):
        d=self.fixture();src=self.root/'in.docx';out=self.root/'out.docx';d.save(src)
        format_document(src,out,generated_all=True);d=Document(out)
        p=next(p for p in d.paragraphs if p.text=='表1指标比较')
        self.assertEqual(effective_run(d,p,p.runs[0])['size'],'18')
    def test_authorized_creation_preserves_original_records(self):
        d=self.fixture(False);src=self.root/'in.docx';d.save(src)
        pre=self.root/'prepared.docx';mf=self.root/'m.json';prepare(src,pre,mf);m=load_manifest(mf)
        entry={'create':True,'kind':'table','table_index':0,'text':'表1指标比较'}
        plan={'source_sha256':digest(pre),'captions':[entry]};out=self.root/'out.docx';mo=self.root/'out.json'
        with self.assertRaises(ValueError):captions(pre,out,plan,m,mo)
        self.assertFalse(out.exists());entry['authorize_protected']=True
        captions(pre,out,plan,m,mo);updated=load_manifest(mo);result=Document(out)
        self.assertEqual(len(updated['paragraphs']),len(m['paragraphs'])+1)
        self.assertEqual(audit_protection(result,updated,out),[])
        self.assertFalse(audit_quality(result));result.tables[0].cell(1,0).text='篡改数据'
        self.assertTrue(audit_protection(result,updated))
    def test_exempt_forms_and_code_not_missing_caption(self):
        d=Document();t=d.add_table(rows=1,cols=1);t.cell(0,0).text='指导教师签字：'
        from code_box import add_code_box
        add_code_box(d,'print(1)')
        self.assertNotIn('data_table_caption_missing',{x['rule'] for x in audit_quality(d)})
    def test_duplicate_and_wrong_order(self):
        d=self.fixture();d.add_table(rows=2,cols=2);d.add_paragraph('表1重复题名',style='SZUCaption')
        self.assertIn('caption_duplicate_number',{x['rule'] for x in audit_quality(d)})
    def test_each_same_rule_requires_own_current_record(self):
        for n in (1,2): (self.root/f'page-{n}.png').write_bytes(b'fixture')
        rs=bind_risks([{'page':1,'rule':'gap'},{'page':2,'rule':'gap'}],'word','hash',self.root)
        self.assertNotEqual(rs[0]['id'],rs[1]['id'])
        records=[{'id':rs[0]['id'],'status':'false_positive','reason':'chart grid'}]
        self.assertTrue(review_pending(rs,records))
        records.append({'id':rs[1]['id'],'status':'accepted_exception','reason':'teacher form'})
        self.assertFalse(review_pending(rs,records))
        records[1]['status']='fixed';self.assertTrue(review_pending(rs,records))
        self.assertTrue(review_pending([{'rule':'gap'}],[]))
    def test_missing_entire_edge_and_header_separator(self):
        im=Image.new('RGB',(600,800),'white');dr=ImageDraw.Draw(im)
        dr.line((60,100,60,700),fill='black',width=2);dr.line((540,100,540,700),fill='black',width=2)
        for y in (300,400,500,600,700):dr.line((60,y,540,y),fill='black',width=2)
        rules={r['rule'] for r in line_risks(im)}
        self.assertIn('possible_missing_table_edge',rules);self.assertIn('possible_missing_table_separator',rules)
    def test_more_than_twelve_findings_retained(self):
        im=Image.new('RGB',(600,2400),'white');dr=ImageDraw.Draw(im)
        dr.rectangle((40,50,560,2350),outline='black',width=2)
        for y in range(100,2200,80):
            dr.line((40,y,560,y),fill='black',width=2);dr.rectangle((240,y-2,260,y+3),fill='white')
        self.assertGreater(len(line_risks(im)),12)

if __name__=='__main__':unittest.main()
