"""Independent layout profiles and Word's omitted single-spacing defaults."""
import tempfile
import unittest
from pathlib import Path
from docx import Document
from docx.oxml.ns import qn
from report_core import ensure_styles, digest, prepare, load_manifest, node
from report_layout import adapt, compare
from report_tables import format_data_table, audit_table_roundtrip

class LayoutTest(unittest.TestCase):
    def setUp(self):
        tmp=tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root=Path(tmp.name)
        self.src=self.root/'src.docx'
        doc=Document()
        ensure_styles(doc)
        doc.add_paragraph('测试 report','SZUBody')
        doc.add_paragraph('表1测试数据','SZUTableCaption')
        t=doc.add_table(rows=4,cols=2)
        for i,row in enumerate(t.rows):
            for j,c in enumerate(row.cells):c.text=str(10*i+j)
        format_data_table(t)
        doc.add_paragraph('指导教师')
        doc.save(self.src)

    def plan(self,editor='word'):
        return dict(editor=editor,source_sha256=digest(self.src),paragraphs=[0],tables=[0])

    def test_profiles_and_short_table(self):
        for ed in ('word','wps'):
            out=self.root/(ed+'.docx')
            res=adapt(self.src,out,self.plan(ed),ed,generated_all=True)
            self.assertEqual(res['whole_tables'],[0])
            d=Document(out)
            p=d.paragraphs[0]
            self.assertEqual(p.text,'测试 report')
            self.assertTrue(p.paragraph_format.widow_control)
            grid=p._p.xpath('./w:pPr/w:snapToGrid/@w:val')
            self.assertEqual(grid,['0'] if ed=='wps' else [])
            self.assertEqual(p._p.xpath('.//w:rFonts/@w:eastAsia'),['宋体' if ed=='wps' else 'SimSun'])
            self.assertTrue(d.paragraphs[1].paragraph_format.keep_with_next)
            self.assertEqual([row.cells[0].paragraphs[0].paragraph_format.keep_with_next for row in d.tables[0].rows],[True,True,True,False])

    def test_long_table_flows(self):
        d=Document(self.src)
        for j in range(15):d.tables[0].add_row().cells[0].text='test'
        format_data_table(d.tables[0])
        d.save(self.src)
        out=self.root/'long.docx'
        self.assertEqual(adapt(self.src,out,self.plan(),'word',generated_all=True)['flowing_tables'],[0])
        self.assertFalse(Document(out).tables[0].cell(1,0).paragraphs[0].paragraph_format.keep_with_next)

    def test_reject_stale_wrong_editor_and_teacher(self):
        for plan in (dict(self.plan(),source_sha256='bad'),self.plan('wps'),dict(self.plan(),paragraphs=[2])):
            with self.assertRaises(ValueError):
                adapt(self.src,self.root/'blocked.docx',plan,'word',generated_all=True)
        self.assertFalse((self.root/'blocked.docx').exists())

    def test_require_protection_authorization(self):
        src=self.root/'prepared.docx'
        mf=self.root/'manifest.json'
        prepare(self.src,src,mf)
        plan=dict(self.plan(),source_sha256=digest(src))
        with self.assertRaisesRegex(ValueError,'authorize_protected'):
            adapt(src,self.root/'out.docx',plan,'word',load_manifest(mf),self.root/'new.json')

    def test_omitted_single_spacing_needs_evidence(self):
        original=Document(self.src)
        saved=Document(self.src)
        p=saved.tables[0].cell(0,0).paragraphs[0]
        for el in p._p.xpath('./w:pPr/w:spacing')+saved.styles.element.xpath('.//w:spacing'):
            for key in ('line','lineRule'):el.attrib.pop(qn('w:'+key),None)
        def errors(rule,rows):
            return audit_table_roundtrip(original,saved,[dict(rule=rule,rows=rows)])
        self.assertTrue(audit_table_roundtrip(original,saved))
        self.assertTrue(errors(1,4))
        self.assertTrue(errors(0,3))
        self.assertEqual(errors(0,4),[])
        node(p._p.get_or_add_pPr(),'spacing',line=480,lineRule='auto')
        self.assertTrue(errors(0,4))

    def test_compare_rejects_stale_pdf(self):
        import json
        from shutil import copyfile
        copyfile(self.src,self.root/'render-input.docx')
        (self.root/'report.pdf').write_bytes(b'changed')
        (self.root/'render.json').write_text(json.dumps(dict(backend='word',source_sha256=digest(self.src),pdf_sha256='wrong')))
        with self.assertRaisesRegex(ValueError,'stale render'):
            compare(self.src,self.root,self.root)
