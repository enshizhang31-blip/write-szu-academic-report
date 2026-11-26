#!/usr/bin/env python3
"""Create an explicitly unfinished starter with the three-level decimal style system."""
import argparse
from pathlib import Path
from docx import Document
from docx.shared import Mm
from report_core import ensure_styles,new_numbering,apply_heading,set_font,page_frame

def build(output):
    doc=Document();s=doc.sections[0]
    s.page_width=Mm(210);s.page_height=Mm(297)
    s.top_margin=s.bottom_margin=Mm(25.4);s.left_margin=s.right_margin=Mm(31.7)
    ensure_styles(doc);nid=new_numbering(doc);page_frame(doc)
    doc.add_paragraph('深圳大学实验报告')
    for field in ['课程名称：','实验名称：','姓名：','学号：','学院：','实验日期：']:
        doc.add_paragraph(field)
    doc.add_page_break()
    sections=[('实验目的与要求','填写本实验的问题、目标及要求。'),('实验方法与实现','按真实实验内容建立必要的下级标题。'),('实验结果与分析','加入实际结果及对应分析，缺失证据不得编造。'),('实验结论','根据已完成实验总结结论和局限。')]
    for title,body in sections:
        p=doc.add_paragraph(title);apply_heading(p,1,nid)
        p=doc.add_paragraph(style='SZUBody');set_font(p.add_run(body),10.5,latin='Times New Roman')
        if title=='实验结果与分析':
            from report_tables import format_data_table
            from report_elements import ensure_element_styles,format_caption,stable_id,metadata,put_metadata
            from report_core import node,table_id
            from uuid import uuid4
            ensure_element_styles(doc)
            cap=doc.add_paragraph('表1待填写的结果表');format_caption(cap,'table')
            t=doc.add_table(rows=2,cols=2)
            for row,values in zip(t.rows,[['指标（请注明单位）','实际结果与说明'],['待填写','待填写；不得编造结果']]):
                for cell,text in zip(row.cells,values):cell.text=text
            format_data_table(t,{'column_alignments':['center','left']})
            node(t._tbl.tblPr,'tblCaption',val='SZU_T_'+uuid4().hex)
            meta=metadata(doc);meta['captions'].append({'paragraph_id':stable_id(cap),'kind':'table','text':cap.text,
                'table_id':table_id(t),'left':0,'right':0,'notes':[]});put_metadata(doc,meta)
    doc.core_properties.author='';doc.core_properties.last_modified_by='';doc.core_properties.comments=''
    Path(output).parent.mkdir(parents=True,exist_ok=True);doc.save(output)
if __name__=='__main__':
    p=argparse.ArgumentParser(description=__doc__);p.add_argument('output');a=p.parse_args();build(a.output);print(a.output)
