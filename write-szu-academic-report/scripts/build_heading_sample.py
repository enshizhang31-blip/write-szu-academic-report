"""Build a generic three-level/restart/wrapping fixture, without private data."""
import argparse
from pathlib import Path
from docx import Document
from docx.shared import Mm
from report_core import ensure_styles,new_numbering,apply_heading,set_font


def build(output):
    doc=Document();s=doc.sections[0]
    s.page_width=Mm(210);s.page_height=Mm(297)
    s.top_margin=s.bottom_margin=Mm(25.4);s.left_margin=s.right_margin=Mm(31.7)
    ensure_styles(doc);num=new_numbering(doc)
    cases=[(1,'实验方法'),(2,'参数设置'),(3,'输入检查'),(3,'输出检查'),
           (2,'边界条件'),(3,'用于检查长标题换行后仍保持顶格且不会继承原有两字符缩进的通用排版样例'),
           (1,'实验结果'),(2,'结果核对'),(3,'编号重新开始')]
    for level,title in cases:
        apply_heading(doc.add_paragraph(title),level,num)
        p=doc.add_paragraph(style='SZUBody')
        set_font(p.add_run('这是通用排版测试文字，用于核对层级、间距、换行和保存重开后的编号，不代表任何真实实验结论。'),10.5,latin='Times New Roman')
    doc.core_properties.author='';doc.core_properties.last_modified_by='';doc.core_properties.comments=''
    Path(output).parent.mkdir(parents=True,exist_ok=True);doc.save(output)

if __name__=='__main__':
    p=argparse.ArgumentParser(description=__doc__);p.add_argument('output',type=Path)
    build(p.parse_args().output)
