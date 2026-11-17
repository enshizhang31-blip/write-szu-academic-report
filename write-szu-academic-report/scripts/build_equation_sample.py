"""Build a generic equation/caption validation sample (no personal or experimental data)."""
import argparse
from pathlib import Path
from docx import Document
from docx.shared import Mm
from report_core import *
from report_equations import equations
from report_elements import captions
from code_box import add_code_box


def build(out,editor,pandoc=None):
    out=Path(out);out.mkdir(parents=True,exist_ok=True)
    d=Document();s=d.sections[0];s.page_width=Mm(210);s.page_height=Mm(297)
    s.top_margin=s.bottom_margin=Mm(25);s.left_margin=s.right_margin=Mm(30)
    ensure_styles(d);nid=new_numbering(d)
    apply_heading(d.add_paragraph('公式与题注排版验证样例'),1,nid)
    d.add_paragraph('本文件仅验证排版与软件兼容性，不代表任何已完成实验。')
    expressions=([r'n=2^q,\quad N=n^2=4^q,\quad d=0,1,\ldots,N-1',r'\Delta=\frac{L}{n-1}',r'(x,y)=(m+i\Delta,m+j\Delta)',r'r=\sqrt{x^2+y^2}',r'S=\sum_{i=1}^{n} i^2',r'A=\begin{bmatrix}a_{11}&a_{12}\\a_{21}&a_{22}\end{bmatrix}',r'\begin{aligned}x&=m+i\Delta\\y&=m+j\Delta\end{aligned}'] if editor=='wps' else ['n=2^q, N=n^2=4^q, d=0,1,…,N-1','Δ=L/(n-1)','(x,y)=(m+iΔ,m+jΔ)','r=√(x^2+y^2)'])
    for i,expr in enumerate(expressions):
        d.add_paragraph('公式占位'+str(i))
    d.add_paragraph('由式 REF 定义网格规模；变量含义应在正式报告中逐一解释。')
    d.add_paragraph('行内表达式 INLINE 与正文处于同一段落。')
    apply_heading(d.add_paragraph('表题位置与长表跨页'),2,nid)
    t=d.add_table(rows=33 if editor=='wps' else 4,cols=2)
    t.cell(0,0).text='检查项目';t.cell(0,1).text='核对内容'
    for i,row in enumerate(t.rows[1:],1):
        row.cells[0].text=f'示例条目{i}'
        row.cells[1].text='检查0.5磅连续边框、交替底色、跨页表头与完整文字。'
    d.add_paragraph('表1排版验证项目')
    d.add_paragraph('注：表内文字仅用于排版测试，不是实验结果。')
    add_code_box(d,'value = n ** 2\nprint(value)')
    d.add_paragraph('代码框保留9磅字体与原有缩进。')
    source=out/'source.docx';d.save(source)
    draft=out/'formatted.docx';format_document(source,draft,generated_all=True)
    ps=paragraphs(Document(draft));entries=[]
    for i,expr in enumerate(expressions):
        text='公式占位'+str(i)
        entries.append({'paragraph_index':next(j for j,p in enumerate(ps) if p.text==text),'expected_text':text,'id':'eq'+str(i),'syntax':'latex' if editor=='wps' else 'unicodemath','source':expr,'referenced':i==0})
    p=next(p for p in ps if 'INLINE' in p.text);idx=ps.index(p)
    entries.append({'paragraph_index':idx,'expected_text':p.text,'id':'inline','syntax':'latex' if editor=='wps' else 'unicodemath','source':'x^2','mode':'inline','start':p.text.index('INLINE'),'end':p.text.index('INLINE')+6})
    p=next(p for p in ps if 'REF' in p.text)
    plan={'source_sha256':digest(draft),'equations':entries,'references':[{'paragraph_index':ps.index(p),'expected_text':p.text,'equation_id':'eq0','start':p.text.index('REF'),'end':p.text.index('REF')+3}]}
    write_json(out/'equations-plan.json',plan)
    math=out/'math.docx';equations(draft,math,plan,editor,generated_all=True,pandoc=pandoc)
    ps=paragraphs(Document(math));cap=next(p for p in ps if p.text.startswith('表1'));note=next(p for p in ps if p.text.startswith('注：'))
    plan={'source_sha256':digest(math),'captions':[{'paragraph_index':ps.index(cap),'expected_text':cap.text,'table_index':0,'notes':[{'paragraph_index':ps.index(note),'expected_text':note.text}]}]}
    write_json(out/'caption-plan.json',plan)
    final=out/'sample.docx';captions(math,final,plan,generated_all=True)
    result=audit(Document(final),path=final);write_json(out/'audit.json',result)
    if result['errors']:raise RuntimeError(result['issues'])
    print(final)


if __name__=='__main__':
    p=argparse.ArgumentParser(description=__doc__);p.add_argument('output_dir',type=Path);p.add_argument('--editor',choices=['wps','word'],default='wps');p.add_argument('--pandoc',type=Path)
    a=p.parse_args();build(a.output_dir,a.editor,a.pandoc)
