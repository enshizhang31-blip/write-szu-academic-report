"""Build an anonymous three-line-table specimen; all numbers are illustrative."""
from pathlib import Path
import tempfile
from docx import Document
from docx.shared import Mm, Pt
from report_core import ensure_styles, new_numbering, apply_heading, set_font, digest
from report_tables import format_data_table
from report_elements import captions
from code_box import add_code_box

def build(output):
    d=Document();s=d.sections[0]
    s.page_width=Mm(210);s.page_height=Mm(297)
    s.top_margin=s.bottom_margin=Mm(25.4);s.left_margin=s.right_margin=Mm(27)
    ensure_styles(d);nid=new_numbering(d);caps=[]
    def heading(text):apply_heading(d.add_paragraph(text),1,nid)
    def body(text):
        p=d.add_paragraph(style='SZUBody');p.paragraph_format.space_before=Pt(6)
        set_font(p.add_run(text),10.5,latin='Times New Roman');return p
    def tab(title,rows,align,widths,header=1):
        cap=d.add_paragraph(title)
        t=d.add_table(rows=len(rows),cols=len(rows[0]))
        for row,values in zip(t.rows,rows):
            for c,text in zip(row.cells,values):c.text=text
        cfg={'header_rows':header,'column_alignments':align,'column_widths_pt':widths}
        format_data_table(t,cfg)
        caps.append((cap,t))
        return t
    heading('学术三线表格式示例')
    body('本文件仅用于排版验收。所有名称和数值均为匿名示例，不代表实际实验结果。表头、短字段及数值居中，说明文字列左对齐；表内均为五号字，不加粗。')
    tab('表1　数值型数据示例',[
        ['方案','样本数 / 个','耗时 / s','误差 / %'],
        ['方案A','100','0.50','2.10'],['方案B','100','0.75','1.80'],['方案C','100','1.00','1.50']],
        ['center']*4,[90,100,125,125])
    body('数值保留输入时的小数位数，工具不补零、不推断最优结果。顶线和底线为1.5磅，表头下横线为0.75磅。')
    tab('表2　短字段与长说明混合示例',[
        ['项目','说明'],['输入','以原始记录作为输入，保持字段含义和排列顺序。'],
        ['格式规则','说明列采用左对齐。较长文字自然换行，单元格使用相同字号和上下边距，避免居中后的多行文字难以连续阅读。'],
        ['结果说明','所有行采用白色背景，表头和数据不使用加粗或彩色来强调。']],
        ['center','left'],[100,340])
    body('代码使用独立代码框，不套用三线表。以下仅展示格式，不代表实验实现。')
    add_code_box(d,'values = [0.50, 0.75, 1.00]\nfor value in values:\n    print(value)')
    d.add_page_break();heading('多行表头与跨页示例')
    body('下表用于检查合并表头、两层表头重复及长表分页。每行说明均为匿名占位内容。长表保留可编辑表格结构，不将每一行转成图片。')
    rows=[['批次','示例指标','','说明'],['编号','耗时 / s','误差 / %','记录说明']]
    rows += [[f'{i:02d}','0.50','2.10',f'匿名记录{i:02d}：保持原始数值与文本，不对数据作推断。'] for i in range(1,51)]
    t=tab('表3　合并表头和跨页长表',rows,['center','center','center','left'],[55,75,75,235],2)
    merged=t.cell(0,1).merge(t.cell(0,2))
    for p in list(merged.paragraphs)[1:]:
        if not p.text:p._p.getparent().remove(p._p)
    format_data_table(t,{'header_rows':2,'column_alignments':['center','center','center','left']})
    body('跨页检查重点是表头重复、栏目对应、文字完整和边线连续。两款软件允许存在合理分页差异。')
    for attr in ('author','last_modified_by','comments','subject','keywords'):setattr(d.core_properties,attr,'')
    d.core_properties.title='学术三线表匿名格式示例'
    output=Path(output);output.parent.mkdir(parents=True,exist_ok=True)
    with tempfile.TemporaryDirectory(dir=output.parent) as tmp:
        source=Path(tmp)/'source.docx';d.save(source)
        from report_core import paragraphs, tables
        ps=paragraphs(d);ts=tables(d)
        entries=[{'paragraph_index':next(i for i,p in enumerate(ps) if p._p is cap._p),'expected_text':cap.text,
                  'table_index':next(i for i,x in enumerate(ts) if x._tbl is t._tbl),'kind':'table'} for cap,t in caps]
        captions(source,output,{'source_sha256':digest(source),'captions':entries},generated_all=True)
    return output

if __name__=='__main__':
    import argparse
    p=argparse.ArgumentParser(description=__doc__);p.add_argument('output');a=p.parse_args();print(build(a.output))
