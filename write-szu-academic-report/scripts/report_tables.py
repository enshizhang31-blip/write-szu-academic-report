"""Three-line academic tables and explicit, hash-bound table migrations."""
import json
import re
from copy import deepcopy
from docx.oxml.ns import qn
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt
from docx.text.run import Run
from report_core import (node, value, canon, tables, paragraphs, table_id, pid,
                         set_font, effective_run, effective_p, issue)

PREFIX = 'SZU_THREE_LINE:'
TOP_BOTTOM = 12  # OOXML eighths of a point: 1.5 pt
HEADER_LINE = 6  # 0.75 pt
TABLE_SIZE = 10.5


def table_p(doc, p, tag, attr='val'):
    """Resolve paragraph defaults omitted by Word's save optimization."""
    result=effective_p(p,tag,attr)
    if result is not None:return result
    defaults=doc.styles.element.find(qn('w:docDefaults'))
    if defaults is not None:
        pp=defaults.find(qn('w:pPrDefault'))
        result=value(pp.find(qn('w:pPr')) if pp is not None else None,tag,attr)
        if result is not None:return result
    if tag=='jc':return 'right' if table_p(doc,p,'bidi') in ('1','true') else 'left'
    return None


def border_signature(b):
    result={}
    if b is not None:
        for edge in b:
            val=edge.get(qn('w:val'))
            result[edge.tag]=('none',) if val in ('nil','none') else (
                val,edge.get(qn('w:sz')),edge.get(qn('w:color')),
                edge.get(qn('w:space'),'0'),edge.get(qn('w:themeColor')))
    return result


def neutral_table_style(t):
    # WPS adds Normal Table with margins only. Do not exempt arbitrary styles.
    from report_core import style_chain
    for st in style_chain(t.style):
        if st.element.xpath('./w:rPr | ./w:pPr | ./w:tcPr | ./w:trPr | ./w:tblStylePr'):
            return False
        pr=st.element.find(qn('w:tblPr'))
        if pr is not None:
            for x in pr:
                if x.tag==qn('w:tblCellMar'):continue
                if x.tag==qn('w:tblInd') and x.get(qn('w:w'))=='0':continue
                return False
    return True


def config(t):
    raw = value(t._tbl.tblPr, 'tblDescription') or ''
    return json.loads(raw[len(PREFIX):]) if raw.startswith(PREFIX) else None


def validated_config(t, options=None):
    options = options or config(t) or {}
    n = len(t.columns)
    h = options.get('header_rows', 1)
    aligns = options.get('column_alignments', ['center'] * n)
    aux = options.get('auxiliary_after_rows', [])
    if type(h) is not int or not 1 <= h < len(t.rows):
        raise ValueError('A data table needs explicit header rows and at least one data row')
    if len(aligns) != n or any(a not in ('center', 'left') for a in aligns):
        raise ValueError('column_alignments must give center/left for every grid column')
    if len(set(aux)) != len(aux) or any(type(i) is not int or not h <= i < len(t.rows)-1 for i in aux):
        raise ValueError('Auxiliary lines require distinct zero-based nonfinal data-row indices')
    if t._tbl.tblPr.find(qn('w:tblpPr')) is not None:
        raise ValueError('Floating table requires layout review')
    for ri, row in enumerate(t.rows):
        if row._tr.xpath('./w:trPr/w:gridBefore | ./w:trPr/w:gridAfter'):
            raise ValueError('Incomplete table grid requires review')
        if len(row.cells) != n:
            raise ValueError('Irregular table grid requires review')
        if ri == h and any(c.vMerge == 'continue' for c in row._tr.tc_lst):
            raise ValueError('A vertical merge crosses the header/data boundary')
        for ci, cell in enumerate(row.cells):
            if ri >= h and cell._tc.grid_span > 1:
                cols = [j for j, c in enumerate(row.cells) if c._tc is cell._tc]
                if len({aligns[j] for j in cols}) > 1:
                    raise ValueError('Merged data cell has conflicting column alignments')
    for ri in aux:
        if any(c.vMerge == 'continue' for c in t.rows[ri+1]._tr.tc_lst):
            raise ValueError('Auxiliary line crosses a vertical merge')
    return {'version': 1, 'header_rows': h, 'column_alignments': list(aligns),
            'auxiliary_after_rows': list(aux)}


def available_width(t):
    from report_elements import content_width
    from docx.text.paragraph import Paragraph
    # A proxy at the table position selects the right section/outer cell.
    width = content_width(t.part.document, Paragraph(t._tbl, t._parent))
    outer = t._tbl.xpath('ancestor::w:tc')
    if outer:
        cp = outer[-1].find(qn('w:tcPr'))
        margins = cp.find(qn('w:tcMar')) if cp is not None else None
        parent = outer[-1].getparent().getparent().find(qn('w:tblPr'))
        defaults = parent.find(qn('w:tblCellMar')) if parent is not None else None
        width -= sum(int(value(margins, side, 'w') or value(defaults, side, 'w') or 108)
                     for side in ('left', 'right'))
    return width


def direct_cells(t):
    for ri, row in enumerate(t.rows):
        seen = set()
        for ci, cell in enumerate(row.cells):
            if cell._tc in seen: continue
            seen.add(cell._tc)
            yield ri, ci, cell


def format_data_table(t, options=None):
    cfg = validated_config(t, options)
    h = cfg['header_rows']
    widths_pt = (options or {}).get('column_widths_pt')
    old = [int(c.get(qn('w:w'))) for c in t._tbl.tblGrid]
    if widths_pt is not None:
        if len(widths_pt) != len(old) or any(type(w) not in (float, int) or not 0 < w < 10000 for w in widths_pt):
            raise ValueError('column_widths_pt must contain a positive width for every grid column')
        widths = [round(w * 20) for w in widths_pt]
    else:
        widths = old
    available = available_width(t)
    if available <= 0 or not widths or min(widths) <= 0:
        raise ValueError('Unknown usable table width')
    if sum(widths) > available:
        factor = available / sum(widths)
        widths = [max(1, int(w * factor)) for w in widths]
        widths[-1] += available - sum(widths)
    t.style = None
    t.autofit = False
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    pr = t._tbl.tblPr
    for tag in ('tblCellSpacing', 'tblInd', 'tblLook'):
        for el in list(pr.findall(qn('w:' + tag))): pr.remove(el)
    b = node(pr, 'tblBorders')
    for el in list(b): b.remove(el)
    for edge in ('top', 'bottom', 'left', 'right', 'insideH', 'insideV'):
        node(b, edge, val='single' if edge in ('top', 'bottom') else 'nil',
             sz=TOP_BOTTOM if edge in ('top', 'bottom') else 0, color='000000', space=0)
    node(pr, 'tblW', w=sum(widths), type='dxa')
    for c, w in zip(t._tbl.tblGrid, widths): c.set(qn('w:w'), str(w))
    for ri, row in enumerate(t.rows):
        rp = row._tr.get_or_add_trPr()
        for tag in ('tblCellSpacing', 'trHeight', 'tblHeader', 'cantSplit'):
            for el in list(rp.findall(qn('w:' + tag))): rp.remove(el)
        for el in list(row._tr.findall(qn('w:tblPrEx'))): row._tr.remove(el)
        if ri < h: node(rp, 'tblHeader')
        if ri < h or sum(len(c.text) for c in row.cells) < 900: node(rp, 'cantSplit')
        col = 0
        for tc in row._tr.tc_lst:
            span = tc.grid_span
            cp = tc.get_or_add_tcPr()
            node(cp, 'tcW', w=sum(widths[col:col+span]), type='dxa'); col += span
            for tag in ('tcBorders', 'shd', 'tcMar', 'noWrap', 'tcFitText'):
                for el in list(cp.findall(qn('w:' + tag))): cp.remove(el)
            node(cp, 'shd', val='clear', color='auto', fill='FFFFFF')
            margins = node(cp, 'tcMar')
            for side in ('top', 'bottom', 'left', 'right'):
                node(margins, side, w=60 if side in ('top','bottom') else 100, type='dxa')
            if ri == h-1 or ri in cfg['auxiliary_after_rows']:
                node(node(cp, 'tcBorders'), 'bottom', val='single', sz=HEADER_LINE, color='000000', space=0)
    for ri, ci, cell in direct_cells(t):
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        align = 'center' if ri < h else cfg['column_alignments'][ci]
        for p in cell.paragraphs:
            pf = p.paragraph_format
            ind = node(p._p.get_or_add_pPr(), 'ind'); ind.attrib.clear()
            pf.left_indent = pf.right_indent = pf.first_line_indent = Pt(0)
            pf.space_before = pf.space_after = Pt(0); pf.line_spacing = 1.0
            pf.alignment = WD_ALIGN_PARAGRAPH.CENTER if align == 'center' else WD_ALIGN_PARAGRAPH.LEFT
            pf.keep_with_next = ri < h  # retain entire header and first data row
            pf.keep_together = False
            for r in (Run(el,p) for el in p._p.xpath('.//w:r')):
                set_font(r, TABLE_SIZE, latin='Times New Roman')
                node(r._r.get_or_add_rPr(), 'color', val='000000')
    node(pr, 'tblDescription', val=PREFIX + json.dumps(cfg, separators=(',', ':')))
    return cfg


def audit_data_table(doc, t, index, native_single=False):
    issues = []
    def add(rule, **kw): issue(issues, rule, table=index, **kw)
    try: cfg = validated_config(t)
    except (ValueError, TypeError, json.JSONDecodeError) as e:
        add('table_configuration_requires_review', detail=str(e)); return issues
    h = cfg['header_rows']; b = t._tbl.tblPr.find(qn('w:tblBorders'))
    for edge in ('top', 'bottom'):
        if (value(b,edge), value(b,edge,'sz'), value(b,edge,'color')) != ('single',str(TOP_BOTTOM),'000000'):
            add('three_line_outer_border', edge=edge)
    for edge in ('left','right','insideH','insideV','start','end'):
        if value(b,edge) not in (None,'nil','none'): add('three_line_extra_border', edge=edge)
    if not neutral_table_style(t): add('table_style_border_conflict')
    if value(t._tbl.tblPr,'jc') != 'center': add('table_alignment')
    if t._tbl.xpath('./w:tblPr/w:tblCellSpacing | ./w:tr/w:trPr/w:tblCellSpacing | ./w:tr/w:tblPrEx/w:tblCellSpacing'):
        add('table_spacing_or_row_border_override')
    for rb in t._tbl.xpath('./w:tr/w:tblPrEx/w:tblBorders'):
        if border_signature(rb)!=border_signature(b):add('table_spacing_or_row_border_override')
    try:
        widths = [int(c.get(qn('w:w'))) for c in t._tbl.tblGrid]
        if sum(widths) > available_width(t)+2: add('table_width_overflow')
        if int(value(t._tbl.tblPr,'tblW','w') or 0) != sum(widths): add('table_width_grid_mismatch')
    except (ValueError, TypeError): add('table_width_requires_review')
    for ri, row in enumerate(t.rows):
        rp = row._tr.trPr
        if (value(rp,'tblHeader') not in ('0','false') and rp is not None and rp.find(qn('w:tblHeader')) is not None) != (ri<h):
            add('table_repeat_header_missing_or_wrong', row=ri)
        if value(rp,'trHeight','hRule') == 'exact': add('fixed_row_height', row=ri)
        expected_line = ri == h-1 or ri in cfg['auxiliary_after_rows']
        for tc in row._tr.tc_lst:
            cp=tc.tcPr; cb=cp.find(qn('w:tcBorders')) if cp is not None else None
            if expected_line and (value(cb,'bottom'),value(cb,'bottom','sz'),value(cb,'bottom','color')) != ('single',str(HEADER_LINE),'000000'):
                add('three_line_header_or_auxiliary_border', row=ri)
            if cb is not None:
                for edge in cb:
                    if edge.get(qn('w:val')) in ('nil','none'): continue
                    if not (expected_line and edge.tag == qn('w:bottom')): add('three_line_cell_border_override', row=ri)
            if value(cp,'shd','fill') != 'FFFFFF' or value(cp,'shd') not in (None,'clear'):
                add('table_fill', row=ri)
            mar=cp.find(qn('w:tcMar')) if cp is not None else None
            if any(value(mar,side,'w')!=str(60 if side in ('top','bottom') else 100) for side in ('top','bottom','left','right')):
                add('table_cell_margins',row=ri)
    for ri, ci, cell in direct_cells(t):
        expected = 'center' if ri < h else cfg['column_alignments'][ci]
        if cell.vertical_alignment != WD_CELL_VERTICAL_ALIGNMENT.CENTER: add('table_vertical_alignment',row=ri,column=ci)
        for p in cell.paragraphs:
            if table_p(doc,p,'jc') != expected: add('table_text_alignment', row=ri, column=ci)
            line=table_p(doc,p,'spacing','line')
            rule=table_p(doc,p,'spacing','lineRule')
            # Accept omitted defaults only on an actual Word roundtrip with single spacing
            # confirmed across the whole native table. Never ignore conflicting XML.
            if (line,rule)!=('240','auto') and not (native_single and line in (None,'240') and rule in (None,'auto')):
                add('table_line_spacing',row=ri)
            if any(table_p(doc,p,'spacing',k) not in (None,'0') for k in ('before','after')) or any(table_p(doc,p,'ind',k) not in (None,'0') for k in ('left','right','firstLine','leftChars','rightChars','firstLineChars','hanging','hangingChars')):
                add('table_paragraph_spacing_or_indent',row=ri)
            for r in (Run(el,p) for el in p._p.xpath('.//w:r')):
                if not r.text.strip(): continue
                f=effective_run(doc,p,r)
                if f.get('size') != '21' or f.get('bold') in ('1','true'): add('table_font_size_or_bold',row=ri)
                if re.search('[\u3400-\u9fff]',r.text) and f.get('eastAsia') not in ('SimSun','宋体'): add('table_chinese_font',row=ri)
                if re.search('[A-Za-z0-9]',r.text) and (f.get('ascii')!='Times New Roman' or f.get('hAnsi')!='Times New Roman'): add('table_latin_font',row=ri)
                if f.get('color') not in ('000000','auto',None) or f.get('theme_color'): add('table_text_color',row=ri)
    return issues


def migrate_tables(source, output, plan, manifest=None, manifest_out=None, generated_all=False):
    from report_elements import begin, finish, stable_id, locate, check_scope, ensure_element_styles, format_caption
    from report_quality import table_kind
    d,m,meta=begin(source,output,plan,manifest,manifest_out,generated_all)
    ts=tables(d); changed=set(); details=[]; used=set()
    entries=plan.get('tables',[])
    if not entries: raise ValueError('Plan must contain tables')
    for entry in entries:
        matches=[t for i,t in enumerate(ts) if (table_id(t)==entry['table_id'] if 'table_id' in entry else i==entry.get('table_index'))]
        if len(matches)!=1: raise ValueError('Missing/duplicate table target')
        t=matches[0]
        if t._tbl in used: raise ValueError('Duplicate table target')
        used.add(t._tbl)
        kind=table_kind(t)
        if kind not in ('data','review') or (kind=='review' and entry.get('confirm_data_table') is not True):
            raise ValueError('Only explicitly confirmed data tables may be converted')
        rec=next((r for r in (m or {}).get('tables',[]) if r['id']==table_id(t)),None)
        if rec and (rec.get('layout') or rec.get('role')=='form'): raise ValueError('Layout/form is not a data table')
        if rec and entry.get('authorize_protected') is not True: raise ValueError('Protected table requires authorize_protected=true')
        if t._tbl.xpath('./w:tr/w:tc/w:tcPr/w:gridSpan | ./w:tr/w:tc/w:tcPr/w:vMerge') and 'header_rows' not in entry:
            raise ValueError('Merged table needs explicit header_rows')
        before=deepcopy(rec) if rec else canon(t._tbl)
        text_before=t._tbl.xpath('.//w:t/text()')
        format_data_table(t,entry)
        if text_before!=t._tbl.xpath('.//w:t/text()'): raise ValueError('Table text changed')
        # Only direct cell paragraphs are authorized. Nested tables retain their own contracts.
        for _,_,c in direct_cells(t):
            for p in c.paragraphs: changed.add(stable_id(p))
        if rec:
            rec.update(properties=canon(t._tbl.tblPr,('tblCaption',)),grid=canon(t._tbl.tblGrid),
                       rows=[[canon(r._tr.trPr),[canon(c._tc.tcPr) for c in r.cells]] for r in t.rows])
        details.append({'table_id':table_id(t),'before':before,'after':deepcopy(rec) if rec else canon(t._tbl),'authorization':entry})
        if entry.get('caption'):
            ce=entry['caption'];p=locate(d,ce);check_scope(p,m,ce)
            if p._p.getnext() is not t._tbl or not p.text.startswith('表'): raise ValueError('Caption must already directly precede its table; use captions for relocation')
            ensure_element_styles(d)
            left=max(0,(available_width(t)-sum(int(c.get(qn('w:w'))) for c in t._tbl.tblGrid))//2)
            format_caption(p,'table',left,left);changed.add(stable_id(p))
            # Retain existing association records with updated geometry.
            existing=next((c for c in meta['captions'] if c['paragraph_id']==pid(p._p)),None)
            if existing: existing.update(left=left,right=left)
            else: meta['captions'].append({'paragraph_id':pid(p._p),'kind':'table','text':p.text,
                                          'table_id':table_id(t),'left':left,'right':left,'notes':[]})
    from report_elements import put_metadata
    put_metadata(d,meta)
    return finish(d,source,output,m,manifest_out,changed,'authorized_three_line_tables',details)


def audit_table_roundtrip(original, saved, word_spacing=None):
    """Check actual saved table content, configuration and effective formatting."""
    from report_quality import table_kind
    before=tables(original);after=tables(saved);issues=[]
    if len(before)!=len(after):
        issue(issues,'roundtrip_table_count_changed');return issues
    for i,(a,b) in enumerate(zip(before,after)):
        if table_kind(a)!='data':continue
        # Office may split a single run at script/language boundaries on save.
        # Compare text per paragraph, preserving paragraph and cell order.
        text_a=[''.join(p.xpath('.//w:t/text()')) for p in a._tbl.xpath('.//w:p')]
        text_b=[''.join(p.xpath('.//w:t/text()')) for p in b._tbl.xpath('.//w:p')]
        if text_a!=text_b:
            issue(issues,'roundtrip_table_text_changed',table=i)
        if config(a)!=config(b):issue(issues,'roundtrip_table_configuration_changed',table=i)
        native=False
        if word_spacing and len(word_spacing)==len(after) and not any(t._tbl.xpath('ancestor::w:tbl') for t in after):
            item=word_spacing[i]
            native=item.get('rule')==0 and item.get('rows')==len(b.rows)
        issues.extend(audit_data_table(saved,b,i,native))
    return issues
