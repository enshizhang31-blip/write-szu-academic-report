"""Discover legacy captions and review each rendered finding independently."""
import hashlib
import json
import re
from collections import Counter
from docx.oxml.ns import qn
from report_core import paragraphs, tables, table_role, pid, table_id, effective_run, effective_p, value

LABEL = re.compile(r'^(图|表)\s*(\d+)\s*(\S.*)$')

def neighbour(el, direction):
    step = 'getprevious' if direction == 'before' else 'getnext'
    el = getattr(el, step)()
    while el is not None and el.tag == qn('w:p') and not el.xpath('.//w:t | .//w:drawing | .//w:pict | .//w:br | .//w:sectPr'):
        el = getattr(el, step)()
    return el

def table_kind(t):
    role = table_role(t)
    if role != 'data': return role
    text = ''.join(t._tbl.xpath('.//w:t/text()'))
    if re.search('指导教师|成绩评定|教师签字', text): return 'form'
    # A single-column narrative table is not automatically a data table.
    if len(t.columns) == 1: return 'review'
    return 'data'

def inventory(doc):
    ps = paragraphs(doc); ts = tables(doc); caps = []
    by_element = {t._tbl:i for i,t in enumerate(ts)}
    for i,p in enumerate(ps):
        m = LABEL.match(p.text.strip())
        if not m: continue
        before, after = neighbour(p._p,'before'), neighbour(p._p,'after')
        adjacent_table = next((by_element[e] for e in (after,before) if e in by_element),None)
        visual = before is not None and bool(before.xpath('.//w:drawing | .//w:pict'))
        styled = p.style.name in ('SZUCaption','SZUTableCaption','SZUFigureCaption','Caption','题注')
        # Exclude explanatory prose, including a paragraph beginning with 图27.
        if not styled and not (effective_p(p,'jc') == 'center' and ((m[1]=='表' and adjacent_table is not None) or (m[1]=='图' and visual))): continue
        caps.append({'paragraph_index':i,'paragraph_id':pid(p._p),'kind':'table' if m[1]=='表' else 'figure',
                     'number':int(m[2]),'text':p.text,'table_index':adjacent_table if m[1]=='表' else None,
                     'position':'above' if after in by_element else ('below' if before in by_element else None)})
    return {'captions':caps,'tables':[{'table_index':i,'table_id':table_id(t),'kind':table_kind(t),
             'rows':len(t.rows),'columns':len(t.columns),'caption_paragraphs':[c['paragraph_index'] for c in caps if c['table_index']==i]} for i,t in enumerate(ts)]}

def audit_quality(doc):
    data=inventory(doc); ps=paragraphs(doc); issues=[]
    def add(rule,severity='error',**kw): issues.append(dict(rule=rule,severity=severity,**kw))
    for t in data['tables']:
        if t['kind']=='review': add('table_purpose_requires_review','warning',table=t['table_index'])
        if t['kind']!='data': continue
        n=len(t['caption_paragraphs'])
        if n!=1: add('data_table_caption_missing' if n==0 else 'data_table_caption_ambiguous',table=t['table_index'])
        actual=tables(doc)[t['table_index']]
        borders=actual._tbl.tblPr.find(qn('w:tblBorders'))
        for edge in ('top','left','bottom','right','insideH','insideV'):
            if (value(borders,edge),value(borders,edge,'sz'),value(borders,edge,'color'))!=('single','4','000000'):
                add('discovered_data_border_spec',table=t['table_index'],edge=edge)
        for el in actual._tbl.xpath('./w:tr/w:tblPrEx/w:tblBorders/* | ./w:tr/w:tc/w:tcPr/w:tcBorders/*'):
            if (el.get(qn('w:val')),el.get(qn('w:sz')),el.get(qn('w:color')))!=('single','4','000000'):
                add('discovered_border_override',table=t['table_index'])
    for c in data['captions']:
        p=ps[c['paragraph_index']]; loc={'paragraph':c['paragraph_index']}
        if c['kind']=='table' and c['position']!='above': add('discovered_table_caption_not_above',**loc)
        if c['kind']=='table' and c['table_index'] is None: add('caption_table_association_missing',**loc)
        for r in p.runs:
            if not r.text.strip():continue
            f=effective_run(doc,p,r)
            if f.get('size')!='18' or f.get('bold') in ('1','true'): add('discovered_caption_font_size_or_bold',**loc);break
            if re.search('[\u3400-\u9fff]',r.text) and f.get('eastAsia') not in ('SimSun','宋体'):add('discovered_caption_chinese_font',**loc)
            if re.search('[A-Za-z0-9]',r.text) and (f.get('ascii')!='Times New Roman' or f.get('hAnsi')!='Times New Roman'):add('discovered_caption_latin_font',**loc)
        if effective_p(p,'jc')!='center':add('discovered_caption_not_centered',**loc)
    for kind in ('table','figure'):
        numbers=[c['number'] for c in data['captions'] if c['kind']==kind]
        if len(set(numbers))!=len(numbers):add('caption_duplicate_number',kind=kind)
        # Table order is based on the associated table, not on a misplaced caption.
        ordered=sorted((c for c in data['captions'] if c['kind']==kind),key=lambda c:c['table_index'] if kind=='table' and c['table_index'] is not None else c['paragraph_index'])
        if [c['number'] for c in ordered]!=list(range(1,len(ordered)+1)):add('caption_number_sequence',kind=kind)
    blanks=[]
    for i,p in enumerate(doc.paragraphs):
        empty=not p.text.strip() and not p._p.xpath('.//w:drawing | .//w:pict | .//w:sectPr | .//w:br')
        if empty:blanks.append(i)
        else:
            if len(blanks)>=3:add('consecutive_empty_paragraphs','warning',paragraphs=blanks)
            blanks=[]
    if len(blanks)>=3:add('consecutive_empty_paragraphs','warning',paragraphs=blanks)
    return issues

def bind_risks(risks, backend, pdf_hash, out):
    """IDs include region and occurrence; never silently truncate findings."""
    from pathlib import Path
    from report_core import digest
    for i,r in enumerate(risks):
        if not r.get('evidence_image'):
            r['evidence_image']=f"page-{r['page']}.png"
            r['evidence_sha256']=digest(Path(out)/r['evidence_image'])
        key=[backend,pdf_hash,r.get('page'),r.get('bbox_px'),r['rule'],i]
        r['id']=hashlib.sha256(json.dumps(key,sort_keys=True).encode()).hexdigest()[:24]
    return risks

def review_pending(risks, records):
    expected={r.get('id') for r in risks}; pending=[]
    if None in expected:return ['render_risk_ids_missing_rerender_required']
    counts=Counter(x.get('id') for x in records)
    for r in risks:
        matches=[x for x in records if x.get('id')==r['id']]
        if len(matches)!=1 or matches[0].get('status') not in ('false_positive','accepted_exception') or not matches[0].get('reason','').strip():
            pending.append('risk_unresolved:'+r['id'])
    if set(counts)-expected or any(n!=1 for n in counts.values()):pending.append('risk_review_stale_or_duplicate')
    # A real fix changes the source/render hashes: it must be rendered again.
    return pending
