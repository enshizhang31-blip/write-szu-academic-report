"""Explicit, hash-bound equation/caption edits with retained protection history."""
import json
import re
from copy import deepcopy
from pathlib import Path
from uuid import uuid4
from lxml import etree
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.part import Part
from docx.opc.packuri import PackURI
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt
from report_core import (paragraphs, tables, pid, table_id, node, value, canon, digest,
                         audit_protection, set_font, LAYOUT_P, save_new, write_json, issue)

META_NAME='/customXml/szu-report-elements.xml'
CAPTIONS={'SZUFigureCaption','SZUTableCaption'}

def metadata_part(doc):
    return next((p for p in doc.part.package.parts if str(p.partname)==META_NAME),None)

def metadata(doc):
    p=metadata_part(doc)
    return json.loads(etree.fromstring(p.blob).text) if p else {'version':1,'equations':[],'captions':[],'references':[]}

def put_metadata(doc,data):
    root=etree.Element('szuReportElements');root.text=json.dumps(data,ensure_ascii=False)
    blob=etree.tostring(root,encoding='UTF-8',xml_declaration=True)
    p=metadata_part(doc)
    if p:p._blob=blob
    else:
        p=Part(PackURI(META_NAME),'application/xml',blob,doc.part.package)
        doc.part.relate_to(p,RT.CUSTOM_XML)

def ensure_element_styles(doc):
    for name in (*sorted(CAPTIONS),'SZUTableNote','SZUEquation'):
        if name in doc.styles:continue  # never rewrite a template-owned style
        st=doc.styles.add_style(name,WD_STYLE_TYPE.PARAGRAPH)
        st.base_style=None
        set_font(st,10.5 if name in ('SZUEquation','SZUTableCaption') else 9,latin='Times New Roman')
        pf=st.paragraph_format
        pf.first_line_indent=Pt(0);pf.left_indent=Pt(0);pf.right_indent=Pt(0)
        pf.line_spacing=1.0;pf.space_before=Pt(3 if name=='SZUEquation' else 0);pf.space_after=Pt(3)
        pf.keep_together=True;pf.keep_with_next=name=='SZUTableCaption'
        pf.alignment=WD_ALIGN_PARAGRAPH.LEFT if name=='SZUTableNote' else WD_ALIGN_PARAGRAPH.CENTER
        node(st.element.get_or_add_pPr(),'outlineLvl',val=9)

def stable_id(p):
    if not pid(p._p):p._p.set(qn('w14:paraId'),f'{(uuid4().int & 0x7fffffff) or 1:08X}')
    return pid(p._p)

def locate(doc,target):
    ps=paragraphs(doc)
    if 'paragraph_id' in target:
        hits=[p for p in ps if pid(p._p)==target['paragraph_id']]
        if len(hits)!=1:raise ValueError('Missing/duplicate paragraph_id')
        p=hits[0]
    else:
        i=target.get('paragraph_index')
        if type(i)!=int or not 0<=i<len(ps):raise ValueError('Invalid paragraph_index')
        p=ps[i]
    if 'expected_text' not in target or p.text!=target['expected_text']:
        raise ValueError('Stale target text; extract a fresh plan')
    return p

def check_scope(p,manifest,target):
    rows=p._p.xpath('ancestor::w:tr[1]')
    if rows and re.search(r'指导教师|成绩评定|教师签字',''.join(rows[0].xpath('.//w:t/text()'))):
        raise ValueError('Teacher form row cannot be an equation/caption target')
    if manifest and pid(p._p) in {r['id'] for r in manifest['paragraphs']}:
        if target.get('authorize_protected') is not True:
            raise ValueError('Protected target requires explicit authorize_protected=true')
        if re.search(r'指导教师|成绩评定|教师签字',p.text):
            raise ValueError('Teacher form cannot be an equation/caption target')

def begin(source,output,plan,manifest=None,manifest_out=None,generated_all=False):
    if Path(source).resolve()==Path(output).resolve() or Path(output).exists():
        raise ValueError('Output must be a new working copy')
    if plan.get('source_sha256')!=digest(source):raise ValueError('Stale plan source_sha256')
    if not manifest and not generated_all:raise ValueError('Use --manifest or --generated-all for a wholly generated document')
    if manifest and (not manifest_out or Path(manifest_out).exists()):raise ValueError('Provide a new --manifest-out')
    if manifest_out and Path(manifest_out).resolve()==Path(output).resolve():raise ValueError('Manifest and DOCX outputs must be different files')
    d=Document(source)
    if manifest and audit_protection(d,manifest,source):raise ValueError('Input fails protection audit')
    return d,deepcopy(manifest),metadata(d)

def finish(doc,source,output,manifest,manifest_out,changed,kind,details):
    if manifest:
        history=[]
        for record in manifest['paragraphs']:
            if record['id'] not in changed:continue
            p=next(p for p in paragraphs(doc) if pid(p._p)==record['id'])
            before=deepcopy(record);omit=LAYOUT_P if record['layout'] else ()
            record.update(text=p.text,xml=canon(p._p,omit),ppr=canon(p._p.pPr,omit),runs=[canon(r._r) for r in p.runs])
            history.append({'id':record['id'],'before':before,'after':deepcopy(record)})
        prior_order=manifest.get('authorized_paragraph_order',[r['id'] for r in manifest['paragraphs']])
        original={r['id'] for r in manifest['paragraphs']}
        order=[pid(p._p) for p in paragraphs(doc) if pid(p._p) in original]
        if set(order)!=original:raise ValueError('Protected paragraphs lost')
        manifest['authorized_paragraph_order']=order
        manifest.setdefault('transformations',[]).append({'kind':kind,'source_sha256':digest(source),
            'paragraphs':history,'order_before':prior_order,'order_after':order,'details':details})
        manifest['element_metadata']=metadata(doc)
        failures=audit_protection(doc,manifest)
        if failures:raise ValueError('Transformation violates protection: '+json.dumps(failures[:3],ensure_ascii=False))
    # Serialize and validate before publishing the requested output.
    import tempfile
    Path(output).parent.mkdir(parents=True,exist_ok=True)
    with tempfile.TemporaryDirectory(dir=Path(output).parent) as temp:
        candidate=Path(temp)/'candidate.docx';doc.save(candidate)
        if manifest:
            failures=audit_protection(Document(candidate),manifest,candidate)
            if failures:raise ValueError('Saved transformation violates protection: '+json.dumps(failures[:3]))
        candidate.replace(output)
    if manifest:write_json(manifest_out,manifest)
    return {'output':str(output),'sha256':digest(output),'manifest':str(manifest_out) if manifest else None,
            'changed_paragraphs':len(changed),'semantic_review':'pending','visual_review':'pending'}

def content_width(doc,p):
    cells=p._p.xpath('ancestor::w:tc')
    if cells:
        tc=cells[-1];width=value(tc.find(qn('w:tcPr')),'tcW','w')
        if not width:raise ValueError('Unknown cell width')
        return int(width)
    # Section properties terminate the section to which this paragraph belongs.
    top=p._p
    while top.getparent() is not doc.element.body:top=top.getparent()
    body=list(doc.element.body);following=body[body.index(top):]
    section=next((s for x in following for s in ([x] if x.tag==qn('w:sectPr') else x.iter(qn('w:sectPr')))),None)
    if section is None:raise ValueError('Missing section properties')
    cols=section.find(qn('w:cols'))
    if cols is not None and int(cols.get(qn('w:num'),'1'))>1:raise ValueError('Multi-column layout requires explicit review')
    page=section.find(qn('w:pgSz'));margins=section.find(qn('w:pgMar'))
    return int(page.get(qn('w:w')))-sum(int(margins.get(qn('w:'+k),'0')) for k in ('left','right','gutter'))

def format_caption(p,role,left=0,right=0):
    p.style={'table':'SZUTableCaption','figure':'SZUFigureCaption','note':'SZUTableNote'}[role]
    pr=p._p.get_or_add_pPr()
    for key in ('numPr','tabs'):
        for el in list(pr.findall(qn('w:'+key))):pr.remove(el)
    ind=node(pr,'ind');ind.attrib.clear()
    node(pr,'ind',left=left,right=right,firstLine=0)
    pf=p.paragraph_format
    pf.keep_with_next=role=='table';pf.keep_together=True
    pf.alignment=WD_ALIGN_PARAGRAPH.LEFT if role=='note' else WD_ALIGN_PARAGRAPH.CENTER
    pf.space_before=Pt(6 if role=='table' else 0);pf.space_after=Pt(6 if role=='table' else 3)
    pf.line_spacing=1.0
    for r in p.runs:set_font(r,10.5 if role=='table' else 9,latin='Times New Roman')

def captions(source,output,plan,manifest=None,manifest_out=None,generated_all=False):
    d,m,meta=begin(source,output,plan,manifest,manifest_out,generated_all)
    ensure_element_styles(d);ts=tables(d);edits=[];used=set();used_tables=set()
    entries=plan.get('captions',[])
    resolved=[None if e.get('create') else locate(d,e) for e in entries]
    for entry,p in zip(entries,resolved):
        if entry.get('create'):
            if entry.get('kind','table')!='table':raise ValueError('Creation supports table captions only')
            matches=[t for i,t in enumerate(ts) if (table_id(t)==entry['table_id'] if 'table_id' in entry else i==entry.get('table_index'))]
            if len(matches)!=1:raise ValueError('Creation requires one explicit table target')
            target=matches[0]
            from report_quality import table_kind
            if table_kind(target)!='data':raise ValueError('Only confirmed data tables accept new captions')
            protected=m and table_id(target) in {r['id'] for r in m['tables']}
            if protected and entry.get('authorize_protected') is not True:raise ValueError('New caption at protected table requires explicit authorization')
            text=entry.get('text','')
            if not re.match(r'^表\d+\S+',text):raise ValueError('Provide a numbered table title')
            from docx.text.paragraph import Paragraph
            el=OxmlElement('w:p');target._tbl.addprevious(el);p=Paragraph(el,target._parent);p.add_run(text)
        check_scope(p,m,entry)
        if p._p in used:raise ValueError('Duplicate caption target')
        used.add(p._p);role=entry.get('kind','table')
        if role not in ('table','figure'):raise ValueError('Caption kind must be table or figure')
        if not re.match('^'+('表' if role=='table' else '图')+r'\d+',p.text):raise ValueError('Caption must start with 图/表 immediately followed by its number')
        t=None;notes=[]
        if role=='table':
            if 'table_id' in entry:
                matches=[t for t in ts if table_id(t)==entry['table_id']]
                if len(matches)!=1:raise ValueError('Missing/duplicate table_id')
                t=matches[0]
            else:
                i=entry.get('table_index')
                if type(i)!=int or not 0<=i<len(ts):raise ValueError('Invalid table_index')
                t=ts[i]
            from report_core import table_role
            if t._tbl in used_tables:raise ValueError('Duplicate caption for table')
            used_tables.add(t._tbl)
            if table_role(t)!='data' or re.search('指导教师|成绩评定', ''.join(t._tbl.xpath('.//w:t/text()'))):raise ValueError('Only true data tables accept table captions')
            if t._tbl.tblPr.find(qn('w:tblpPr')) is not None:raise ValueError('Floating table requires review')
            if p._p.getparent() is not t._tbl.getparent():raise ValueError('Caption and table must share the same container')
            for nt in entry.get('notes',[]):
                n=locate(d,nt);check_scope(n,m,nt)
                if n._p in used or n._p.getparent() is not t._tbl.getparent():raise ValueError('Invalid or duplicate table note')
                used.add(n._p);notes.append(n)
        elif p._p.getprevious() is None or not p._p.getprevious().xpath('.//w:drawing | .//w:pict'):
            raise ValueError('Figure caption must directly follow its image paragraph')
        edits.append((entry,p,role,t,notes))
    changed=set();details=[]
    for entry,p,role,t,notes in edits:
        ident=stable_id(p);changed.add(ident);left=right=0
        record={'paragraph_id':ident,'kind':role,'text':p.text,'notes':[]}
        if t is not None:
            widths=[int(c.get(qn('w:w'))) for c in t._tbl.tblGrid]
            available=content_width(d,p);width=sum(widths)
            # Grid columns and section dimensions are rounded independently to twips.
            if not width or width>available+2:raise ValueError('Table exceeds container width; review layout first')
            available=max(available,width)  # at most 0.1 pt of serialization rounding
            align=value(t._tbl.tblPr,'jc') or 'left'
            left=(available-width)//2 if align=='center' else (available-width if align=='right' else int(value(t._tbl.tblPr,'tblInd','w') or 0))
            right=available-width-left
            if min(left,right)<0:raise ValueError('Invalid table bounds')
            if not table_id(t):node(t._tbl.tblPr,'tblCaption',val='SZU_T_'+uuid4().hex)
            record.update(table_id=table_id(t),left=left,right=right)
            before_index=list(p._p.getparent()).index(p._p);t._tbl.addprevious(p._p)
            after_index=list(p._p.getparent()).index(p._p)
            details.append({'caption':ident,'table':table_id(t),'position_before':before_index,'position_after':after_index,'authorization':entry})
            anchor=t._tbl
            for n in notes:
                ni=stable_id(n);changed.add(ni);anchor.addnext(n._p);anchor=n._p
                format_caption(n,'note',left,right);record['notes'].append(ni)
        format_caption(p,role,left,right)
        if entry.get('create') and m:
            # Newly authorized content is now protected, not exempted from audit.
            from report_core import ancestors
            rec={'id':ident,'index':len(m['paragraphs']),'text':p.text,'role':'protected','layout':False,
                 'tables':[value(a.find(qn('w:tblPr')),'tblCaption') for a in ancestors(p._p,'tbl')],
                 'xml':canon(p._p),'ppr':canon(p._p.pPr),'runs':[canon(r._r) for r in p.runs]}
            m['paragraphs'].append(rec)
            details.append({'kind':'authorized_caption_creation','before':None,'after':deepcopy(rec),'authorization':entry})
        meta['captions']=[x for x in meta['captions'] if x['paragraph_id']!=ident]+[record]
    put_metadata(d,meta)
    return finish(d,source,output,m,manifest_out,changed,'authorized_caption_layout',details)

def audit_elements(doc):
    from report_core import effective_p,effective_run
    result=[];meta=metadata(doc);ps={pid(p._p):p for p in paragraphs(doc) if pid(p._p)}
    managed={x['paragraph_id'] for x in meta['captions']+meta['equations']}
    managed.update(n for x in meta['captions'] for n in x.get('notes',[]))
    for p in paragraphs(doc):
        if p.style.name in CAPTIONS | {'SZUTableNote','SZUEquation'} and pid(p._p) not in managed:
            issue(result,'element_style_without_plan',text=p.text[:60])
    ts={table_id(t):t for t in tables(doc)}
    for rec in meta['captions']:
        p=ps.get(rec['paragraph_id'])
        if p is None:issue(result,'caption_missing');continue
        if p.text!=rec['text']:issue(result,'caption_text_changed',id=rec['paragraph_id'])
        targets=[(p,rec['kind'])]
        if rec['kind']=='table':
            t=ts.get(rec['table_id'])
            if t is None or p._p.getnext() is not t._tbl:issue(result,'table_caption_not_above',id=rec['paragraph_id'])
            if p.paragraph_format.keep_with_next is not True:issue(result,'table_caption_keep_next_missing',id=rec['paragraph_id'])
            prev=t._tbl if t is not None else None
            for ident in rec['notes']:
                n=ps.get(ident)
                if n is None or prev is None or prev.getnext() is not n._p:issue(result,'table_note_not_below',id=ident)
                if n is not None:targets.append((n,'note'));prev=n._p
        for target,role in targets:
            if effective_p(target,'jc')!=('left' if role=='note' else 'center'):issue(result,'caption_alignment',id=pid(target._p))
            for attr in ('left','right'):
                if int(effective_p(target,'ind',attr) or 0)!=rec.get(attr,0):issue(result,'caption_table_width_alignment',id=pid(target._p))
            if int(effective_p(target,'ind','firstLine') or 0)!=0:issue(result,'caption_first_line_indent',id=pid(target._p))
            for r in target.runs:
                props=effective_run(doc,target,r)
                if r.text.strip() and (props.get('size')!=('21' if target.style.name=='SZUTableCaption' else '18') or props.get('bold') in ('1','true')):issue(result,'caption_font_size_or_bold',id=pid(target._p))
                if re.search('[\u3400-\u9fff]',r.text) and props.get('eastAsia') not in ('SimSun','宋体'):issue(result,'caption_chinese_font',id=pid(target._p))
                if re.search('[A-Za-z0-9]',r.text) and (props.get('ascii')!='Times New Roman' or props.get('hAnsi')!='Times New Roman'):issue(result,'caption_latin_font',id=pid(target._p))
    from report_equations import audit_equations
    result.extend(audit_equations(doc,meta))
    return result
