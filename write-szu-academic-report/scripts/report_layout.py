"""Apply editor-specific layout in an explicit, hash-bound report scope."""
from pathlib import Path
import re
from docx import Document
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from report_core import (canon, digest, effective_p, effective_run, heading_level,
                         node, paragraphs, tables, load_manifest)
from report_elements import begin, finish, stable_id, check_scope
from report_quality import table_kind, inventory
from report_tables import direct_cells, validated_config, config

PROFILES={
    'word': dict(east_asia='SimSun',grid='inherit',syntax='unicodemath',short_lines=12),
    'wps': dict(east_asia='宋体',grid='off_for_body',syntax='latex',short_lines=10)
}

def compact(t, budget):
    # Estimate wrapped row heights conservatively; leave complex/long tables flowing.
    if t._tbl.xpath('.//w:drawing | .//w:pict | .//w:tbl | .//w:vMerge | .//w:gridSpan | .//w:trHeight | .//m:oMath'):
        return False
    widths=[int(c.get(qn('w:w')) or 0)/20-10 for c in t._tbl.tblGrid]
    if not widths or min(widths)<=0:return False
    import math
    lines=0
    for row in t.rows:
        heights=[]
        for cell,width in zip(row.cells,widths):
            heights.append(sum(max(1,math.ceil(sum(1 if ord(ch)>127 else .62 for ch in line)*10.5/width))
                               for line in cell.text.split('\n')))
        lines+=max(heights)
    return lines<=budget

def adapt(source,output,plan,editor,manifest=None,manifest_out=None,generated_all=False):
    d,m,_=begin(source,output,plan,manifest,manifest_out,generated_all)
    if plan.get('editor')!=editor:raise ValueError('Layout plan editor mismatch')
    rules=PROFILES[editor]
    ps=paragraphs(d); ts=tables(d)
    original=[p.text for p in ps]
    changed=set(); events=[]; deferred=[]
    def apply(p,role,action):
        check_scope(p,m,plan)
        before=canon(p._p)
        action(p)
        if canon(p._p)!=before:
            ident=stable_id(p)
            changed.add(ident)
            events.append({'id':ident,'role':role})
    def body(p):
        pr=p._p.get_or_add_pPr()
        node(pr,'widowControl',val=1)
        if editor=='wps':
            node(pr,'snapToGrid',val=0)
            node(pr,'spacing',line=300,lineRule='auto',before=0,after=120)
        # Resolve only equivalent font aliases. Never replace a special/symbol font.
        for run in p.runs:
            if not run.text.strip() or run._r.xpath('./w:rPr/w:rStyle | ./w:rPr/w:vertAlign'):continue
            f=effective_run(d,p,run)
            if f.get('eastAsia') not in ('宋体','SimSun') or f.get('theme_font'):continue
            if f.get('ascii')!='Times New Roman' or f.get('hAnsi')!='Times New Roman':continue
            node(run._r.get_or_add_rPr(),'rFonts',eastAsia=rules['east_asia'],ascii='Times New Roman',hAnsi='Times New Roman')
    def follow(p):
        p.paragraph_format.keep_with_next=True
        p.paragraph_format.keep_together=True
    target=plan.get('paragraphs',[])
    indices=plan.get('tables',[])
    if not target and not indices:raise ValueError('No layout targets')
    if any(type(i)!=int or not 0<=i<len(ps) for i in target) or len(set(target))!=len(target):
        raise ValueError('Expected unique zero-based paragraph indices')
    if any(type(i)!=int or not 0<=i<len(ts) for i in indices) or len(set(indices))!=len(indices):
        raise ValueError('Expected unique zero-based table indices')
    allowed={ps[i]._p for i in target}
    for i in target:
        p=ps[i]
        if p._p.getparent() is not d.element.body or p._p.xpath('./w:pPr/w:sectPr | .//w:txbxContent'):
            raise ValueError('Only top-level report paragraphs may be adapted')
        if p._p.xpath('.//w:drawing | .//w:pict'):
            if p.text.strip():raise ValueError('Mixed text and drawing requires manual review')
            nxt=p._p.getnext()
            if nxt in allowed and Paragraph(nxt,d).style.name=='SZUFigureCaption':
                apply(p,'figure',follow)
            else:deferred.append({'paragraph':i,'reason':'figure_without_selected_caption'})
        elif heading_level(p) and p.style.name.startswith('SZUHeading'):
            apply(p,'heading',follow)
        elif p.style.name=='SZUFigureCaption':
            apply(p,'figure_caption',lambda q:setattr(q.paragraph_format,'keep_together',True))
        elif p.style.name=='SZUBody' and p.text.strip() and not p._p.xpath('.//m:oMath | .//w:fldChar | .//w:fldSimple'):
            if effective_p(p,'spacing','line')!='300' or effective_p(p,'spacing','lineRule')!='auto' or effective_p(p,'spacing','after')!='120' or effective_p(p,'spacing','before') not in (None,'0'):
                deferred.append({'paragraph':i,'reason':'custom_body_spacing'})
                continue
            apply(p,'body',body)
        else:raise ValueError('Unsupported paragraph role at '+str(i))
    whole=[];flow=[]
    for i in indices:
        t=ts[i]
        if t._tbl.getparent() is not d.element.body or table_kind(t)!='data' or not config(t):
            raise ValueError('Select only managed top-level data tables')
        previous=t._tbl.getprevious()
        if previous is None or previous.tag!=qn('w:p') or Paragraph(previous,d).style.name!='SZUTableCaption':
            raise ValueError('A managed table caption must immediately precede its table')
        cap=Paragraph(previous,d)
        apply(cap,'table_caption',follow)
        h=validated_config(t)['header_rows']
        short=compact(t,rules['short_lines'])
        (whole if short else flow).append(i)
        for ri,ci,cell in direct_cells(t):
            keep=ri<len(t.rows)-1 if short else ri<h
            for p in cell.paragraphs:
                apply(p,'table_flow',lambda q:setattr(q.paragraph_format,'keep_with_next',keep))
    if [p.text for p in paragraphs(d)]!=original:raise ValueError('Unexpected text change')
    data={'editor':editor,'rules':rules,'whole_tables':whole,'flowing_tables':flow,'deferred':deferred}
    result=finish(d,source,output,m,manifest_out,changed,'editor_layout',dict(data,plan=plan,changes=events))
    return dict(result,**data,source_sha256=digest(source))

def normalize(s):
    return re.sub(r'\s+','',s)

def compare(source,word,wps,primary='wps'):
    """Compare native renders from one document or two text-identical layout copies."""
    base=Document(source)
    rows={}; headings={}; page_sets={}; info={}; fonts={}; table_hints={}
    def math_text(d):
        return [tuple(m.xpath('.//m:t/text()')) for m in d.element.body.xpath('.//m:oMath')]
    for backend,folder in [('word',Path(word)),('wps',Path(wps))]:
        r=load_manifest(folder/'render.json')
        copy=folder/'render-input.docx'
        if r['backend']!=backend or digest(copy)!=r['source_sha256'] or digest(folder/'report.pdf')!=r['pdf_sha256']:
            raise ValueError('Wrong editor or stale render: '+backend)
        doc=Document(copy)
        if [p.text for p in paragraphs(doc)]!=[p.text for p in paragraphs(base)] or math_text(doc)!=math_text(base):
            raise ValueError('Report paragraph content/order differs')
        from zipfile import ZipFile
        from hashlib import sha256
        def media(path):
            with ZipFile(path) as z:return sorted(sha256(z.read(n)).hexdigest() for n in z.namelist() if n.startswith('word/media/'))
        if media(copy)!=media(source):raise ValueError('Report media differ')
        if len(r['page_text'])!=r['pages']:raise ValueError('Missing page text')
        if r.get('roundtrip') and digest(folder/'roundtrip.docx')!=r['roundtrip'].get('sha256'):
            raise ValueError('Stale saved copy')
        for n in range(1,r['pages']+1):
            name=f'page-{n}.png'
            if digest(folder/name)!=r['page_image_sha256'][name]:raise ValueError('Stale page image')
        page_sets[backend]=[normalize(s) for s in r['page_text']]
        info[backend]={k:r.get(k) for k in ('pages','file_version','pdf_sha256','source_sha256')}
        headings[backend]=[(h['label'].strip(),h['text'].strip(),h['page']) for h in r['headings']]
        if len(headings[backend])!=sum(p.style.name.startswith('SZUHeading') for p in paragraphs(doc)):
            raise ValueError('Missing or unexpected native heading labels')
        table_hints[backend]=[]
        for i,t in enumerate(tables(doc)):
            if table_kind(t)!='data':continue
            prev=t._tbl.getprevious()
            caption=normalize(''.join(prev.xpath('.//w:t/text()'))) if prev is not None and prev.tag==qn('w:p') else ''
            pages=[n for n,s in enumerate(page_sets[backend],1) if caption and caption in s]
            if len(pages)!=1:
                table_hints[backend].append(dict(table=i,reason='caption_page_uncertain',pages=pages))
            else:
                page=page_sets[backend][pages[0]-1]
                if any(normalize(c.text) not in page for _,_,c in direct_cells(t)):
                    table_hints[backend].append(dict(table=i,reason='check_continuation_or_text_extraction',pages=pages))
        rows[backend]={}
        for c in inventory(doc)['captions']:
            needle=normalize(c['text'])
            rows[backend][c['paragraph_index']]=[i for i,s in enumerate(page_sets[backend],1) if needle in s]
        from pypdf import PdfReader
        names=set()
        reader=PdfReader(folder/'report.pdf')
        if len(reader.pages)!=r['pages']:raise ValueError('Page count mismatch')
        for page in reader.pages:
            res=page.get('/Resources')
            if not res:continue
            mapping=res.get_object().get('/Font')
            if not mapping:continue
            for font in mapping.get_object().values():
                name=str(font.get_object().get('/BaseFont','')).split('+')[-1].lstrip('/')
                if name:names.add(name)
        fonts[backend]=sorted(names)
    if [x[:2] for x in headings['word']]!=[x[:2] for x in headings['wps']]:raise ValueError('Heading text or numbering differs')
    differences=[dict(heading=a[0],word=a[2],wps=b[2]) for a,b in zip(headings['word'],headings['wps']) if a[2]!=b[2]]
    markers=[dict(caption=c['text'],word=rows['word'][c['paragraph_index']],wps=rows['wps'][c['paragraph_index']]) for c in inventory(base)['captions']]
    from itertools import zip_longest
    changed=[n for n,(a,b) in enumerate(zip_longest(page_sets['word'],page_sets['wps']),1) if a!=b]
    return dict(primary=primary,primary_pdf=str(Path(wps if primary=='wps' else word)/'report.pdf'),
                editors=info,pdf_fonts=fonts,heading_page_changes=differences,caption_pages=markers,
                font_names_unique_to={a:sorted(set(fonts[a])-set(fonts[b])) for a,b in [('wps','word'),('word','wps')]},
                table_review_hints=table_hints,text_difference_pages=changed,visual_review='pending')
