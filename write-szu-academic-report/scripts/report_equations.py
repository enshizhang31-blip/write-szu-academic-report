"""Compile explicit UnicodeMath/LaTeX fragments to editable Office Math."""
import json
import os
import re
import shutil
import subprocess
import tempfile
from copy import deepcopy
from pathlib import Path
from lxml import etree
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH,WD_TAB_ALIGNMENT
from report_core import canon,paragraphs,pid,node,value,issue,set_font
from report_elements import (begin,finish,metadata,put_metadata,locate,check_scope,
                             stable_id,ensure_element_styles,content_width)

def math_nodes(p):return list(p._p.iter(qn('m:oMath')))

def inventory(doc):
    items=[]
    for p in paragraphs(doc):
        for m in math_nodes(p):
            items.append({'text':''.join(n.text or '' for n in m.iter(qn('m:t'))),
                          'structures':{tag:len(list(m.iter(qn('m:'+tag)))) for tag in ('sSup','sSub','sSubSup','f','rad','nary','m','eqArr')}})
    return items


def compare_inventory(before,after):
    """Only the observed math minus serialization alias is tolerated, with review evidence."""
    changes=[]
    if len(before)!=len(after):return False,changes
    for i,(a,b) in enumerate(zip(before,after)):
        if a['structures']!=b['structures']:return False,changes
        if a['text']!=b['text']:
            if a['text'].replace('−','-')!=b['text'].replace('−','-'):return False,changes
            changes.append({'equation_index':i,'before':a['text'],'after':b['text'],'rule':'math_minus_serialization_alias_requires_review'})
    return True,changes

def pandoc_info(path=None):
    exe=str(path) if path else (os.environ.get('SZU_PANDOC') or shutil.which('pandoc'))
    if not exe:return {'status':'blocked','error':'Pandoc not found; supply --pandoc or SZU_PANDOC'}
    try:
        p=subprocess.run([exe,'--version'],capture_output=True,text=True,timeout=15,creationflags=getattr(subprocess,'CREATE_NO_WINDOW',0))
        if p.returncode:raise RuntimeError(p.stderr[:300])
        return {'status':'available','path':str(Path(exe).resolve()),'version':p.stdout.splitlines()[0]}
    except (OSError,subprocess.SubprocessError,RuntimeError) as e:return {'status':'blocked','path':exe,'error':str(e)}

def run_pandoc(sources,directory,pandoc=None):
    info=pandoc_info(pandoc)
    if info['status']!='available':raise RuntimeError(json.dumps(info,ensure_ascii=False))
    out=[]
    for i,source in enumerate(sources):
        if re.search(r'\\(?:input|include|write|openout|usepackage|documentclass)\b',source):raise ValueError('Only a math expression is accepted')
        f=Path(directory)/f'formula-{i}.docx'
        proc=subprocess.run([info['path'],'--from=markdown+tex_math_dollars','--to=docx','--output',str(f)],
            input='$$\n'+source+'\n$$\n',text=True,encoding='utf-8',capture_output=True,timeout=30,
            creationflags=getattr(subprocess,'CREATE_NO_WINDOW',0))
        if proc.returncode or proc.stderr.strip():raise ValueError('LaTeX conversion failed/warned: '+proc.stderr[:500])
        eqs=list(Document(f).element.body.iter(qn('m:oMath')))
        if len(eqs)!=1:raise ValueError('Expected one editable equation per source')
        validate_math(eqs[0],source);out.append(deepcopy(eqs[0]))
    return out,info

def validate_math(math,source):
    texts=''.join(n.text or '' for n in math.iter(qn('m:t')))
    if not texts.strip() or re.search(r'\\[A-Za-z]+|\^|_',texts):raise ValueError('Unconverted linear math syntax remains')
    requirements=[]
    if '^' in source:requirements.append(('superscript',('sSup','sSubSup')))
    if '_' in source:requirements.append(('subscript',('sSub','sSubSup','limLow','limUpp','nary')))
    if r'\frac' in source:requirements.append(('fraction',('f',)))
    if r'\sqrt' in source or '√' in source:requirements.append(('radical',('rad',)))
    for name,tags in requirements:
        if not any(list(math.iter(qn('m:'+t))) for t in tags):raise ValueError('Math conversion missing '+name)

def run_word(sources,directory):
    # Reuse the renderer's proven ownership gate; only its own temporary document
    # is opened and saved. Conversion never changes application input preferences.
    from report_editors import PS,registration
    reg=registration('word')
    if not reg.get('registered'):raise RuntimeError('Word UnicodeMath conversion requires Word COM')
    root=Path(directory);src=root/'unicode-input.docx';out=root/'unicode-output.docx'
    d=Document()
    for s in sources:d.add_paragraph(s)
    d.save(src)
    start=PS.index('  $version=[string]$app.Version');end=PS.index('} finally {',start)
    action=r'''  $version=[string]$app.Version
  foreach($p in $doc.Paragraphs) {
    $r=$p.Range.Duplicate
    $r.End=$r.End-1
    if($r.Text.Trim()) { $eq=$doc.OMaths.Add($r);$eq.OMaths.Item(1).BuildUp() }
  }
  try {$doc.SaveAs2($RoundTrip,12)} catch {$doc.SaveAs($RoundTrip,12)}
  @{version=$version;equations=$doc.OMaths.Count;isolation='exclusive_empty_instance'} | ConvertTo-Json | Set-Content -LiteralPath $Metadata -Encoding UTF8
'''
    script=root/'unicode-convert.ps1';script.write_text(PS[:start]+action+PS[end:],encoding='utf-8-sig')
    md=root/'unicode-editor.json'
    proc=subprocess.run([reg['powershell'],'-NoProfile','-NonInteractive','-ExecutionPolicy','Bypass','-File',str(script),
        '-Source',str(src),'-RoundTrip',str(out),'-Metadata',str(md),'-ProgId','Word.Application','-ProcessName','WINWORD'],
        capture_output=True,timeout=120,creationflags=getattr(subprocess,'CREATE_NO_WINDOW',0))
    if proc.returncode or not out.exists():raise RuntimeError('Word UnicodeMath conversion blocked: '+(proc.stderr+proc.stdout).decode('utf-8',errors='replace')[-1200:])
    eqs=list(Document(out).element.body.iter(qn('m:oMath')))
    if len(eqs)!=len(sources):raise ValueError('Word did not convert all formula fragments')
    for eq,source in zip(eqs,sources):validate_math(eq,source)
    return [deepcopy(m) for m in eqs],json.loads(md.read_text(encoding='utf-8-sig'))

def math_font(math):
    for r in math.iter(qn('m:r')):
        pr=r.find(qn('w:rPr'))
        if pr is None:
            pr=OxmlElement('w:rPr');r.insert(1 if r.find(qn('m:rPr')) is not None else 0,pr)
        node(pr,'rFonts',ascii='Cambria Math',hAnsi='Cambria Math',eastAsia='SimSun',cs='Cambria Math')
        node(pr,'sz',val=21);node(pr,'szCs',val=21)

def replace_range(p,start,end,element):
    # Only plain text runs can be split without losing fields, hyperlinks or media.
    children=[c for c in p._p if c.tag!=qn('w:pPr')]
    if any(c.tag!=qn('w:r') or any(n.tag not in (qn('w:rPr'),qn('w:t')) for n in c) for c in children):
        raise ValueError('Target paragraph contains complex content; use a dedicated plain-text placeholder')
    position=0;inserted=False
    for child in children:
        text=''.join(t.text or '' for t in child.iter(qn('w:t')));nxt=position+len(text)
        if nxt<=start or position>=end:position=nxt;continue
        before=text[:max(0,start-position)];after=text[max(0,end-position):]
        if before:
            r=deepcopy(child)
            for n in list(r):
                if n.tag!=qn('w:rPr'):r.remove(n)
            t=OxmlElement('w:t');t.text=before;t.set(qn('xml:space'),'preserve');r.append(t);child.addprevious(r)
        if not inserted:child.addprevious(element);inserted=True
        if after:
            r=deepcopy(child)
            for n in list(r):
                if n.tag!=qn('w:rPr'):r.remove(n)
            t=OxmlElement('w:t');t.text=after;t.set(qn('xml:space'),'preserve');r.append(t);child.addprevious(r)
        child.getparent().remove(child);position=nxt
    if not inserted:raise ValueError('Empty target range')

def field(p,instruction,cached):
    f=OxmlElement('w:fldSimple');f.set(qn('w:instr'),instruction)
    r=OxmlElement('w:r');pr=OxmlElement('w:rPr');r.append(pr)
    node(pr,'rFonts',ascii='Times New Roman',hAnsi='Times New Roman',eastAsia='SimSun')
    node(pr,'sz',val=21);t=OxmlElement('w:t');t.text=str(cached);r.append(t);f.append(r);return f

def equations(source,output,plan,editor='wps',manifest=None,manifest_out=None,generated_all=False,pandoc=None):
    d,m,meta=begin(source,output,plan,manifest,manifest_out,generated_all)
    ensure_element_styles(d);entries=plan.get('equations',[])
    if not entries:raise ValueError('Plan has no equations')
    syntax='unicodemath' if editor=='word' else 'latex'
    edits=[];seen=set();ids={r['id'] for r in meta['equations']}
    for e in entries:
        p=locate(d,e);check_scope(p,m,e)
        if p._p in seen:raise ValueError('One equation edit per paragraph per plan; split edits into hash-bound steps')
        seen.add(p._p)
        ident=e.get('id','')
        if not re.fullmatch(r'[A-Za-z][A-Za-z0-9_]{0,25}',ident) or ident in ids:raise ValueError('Equation id missing, duplicated or already applied')
        ids.add(ident)
        if e.get('syntax')!=syntax:raise ValueError('Word requires unicodemath; WPS requires latex')
        src=e.get('source','')
        if not isinstance(src,str) or not src.strip():raise ValueError('Empty formula source')
        mode=e.get('mode','display')
        if mode not in ('inline','display'):raise ValueError('Unknown equation mode')
        start=e.get('start',0);end=e.get('end',len(p.text))
        if type(start)!=int or type(end)!=int or not 0<=start<end<=len(p.text):raise ValueError('Invalid formula text range')
        if mode=='display' and (start!=0 or end!=len(p.text)):raise ValueError('Display equation must occupy its paragraph')
        if mode=='inline' and e.get('referenced'):raise ValueError('Only display equations can be numbered')
        edits.append((e,p,start,end))
    refs=[]
    for r in plan.get('references',[]):
        p=locate(d,r);check_scope(p,m,r)
        if p._p in seen:raise ValueError('Reference target overlaps another edit')
        seen.add(p._p)
        target=next((e for e in entries if e['id']==r.get('equation_id')),None)
        if not target or not target.get('referenced'):raise ValueError('Reference must target a numbered equation in this plan')
        refs.append((r,p))
    # Compile everything before mutating the in-memory working document.
    with tempfile.TemporaryDirectory(prefix='szu-equations-') as temp:
        eqs,converter=(run_word([e['source'] for e in entries],temp) if editor=='word' else run_pandoc([e['source'] for e in entries],temp,pandoc))
    changed=set();details=[];max_number=max([r.get('number') or 0 for r in meta['equations']]+[0])
    bookmark_id=max([int(x.get(qn('w:id'))) for x in d.element.body.iter(qn('w:bookmarkStart'))]+[0])+1
    for (e,p,start,end),eq in zip(edits,eqs):
        math_font(eq);ident=stable_id(p);changed.add(ident);num=None
        if e.get('referenced') or 'number' in e:
            if e.get('mode','display')!='display':raise ValueError('Inline equations cannot have numbers')
            num=e.get('number',max_number+1)
            if type(num)!=int or num<=max_number:raise ValueError('Equation numbers must increase without duplicates')
            max_number=num
        replace_range(p,start,end,eq)
        if e.get('mode','display')=='display':
            p.style='SZUEquation';pr=p._p.get_or_add_pPr()
            for tag in ('numPr','ind','tabs'):
                for x in list(pr.findall(qn('w:'+tag))):pr.remove(x)
            node(pr,'ind',left=0,right=0,firstLine=0)
            pf=p.paragraph_format;pf.keep_together=True;pf.keep_with_next=False
            pf.line_spacing=1.0;pf.space_before=Pt(3);pf.space_after=Pt(3)
            p.alignment=WD_ALIGN_PARAGRAPH.CENTER
            if num:
                width=content_width(d,p);p.alignment=WD_ALIGN_PARAGRAPH.LEFT
                pf.tab_stops.add_tab_stop(Pt(width/40),WD_TAB_ALIGNMENT.CENTER)
                pf.tab_stops.add_tab_stop(Pt(width/20),WD_TAB_ALIGNMENT.RIGHT)
                lead=OxmlElement('w:r');lead.append(OxmlElement('w:tab'));eq.addprevious(lead)
                p.add_run('\t(');bs=OxmlElement('w:bookmarkStart');bs.set(qn('w:id'),str(bookmark_id));bs.set(qn('w:name'),'SZUEQ_'+e['id']);p._p.append(bs)
                p._p.append(field(p,f' SEQ SZUEquation \\r {num} ',num))
                be=OxmlElement('w:bookmarkEnd');be.set(qn('w:id'),str(bookmark_id));p._p.append(be);bookmark_id+=1;p.add_run(')')
                for r in p.runs:set_font(r,10.5,latin='Times New Roman')
        record={'id':e['id'],'paragraph_id':ident,'mode':e.get('mode','display'),'syntax':syntax,'source':e['source'],
                'number':num,'bookmark':'SZUEQ_'+e['id'] if num else None,'math':canon(eq),'expected_structures':inventory_of(eq)}
        meta['equations'].append(record);details.append({'target':e,'converter':converter})
    for r,p in refs:
        eq=next(e for e in meta['equations'] if e['id']==r['equation_id']);ident=stable_id(p);changed.add(ident)
        start=r.get('start',0);end=r.get('end',len(p.text))
        if not 0<=start<end<=len(p.text):raise ValueError('Invalid reference range')
        replace_range(p,start,end,field(p,' REF '+eq['bookmark']+' \\h ',eq['number']))
        meta['references'].append({'paragraph_id':ident,'equation_id':eq['id'],'bookmark':eq['bookmark'],'number':eq['number']})
    put_metadata(d,meta)
    result=finish(d,source,output,m,manifest_out,changed,'authorized_equation_conversion',details)
    result.update(equations=len(entries),editor=editor,converter=converter)
    return result

def inventory_of(eq):
    return {t:len(list(eq.iter(qn('m:'+t)))) for t in ('sSup','sSub','sSubSup','f','rad','nary','m','eqArr')}

def audit_equations(doc,meta=None):
    from report_core import effective_p
    meta=meta or metadata(doc);issues=[];ps={pid(p._p):p for p in paragraphs(doc) if pid(p._p)}
    for e in meta['equations']:
        p=ps.get(e['paragraph_id'])
        if p is None:issue(issues,'equation_missing',id=e['id']);continue
        eqs=math_nodes(p)
        if len(eqs)!=1:issue(issues,'equation_native_object_missing_or_count',id=e['id']);continue
        if canon(eqs[0])!=e['math']:issue(issues,'equation_structure_or_format_changed',id=e['id'])
        if e['mode']=='display':
            if effective_p(p,'ind','firstLine') not in (None,'0') or effective_p(p,'ind','left') not in (None,'0'):issue(issues,'equation_indent',id=e['id'])
            if effective_p(p,'numPr') is not None or p._p.xpath('./w:pPr/w:numPr'):issue(issues,'equation_list_number',id=e['id'])
            if effective_p(p,'spacing','lineRule')=='exact':issue(issues,'equation_fixed_line_height',id=e['id'])
            if effective_p(p,'jc')!=('left' if e['number'] else 'center'):issue(issues,'equation_alignment',id=e['id'])
            if e['number']:
                tabs=p._p.xpath('./w:pPr/w:tabs/w:tab')
                if [x.get(qn('w:val')) for x in tabs]!=['center','right']:issue(issues,'equation_number_tab_stops',id=e['id'])
                if not p._p.xpath('.//w:bookmarkStart[@w:name="'+e['bookmark']+'"]'):issue(issues,'equation_bookmark_missing',id=e['id'])
                fields=p._p.xpath('.//w:fldSimple')
                if not any('SEQ SZUEquation' in x.get(qn('w:instr'),'') and ''.join(t.text or '' for t in x.iter(qn('w:t')))==str(e['number']) for x in fields):issue(issues,'equation_number_field_missing',id=e['id'])
    for ref in meta['references']:
        p=ps.get(ref['paragraph_id'])
        fields=p._p.xpath('.//w:fldSimple') if p is not None else []
        if not any(('REF '+ref['bookmark']) in f.get(qn('w:instr'),'') and ''.join(t.text or '' for t in f.iter(qn('w:t')))==str(ref['number']) for f in fields):issue(issues,'equation_reference_broken',id=ref['equation_id'])
    return issues
