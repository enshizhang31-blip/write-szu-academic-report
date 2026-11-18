"""Explicit, hash-bound migration to the three-level academic heading profile."""
from copy import deepcopy
from report_core import (paragraphs, pid, canon, PREFIX, MAX_HEADING_LEVEL,
    ensure_heading_styles, new_numbering, apply_heading, validate_outline,
    heading_level)
from report_elements import begin, locate, finish


def headings(source, output, plan, manifest=None, manifest_out=None, generated_all=False):
    """Change only listed heading paragraphs and their shared heading styles.

    Each target needs expected_text, level, question, parent_index and, for a
    protected paragraph, authorize_protected=true. Indices refer to the input
    paragraph inventory. Original text and all prior protection records remain.
    """
    doc, m, _ = begin(source, output, plan, manifest, manifest_out, generated_all)
    targets=plan.get('headings',[])
    if not targets: raise ValueError('Plan must contain headings')
    ps=paragraphs(doc); resolved=[]; seen=set()
    protected={r['id'] for r in m['paragraphs']} if m else set()
    for entry in targets:
        p=locate(doc,entry); index=next(i for i,q in enumerate(ps) if q._p is p._p)
        if index in seen: raise ValueError('Duplicate heading target')
        seen.add(index)
        level=entry.get('level')
        if isinstance(level,bool) or not isinstance(level,int) or not 1<=level<=MAX_HEADING_LEVEL:
            raise ValueError('Heading depth requires semantic restructuring to levels 1..3')
        if pid(p._p) in protected and entry.get('authorize_protected') is not True:
            raise ValueError('Protected heading requires explicit authorize_protected=true')
        if p._p.xpath('.//w:drawing | .//w:pict | .//m:oMath | .//w:fldChar | .//w:fldSimple'):
            raise ValueError('Heading contains media/math/fields; manual review required')
        resolved.append((index,p,{**entry,'index':index}))
    resolved.sort(key=lambda x:x[0])
    issues=validate_outline([e for _,_,e in resolved])
    if issues: raise ValueError('Invalid heading tree: '+str(issues))
    style_ids={PREFIX+str(i) for i in range(1,MAX_HEADING_LEVEL+1)}
    if any(p.style.style_id in style_ids and i not in seen for i,p in enumerate(ps)):
        raise ValueError('Shared heading styles require listing every affected paragraph')
    before={s.style_id:canon(s.element) for s in doc.styles if s.style_id in style_ids}
    ensure_heading_styles(doc); num=new_numbering(doc)
    for _,p,e in resolved: apply_heading(p,e['level'],num)
    after={s.style_id:canon(s.element) for s in doc.styles if s.style_id in style_ids}
    if m:
        m['styles'].update(after)
        # Auditing these protected paragraphs must check the new profile too.
        m['heading_format_ids']=sorted(set(m.get('heading_format_ids',[]))|{pid(p._p) for _,p,_ in resolved})
        m.setdefault('heading_context',{}).update({pid(p._p):e['level'] for _,p,e in resolved})
    return finish(doc,source,output,m,manifest_out,{pid(p._p) for _,p,_ in resolved},
        'authorized_three_level_heading_migration',
        {'styles_before':before,'styles_after':after,'plan':deepcopy(plan),
         'profile':'decimal-three-level-15-14-12','text_changed':False})
