"""Conservative line-grid diagnostics. Every finding needs visual review."""
from pathlib import Path
import numpy as np

def _groups(values):
    groups=[]
    for v in values:
        if not groups or v>groups[-1][-1]+1:groups.append([int(v)])
        else:groups[-1].append(int(v))
    return groups

def line_risks(image,dpi=200):
    a=np.asarray(image.convert('L'))<110;h,w=a.shape
    # Find long solid segments without mistaking ordinary text rows for rules.
    horiz=[];vert=[]
    for y in np.flatnonzero(a.sum(axis=1)>w*.20):
        gs=_groups(np.flatnonzero(a[y]));long=[g for g in gs if len(g)>w*.15]
        if long:horiz.append((int(y),min(g[0] for g in long),max(g[-1] for g in long)))
    for x in np.flatnonzero(a.sum(axis=0)>h*.10):
        gs=_groups(np.flatnonzero(a[:,x]));long=[g for g in gs if len(g)>h*.08]
        if long:vert.append((int(x),min(g[0] for g in long),max(g[-1] for g in long)))
    rows=_groups([x[0] for x in horiz]);cols=_groups([x[0] for x in vert]);risks=[]
    rcent=[g[len(g)//2] for g in rows];ccent=[g[len(g)//2] for g in cols]
    # Academic rules have no vertical sides. Detect an internal gap between two
    # substantial collinear segments without requiring a rectangular grid.
    for y in rcent:
        segments=[g for g in _groups(np.flatnonzero(a[max(0,y-1):min(h,y+2)].any(axis=0))) if len(g)>w*.15]
        for left,right in zip(segments,segments[1:]):
            gap=right[0]-left[-1]-1
            if max(3,dpi*.015)<gap<dpi*.25 and right[-1]-left[0]>w*.45:
                risks.append({'rule':'possible_three_line_rule_gap','bbox_px':[left[0],max(0,y-12),right[-1]+1,min(h,y+13)]})
    for pos,groups,axis in [(rcent,rows,'horizontal'),(ccent,cols,'vertical')]:
        for u,v in zip(pos,pos[1:]):
            if dpi*.008< v-u <dpi*.055:
                bbox=[0,max(0,u-8),w,min(h,v+8)] if axis=='horizontal' else [max(0,u-8),0,min(w,v+8),h]
                risks.append({'rule':'possible_duplicate_border','bbox_px':bbox,'axis':axis})
    # A horizontal rule intersecting both vertical sides should be continuous.
    for y in rcent:
        sides=[x for x in ccent if a[max(0,y-2):min(h,y+3),max(0,x-2):min(w,x+3)].any()]
        for left,right in zip(sides,sides[1:]):
            if right-left<w*.12:continue
            line=a[max(0,y-1):min(h,y+2),left:right+1].any(axis=0)
            if line.mean()<.60:continue
            gaps=[g for g in _groups(np.flatnonzero(~line)) if len(g)>max(3,dpi*.015)]
            if gaps:risks.append({'rule':'possible_border_gap','bbox_px':[left,max(0,y-12),right+1,min(h,y+13)]})
            # Ink immediately beside a rule can indicate text touching/overlapping it.
            # Remove vertical crossings first; this remains a review hint.
            near=a[max(0,y-7):min(h,y+8),left:right+1].copy()
            near[max(0,7-3):min(near.shape[0],7+4),:]=False
            for x in sides:
                if left<=x<=right:near[:,max(0,x-left-4):min(near.shape[1],x-left+5)]=False
            if near.any(axis=0).sum()>(right-left)*.08:
                risks.append({'rule':'possible_table_content_overlap','bbox_px':[left,max(0,y-15),right+1,min(h,y+16)]})
    # Parallel table sides expose missing outer edges or separators even when no
    # horizontal ink exists. This also flags chart axes: review is mandatory.
    for left,right in zip(ccent,ccent[1:]):
        if not w*.12 < right-left < w*.9:continue
        lv=[v for v in vert if abs(v[0]-left)<=2];rv=[v for v in vert if abs(v[0]-right)<=2]
        if not lv or not rv:continue
        top=max(min(v[1] for v in lv),min(v[1] for v in rv));bottom=min(max(v[2] for v in lv),max(v[2] for v in rv))
        if bottom-top < dpi*.25:continue
        for y in (top,bottom):
            cover=a[max(0,y-3):min(h,y+4),left:right+1].any(axis=0).mean()
            if cover<.85:risks.append({'rule':'possible_missing_table_edge','bbox_px':[max(0,left-5),max(0,y-10),min(w,right+6),min(h,y+11)]})
        rules=[y for y in rcent if top<=y<=bottom and a[max(0,y-2):y+3,left:right+1].any(axis=0).mean()>.85]
        boundaries=sorted(set([top,bottom]+rules))
        spans=[v-u for u,v in zip(boundaries,boundaries[1:])]
        if len(spans)>=2:
            median=float(np.median(spans))
            for u,v in zip(boundaries,boundaries[1:]):
                if v-u>median*1.65:risks.append({'rule':'possible_missing_table_separator','bbox_px':[left,u,right+1,v+1]})
    # Content very near the physical edge is a clipping hint, not proof.
    margin=max(2,int(dpi*.04))
    if a[:margin].any() or a[-margin:].any() or a[:,:margin].any() or a[:,-margin:].any():
        risks.append({'rule':'possible_page_edge_clipping','bbox_px':[0,0,w,h]})
    return risks

def inspect_pages(images,out,dpi):
    risks=[];out=Path(out)
    for page,image in enumerate(images,1):
        for i,r in enumerate(line_risks(image,dpi),1):
            name=f'risk-{page}-{i}.png';image.crop(tuple(r['bbox_px'])).save(out/name)
            from report_core import digest
            risks.append({**r,'page':page,'evidence_image':name,'evidence_sha256':digest(out/name),'review':'Inspect the actual table/figure region; line heuristics may also flag chart graphics.'})
    return risks
