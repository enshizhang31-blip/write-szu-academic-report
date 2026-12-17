"""Local writing support. Rule matches never certify evidence or estimate grades."""
import csv, io, math, re, json, threading
from pathlib import Path
from hashlib import sha256

def validate(p):
    if not isinstance(p,dict) or not isinstance(p.get('title'),str):raise ValueError('项目缺少报告标题')
    if not all(isinstance(p.get(k,''),str) for k in ('course','requirements')):raise ValueError('项目描述格式错误')
    ss=p.get('sections');rs=p.get('rubric')
    if not isinstance(ss,list) or not 1<=len(ss)<=100 or not isinstance(rs,list) or len(rs)>200:
        raise ValueError('需要 1 至 100 节，评分项最多 200 条')
    level=0
    for s in ss:
        if not isinstance(s,dict) or any(not isinstance(s.get(k),str) for k in ('title','text')):raise ValueError('章节格式错误')
        if type(s.get('level'))!=int or not 1<=s['level']<=min(3,level+1):raise ValueError('标题不能跳级，第一章从一级开始')
        if s.get('chart') and not isinstance(s['chart'],dict):raise ValueError('图表格式不正确')
        if s.get('chart'):
            c=s['chart']
            if not all(isinstance(c.get(k,''),str) for k in ('data','source','type','title','y')) or not c.get('title') or not c.get('y'):raise ValueError('图题或坐标信息有误')
            read_data(c)
        level=s['level']
    for r in rs:
        if not isinstance(r,dict) or any(not isinstance(r.get(k,''),str) for k in ('task','keywords','evidence')) or not r.get('task','').strip():raise ValueError('请填写评分要求')
        if type(r.get('section'))!=int or not -1<=r['section']<len(ss):raise ValueError('评分项的章节无效')
        if r.get('points') not in ('',None):
            v=float(r['points'])
            if not math.isfinite(v) or v<0 or v>10000:raise ValueError('分值应为有效的非负数')
    return p

LANG=[
 (r'众所周知[，, ]*|不难发现[，, ]*|值得一提的是[，, ]*|我们可以非常清楚地看到[，, ]*','精简引导语','直接陈述观察结果，保留具体条件和数据。',''),
 (r'在本次实验的过程中','简化表达','缩短过程描述。','本实验中'),
 (r'进行了对比分析','简化表达','用动词直接表达对比动作。','作了比较'),
 (r'显著(?:提高|提升|降低|优于)|具有显著性|显著地','核对显著性','若未做统计检验，改写为实测差值，注明样本量与条件。',None),
 (r'充分证明|必然导致|毫无疑问|一定能够|完全证明','限制结论范围','说明支持结论的实验条件，避免从相关性直接推出因果。',None),
 (r'受益匪浅|打下了坚实的基础|提高了.{0,8}能力|深入了解了','补充具体收获','指出具体错误、定位依据和修正后的变化。',None)]
def review(p):
    validate(p);ss=p['sections'];rs=p['rubric']
    teacher=[];language=[];rows=[];seen={};total=covered=0
    def comment(i,title,tip,kind='建议',excerpt=''):
        teacher.append(dict(section=i,title=title,tip=tip,kind=kind,excerpt=excerpt))
    priorities=sorted(range(len(rs)),key=lambda i:-float(rs[i].get('points') or 0))
    for n,r in enumerate(rs):
        i=r['section'];txt=ss[i]['text'] if i>=0 else ''
        terms=list(dict.fromkeys(re.findall(r'[^，,、；;\s]+',r.get('keywords',''))))
        absent=[w for w in terms if w.casefold() not in txt.casefold()]
        ev=r.get('evidence','').strip()
        pts=r.get('points');v=float(pts or 0);total+=v
        if i<0:state='未分配';tip='先在评分标准中指定对应章节。'
        elif not txt.strip():state='缺正文';tip='在指定章节写明方法、观察或结论，标出对应材料。'
        elif absent:state='待补内容';tip='核对正文是否回应了“'+'、'.join(absent)+'”。如已用同义表述，请调整核对词。'
        elif not ev or re.match('^(待补|暂无|无$|未提供|待核)',ev):state='缺依据';tip='补充可定位的文件名、表号、日志行或模板条目，并核对其是否支持正文。'
        else:state='已对应';covered+=v
        rows.append(dict(state=state,absent=absent,priority=priorities.index(n)+1 if v else None))
        if state!='已对应':
            comment(i,r['task'],tip,'待补充',str(pts)+' 分' if pts not in (None,'') else '')
    teacher.sort(key=lambda t:-float(t['excerpt'].split()[0]) if t['excerpt'] else 0)
    if not rs:comment(-1,'尚未录入评分要求','按任务书逐项录入要求。未公布分值时留空。','待补充')
    for i,s in enumerate(ss):
        t=s['text'];c=s.get('chart')
        if not t.strip() and not c and not (i+1<len(ss) and ss[i+1]['level']>s['level']):
            comment(i,'本节尚未撰写','先说明本节要回答的问题，再补充相关材料。')
        if c and not c.get('source','').strip():comment(i,'图表缺少数据来源','在图表编辑器中注明数据文件或记录位置。','待补充')
        if c and not re.search(r'图|曲线|柱状|散点',t):comment(i,'解释图表与结论的关系','结合图中的区间、拐点或组间差值，说明图表支持哪项判断。')
        if re.search('结果|讨论|结论|分析',s['title']) and re.search('优于|更快|提升|更好|更低|更高|下降了',t) and not re.search(r'\d',t):
            comment(i,'补充定量比较','交代相同测试条件，列出基线、对照值及差异。')
        if re.search('显著|充分证明|必然导致',t):
            comment(i,'结论依据是否充分','核对是否有多次重复测量、误差范围或检验结果。若没有，限定为本次实验观察。','需核实')
        for pat,title,tip,replacement in LANG:
            for match in re.finditer(pat,t):
                language.append(dict(section=i,title=title,tip=tip,kind='表达',excerpt=match.group(),replacement=replacement,offset=match.start()))
        for m in re.finditer(r'[^。！？\n]+[。！？]?',t):
            part=m.group().strip();key=re.sub(r'\s','',part)
            if len(key)<16:continue
            if key in seen:
                language.append(dict(section=i,title='句子重复',tip=f'与第 {seen[key]+1} 个章节中的句子相同，请确认是否可以合并。',kind='重复',excerpt=part))
            else:seen[key]=i
            if len(key)>100:language.append(dict(section=i,title='长句可能影响阅读',tip='把实验条件、观察结果和推断分开叙述。',kind='长句',excerpt=part))
    if not any(re.search('局限|限制|不足|误差|仅适用|未覆盖',s['text']) for s in ss) and any('结论' in s['title'] for s in ss):
        comment(next(i for i,s in enumerate(ss) if '结论' in s['title']),'说明结论适用范围','指出尚未覆盖的数据、工况或实验次数，给出下一步验证方法。')
    return dict(rows=rows,covered=covered,total=total,mapped=sum(r['state']=='已对应' for r in rows),
                focus=[i for i in priorities if float(rs[i].get('points') or 0)>0],
                teacher=teacher,language=language,scope='规则初审，分值仅表示已对应的权重，未验证证据或实际得分。')

def brief(p):
    from report_prompt import compile_prompt,build,quote
    checks=review(p)
    req=[]
    for j,(r,row) in enumerate(zip(p['rubric'],checks['rows'])):
        i=r['section'];term=r.get('keywords','')
        item=dict(source=f'评分表第 {j+1} 项',task=r['task'],section=(p['sections'][i]['title'] or '未命名') if i>=0 else '待分配',
                  question='如何用可复核的材料回答“'+r['task']+'”？',
                  check='核对原始依据，逐项回应'+(term or r['task']),evidence=[r['evidence']] if r.get('evidence','').strip() else [],
                  missing=[] if row['state']=='已对应' else [row['state']+' '+' '.join(row['absent'])])
        if r.get('points') not in ('',None):item['weight']=str(r['points'])+' 分'
        req.append(item)
    mode='revise' if any(s['text'].strip() for s in p['sections']) else 'draft'
    constraints=[p['requirements']] if p.get('requirements','').strip() else []
    if req:
        prompt=compile_prompt(dict(topic=p['title'] or '课程报告',requirements=req,constraints=constraints),mode)[0]
        if checks['focus']:
            prompt+='\n## 按明确分值安排写作重点\n\n'
            for i in checks['focus']:
                r=req[i]
                prompt+=quote(f"R{i+1:02d}　{r['weight']}　{r['section']}　{r['task']}　{checks['rows'][i]['state']}")+'\n\n'
    else:
        prompt=build([quote(p['title']+'\n'+'\n'.join(constraints)),'从任务书提取要求，未提供分值时不估分。'],mode,None)
    return prompt+'\n## 当前提纲与初审提示\n\n'+quote('\n'.join(s['title'] for s in p['sections']))+'\n\n'+quote('\n'.join(t['title']+'　'+t['tip'] for t in checks['teacher']))+'\n'

def read_data(c):
    raw=c.get('data','')
    if not isinstance(raw,str) or len(raw)>250000:raise ValueError('请使用不超过 25 万字符的数据')
    rows=[[x.strip() for x in row] for row in csv.reader(io.StringIO(raw.strip().lstrip('\ufeff')),delimiter='\t' if '\t' in raw.split('\n')[0] else ',') if any(x.strip() for x in row)]
    if not 2<=len(rows)<=2001:raise ValueError('请提供表头和 1 至 2000 行数据')
    header=rows[0]
    if not 2<=len(header)<=7 or not all(header) or len(set(header))!=len(header):raise ValueError('需要横轴列和 1 至 6 个不同名称的数据列')
    if c.get('type') not in ('line','bar','scatter'):raise ValueError('请选择折线、柱状或散点图')
    if c['type']=='bar' and len(rows)>51:raise ValueError('柱状图最多显示 50 组')
    if c['type']=='line' and len(rows)<3:raise ValueError('折线图至少需要两个数据点')
    for j,row in enumerate(rows[1:],2):
        if len(row)!=len(header) or not row[0]:raise ValueError(f'第 {j} 行列数或横坐标有误')
        try:nums=[float(x) for x in row[1 if c['type']=='bar' else 0:]]
        except ValueError:raise ValueError(f'第 {j} 行存在非数值，请将单位写在表头。折线和散点图的横轴也需要数值。')
        if not all(math.isfinite(x) and abs(x)<1e100 for x in nums):raise ValueError(f'第 {j} 行含无效值')
    return header,rows[1:]

plot_lock=threading.Lock()
def chart(c,fmt='png'):
    h,rows=read_data(c)
    if fmt not in ('png','svg'):raise ValueError('仅支持 PNG / SVG')
    import matplotlib as mpl
    from matplotlib.figure import Figure
    from matplotlib import font_manager
    fonts={x.name for x in font_manager.fontManager.ttflist}
    family=next((f for f in ['Microsoft YaHei','SimHei','Noto Sans CJK SC','PingFang SC','SimSun'] if f in fonts),'DejaVu Sans')
    with plot_lock,mpl.rc_context({'font.family':family,'axes.unicode_minus':False,'text.parse_math':False,'text.usetex':False,'svg.hashsalt':'szu'}):
        fig=Figure(figsize=(7,3.42),layout='constrained');ax=fig.subplots()
        colors=['#9f2458','#15817f','#4761ad','#b86a17','#6b4d95','#536c7a']
        bar=c['type']=='bar';n=len(h)-1
        x=list(range(len(rows))) if bar else [float(r[0]) for r in rows]
        for j,name in enumerate(h[1:]):
            y=[float(r[j+1]) for r in rows]
            style=dict(color=colors[j],label=name)
            if bar:ax.bar([v+(j-(n-1)/2)*.74/n for v in x],y,.71/n,**style)
            elif c['type']=='scatter':ax.scatter(x,y,s=22,marker='os^Dvp'[j],**style)
            else:ax.plot(x,y,lw=2,marker='os^Dvp'[j] if len(rows)<=40 else None,ms=4.6,ls=['-','--','-.',':','--','-.'][j],**style)
        if bar:ax.set_xticks(x,[r[0] for r in rows],rotation=38 if len(rows)>7 else 0)
        ax.set_xlabel(h[0]);ax.set_ylabel(c.get('y',''))
        ax.spines[['right','top']].set_visible(False)
        ax.spines[['left','bottom']].set_color('#a4aab4')
        ax.grid(axis='y',ls='--',color='#dfe1e6',lw=.7);ax.set_axisbelow(True)
        ax.tick_params(colors='#525963',labelsize=9)
        ax.legend(frameon=False,loc='lower center',bbox_to_anchor=(.5,1.015),ncol=min(3,n),fontsize=10)
        out=io.BytesIO()
        fig.savefig(out,format=fmt,dpi=300,bbox_inches='tight',pad_inches=.09,metadata={'Creator':'SZU Report Studio'})
        return out.getvalue()

def cli(a):
    project=json.loads(a.project.read_text(encoding='utf-8-sig'))
    if a.command=='charts':
        data=chart(project,a.output.suffix[1:].lower())
        info=dict(output=str(a.output),data_sha256=sha256(project['data'].encode()).hexdigest())
    else:
        result=review(project)
        if a.command=='language':result={'language':result['language']}
        if a.command=='rubric':result={k:v for k,v in result.items() if k not in ('language','teacher')}
        if a.output.suffix.lower()!='.json':raise ValueError('请指定新 JSON 文件')
        data=json.dumps(result,ensure_ascii=False,indent=2).encode()
        info=dict(output=str(a.output),status='needs_review')
    a.output.parent.mkdir(parents=True,exist_ok=True)
    with a.output.open('xb') as f:f.write(data)
    return info
