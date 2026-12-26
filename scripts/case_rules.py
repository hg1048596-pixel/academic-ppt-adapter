"""Extract checkable obligations from the original task, never from the generated plan."""
import re, math, unicodedata
from pathlib import Path

NUMS = dict(zip('one two three four five six seven eight nine ten eleven twelve thirteen fourteen fifteen sixteen seventeen eighteen nineteen twenty'.split(), range(1,21)))
NUMS.update(dict(zip('一二三四五六七八九十',range(1,11))))
NUMS['两']=2
N = r'(?<![\w.])(\d+(?:\.\d+)?|'+'|'.join(NUMS)+r')(?![A-Za-z0-9])'
def number(x):
    if isinstance(x,bool):return
    v=NUMS.get(str(x).lower(),x)
    try:
        n=float(v)
        if n>0 and math.isfinite(n):return int(n) if n.is_integer() else n
    except (TypeError,ValueError):pass

def read_task(case_path):
    p=Path(case_path).resolve().parent/'task.md'
    return p.read_text(encoding='utf-8-sig') if p.is_file() else ''

def text_of(case,task):
    return '\n'.join([case[k] for k in ('task','request','instructions','prompt','brief','description','requirements') if isinstance(case.get(k),str)]+[task])

def paths(v):
    if isinstance(v,str):return [v]
    if isinstance(v,list):return [x for it in v for x in paths(it)]
    if isinstance(v,dict):
        for k in ('path','file','filename','relative_path','source','name'):
            if k in v:return paths(v[k])
    return []

# Only a speaking time is a total budget. Scientific measurements, per-page
# allocations and tool timeouts are common in this same task description.
TIME = re.compile(r'(?<![a-z0-9.])(\d+(?:\.\d+)?|'+ '|'.join(NUMS) +
                  r')[\s-]*(minutes?|mins?|seconds?|secs?|s|分钟|秒钟?)(?![a-z])',re.I)
TIME_CONTEXT = re.compile(r'\b(?:duration|presentation|talk|speech|briefing|pitch|speaking|delivery|deliver|present|'
                          r'report|seminar|lecture|slides?|pages?|time limit|time budget|time allowed|in total|total time|time slot)\b|'
                          r'讲解|用时|时长|演讲|限时|汇报|报告|展示|讲述|时间限制|总时间|幻灯片|内完成|\d\s*页',re.I)
NOT_TALK = re.compile(r'\b(?:generation|execution|timeout|runtime|model|agent|computation|latency|delay|reaction|'
                      r'median|mean|trial|interval|measurement|incubate|observe|training|observation|experiment|exposure)\b|'
                      r'计算时间|生成时间|运行时间|超时|实验|延迟|均值|中位数|观测|测量|反应时间|孵育',re.I)

def durations(line):
    for m in TIME.finditer(line):
        left=re.split(r'[!?。;；]|(?<!\d)\.|\.(?!\d)',line[:m.start()])[-1]
        right=re.split(r'[!?。;；]|(?<!\d)\.|\.(?!\d)',line[m.end():])[0]
        prefix=re.split('[,，]',left)[-1].strip()
        suffix=re.split('[,，]',right)[0].lstrip()
        if re.search(r'(?:per (?:slide|page)|\beach|每页|每张|单页)\s*(?:[:为]|to|of)?\s*$',prefix,re.I):continue
        if re.match(r'(?:(?:per|for each|a) (?:slide|page)|each\b|/\s*(?:slide|page|页)|每页|每张|[- ]*(?:video|animation|clip)\b)',suffix,re.I):continue
        if re.search(r'\b(?:slide|page)\s*#?\s*\d+|第\s*\d+\s*页',prefix,re.I) and not re.search(r'in total|total time|总时长',suffix,re.I):continue
        if re.match(r'(?:(?:to|for|on) (?:slide|page)\s*\d+|测试|实验|孵育)',suffix,re.I):continue
        if NOT_TALK.search(prefix) and not re.search(r'(?:talk|presentation|speech|演讲|汇报)(?: duration|时长)?[:为 ]*$',prefix,re.I):continue
        context=TIME_CONTEXT.search(prefix[-65:]+' '+suffix[:36])
        standalone=not left.strip() and not suffix
        linked=not prefix and TIME_CONTEXT.search(left[-55:]) and not re.search(r'\b(?:slide|page)\s*#?\s*\d+|第\s*\d+\s*页',left,re.I)
        if not (context or standalone or linked or re.fullmatch(r'(?:use|allow|limit to|at most|no more than|up to|共|不超过|控制在|时间[:为]?)',prefix,re.I)):continue
        val=number(m[1])
        if val:yield val*(60 if m[2].lower().startswith(('m','分')) else 1),m[0]

def needs_start(text):
    old=r'(?:starting|initial|existing|original|old|input|source)\s+(?:slide\s+)?(?:deck|slides|presentation|pptx?|powerpoint)\b'
    zh=r'(?:沿用|修改|迁移|改编|保留|编辑|调整|使用|基于|按照?|在|以|将|从)(?:所?提供的?|给定的?)?(?:原稿|旧稿|起始稿|原始幻灯片|原始PPT)'
    for m in re.finditer(old+'|'+zh,text,re.I):
        if re.search(r'(?:without|no|do not use|ignore)\s+(?:(?:the|an?)\s+)?$|(?:不必|不用|无需|没有|不)$',text[max(0,m.start()-26):m.start()],re.I):continue
        if re.match(r'\s*(?:template\b|模板)',text[m.end():],re.I):continue
        return True
    return False

def extract(case,case_path,task=''):
    base=Path(case_path).resolve().parent
    trace=[]; problems=[]; rule={'sources':[]}
    def add(k,value,where):
        if value is None or value=='':return
        if k in ('template','start','sources'):
            if not isinstance(value,str) or not Path(value).suffix:return
            if k in ('template','start') and Path(value).suffix.lower() not in ('.pptx','.potx'):return
            p=(base/value).resolve()
            if not p.exists() and len(Path(value).parts)==1:
                found=[q.resolve() for q in base.rglob('*') if q.name==value and q.is_file()]
                if len(found)==1:p=found[0]
            value=str(p)
        trace.append(dict(field=k,value=value,origin=where))
        if k=='sources':
            if value not in rule[k]:rule[k].append(value)
        elif k in rule and rule[k]!=value and str(rule[k]).casefold()!=str(value).casefold():
            problems.append('case: conflicting '+k+' requirements '+repr(rule[k])+' / '+repr(value))
        else:rule[k]=value
    aliases={'count':('slide_count','num_slides','exact_slides','total_slides','page_count','slides_count'),
      'seconds':('duration_seconds','time_limit_seconds','total_seconds','time_budget_seconds','presentation_seconds'),
      'min_body_pt':('min_body_pt','minimum_body_pt','body_min_pt','min_body_font_size','min_body_font_pt'),
      'start':('start','starting_deck','start_deck','starting_pptx','source_deck','input_pptx','original_deck'),
      'template':('template','template_pptx','target_template','template_path'),
      'sources':('required_sources','required_files','source_files','papers','paper','sources'),
      'language':('language','output_language'),'audience':('audience','target_audience'),
      'deck':('output_pptx','pptx_filename')}
    for group in ('','constraints','requirements','presentation','materials','inputs','input','deliverables'):
        obj=case.get(group) if group else case
        if group=='materials' and isinstance(obj,list):
            for n,item in enumerate(obj):
                if isinstance(item,dict) and item.get('source'):
                    for x in paths(item['source']):add('sources',x,f'case.materials[{n}].source')
        if not isinstance(obj,dict):continue
        for key,names in aliases.items():
            names=list(names)
            if key=='sources' and group in ('materials','inputs','input'):names.append('source')
            if group in ('constraints','requirements','presentation') and key in ('count','seconds'):names.extend([key, 'slides' if key=='count' else 'time_seconds'])
            for name in names:
                if name not in obj:continue
                v=obj[name]; origin='case.'+(group+'.' if group else '')+name
                if key in ('count','seconds','min_body_pt'):
                    if isinstance(v,dict):
                        if key=='count':
                            for k in ('min','max'):
                                if number(v.get(k)):add(k+'_count',number(v[k]),origin+'.'+k)
                        v=v.get('exact',v.get('value',v.get('max') if key=='seconds' else None))
                        if v is None and (rule.get('min_count') or rule.get('max_count')):continue
                    if number(v):add(key,number(v),origin)
                    else:problems.append('case: verify unsupported numeric constraint '+origin)
                elif key in ('start','template','sources'):
                    for x in paths(v):add(key,x,origin)
                elif isinstance(v,str):add(key,v,origin)
        for name in ('duration_minutes','time_limit_minutes','minutes','talk_minutes'):
            if number(obj.get(name)):add('seconds',60*number(obj[name]),'case.'+name)
    text=unicodedata.normalize('NFKC',text_of(case,task))
    # Explicit phrases only; avoid mistaking a cited page number or historical deck for the requested count.
    for line in text.splitlines():
        for m in re.finditer(N+r'[\s-]*(?:slides?\b|pages?\b)',line,re.I):
            before=line[:m.start()].lower().rstrip();after=line[m.end():].lower().lstrip()
            if re.match(r'(?:starting|original|source|input|old|existing)\b',after) or re.search(r'(?:source|original|from|existing|old|input)\s*$',before):continue
            if re.match(r'(?:\(\s*)?(?:excluding|not including|plus the cover)',after):
                problems.append('case: verify slide count exclusions');continue
            if re.search(r'(?:at least|minimum(?: of)?)$',before):key='min_count'
            elif re.search(r'(?:at most|no more than|up to|maximum(?: of)?)$',before):key='max_count'
            elif re.search(r'(?:\b(?:exactly|keep(?: all)?|make|create|deliver|prepare|use|slide count:?|task:|produce|total(?: of)?|into|to|in|of|with|a|an)|^)[\s:]*$',before):key='count'
            elif re.search(r'(?:talk|presentation|minutes?|seconds?|mins?|secs?)\s*[,]?$',before):key='count'
            else:continue
            add(key,number(m.group(1)),m.group(0))
        for m in re.finditer(r'(?:要求|制作|输出|控制在|共计?|正好|恰好|必须为|保留|最多|至少|限|不超过|压缩至|改为|改成|调整为|总页数[:：]?)\s*(\d+|[一二三四五六七八九十])\s*(?:页|张幻灯片)',line):
            add('max_count' if m.group().startswith(('最多','不超过')) else 'min_count' if '至少' in m.group() else 'count',number(m[1]),m[0])
        for seconds,origin in durations(line):add('seconds',seconds,origin)
        for pat in (r'(?:minimum|at least|≥|no smaller than)\s*(\d+(?:\.\d+)?)\s*(?:pt|points?)\s*(?:body|正文)',
                    r'(?:正文|body(?: text)?)[^,，。.\n]{0,20}?(?:至少|最低|不小于|不得小于|≥|minimum|at least|no smaller than)\s*(\d+(?:\.\d+)?)\s*(?:pt|磅|points?)'):
            for m in re.finditer(pat,line,re.I):add('min_body_pt',number(m[1]),m[0])
        for m in re.finditer(r'(begin from|starting (?:deck|presentation)|adapt|start from|template|起始稿|原稿|模板)\s*[:：=]?\s*[\x60"\']?([^\s\x60"\',，。:<>]+\.(?:pptx|potx))',line,re.I):
            add('template' if m[1].lower() in ('template','模板') else 'start',m[2],m[0])
    if needs_start(text):rule['needs_start']=True
    for k in ('min_count','max_count'):
        if k in rule and 'count' in rule and (rule[k]>rule['count'] if k.startswith('min') else rule[k]<rule['count']):
            problems.append('case: conflicting slide limits')
    return dict(expected=rule,origins=trace,conflicts=list(dict.fromkeys(problems)))

def compare(facts,plan,actual_count,*,template,initial,sources):
    required=facts['expected']
    problems=list(facts['conflicts'])
    slides=plan['slides']
    spec=plan.get('constraints',{})
    actual=dict(count=actual_count,template=str(template),start=str(initial) if initial else None,sources=list(map(str,sources)))
    if not isinstance(actual_count,int):problems.append('case: actual slide count unknown')
    else:
        for key,test in [('count',lambda n:n!=actual_count),('min_count',lambda n:n>actual_count),('max_count',lambda n:n<actual_count)]:
            if key in required and test(required[key]):problems.append(f'case: {key} expected {required[key]}, got {actual_count}')
    secs=[s.get('seconds') for s in slides]
    if any(type(v) not in (float,int) or not number(v) for v in secs):
        if required.get('seconds') or spec.get('seconds'):problems.append('case: missing or invalid per-slide seconds')
    else:
        actual['seconds']=sum(secs)
        if required.get('seconds') and sum(secs)>required['seconds']:
            problems.append(f"case: {sum(secs)}s exceeds {required['seconds']}s")
    for k in ('start','template'):
        if required.get(k) and required[k]!=actual[k]:
            problems.append(f"case: {k} must use {required[k]}, got {actual[k]}")
    if required.get('needs_start') and not initial:problems.append('case: starting presentation omitted')
    for s in required.get('sources',[]):
        if s not in actual['sources']+[actual['template'],actual['start']]:problems.append('case: required source missing '+s)
    if required.get('deck') and Path(required['deck']).name!=plan.get('deck','presentation.pptx'):problems.append('case: wrong PPTX filename')
    for k in ('audience','language'):
        if required.get(k) and spec.get(k) and str(required[k]).strip().casefold()!=str(spec[k]).strip().casefold():
            problems.append(f'case: verify {k} differs from task')
    if required.get('language'):
        lang=required['language'].lower()
        text=' '.join(str(s.get('title',''))+' '+str(s.get('notes','')) for s in slides)
        if lang in ('chinese','zh','zh-cn','中文','简体中文') and not re.search('[一-鿿]',text):problems.append('case: Chinese text absent')
        if lang in ('english','en','英文','英语') and not re.search('[a-zA-Z]',text):problems.append('case: English text absent')
    return dict(**facts,actual=actual,warnings=list(dict.fromkeys(problems)))
