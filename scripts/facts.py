"""Compare labelled quantitative observations to matched evidence, never to an answer key.
Only simple scalars, tabular data and locally unambiguous prose are auto-bound.
"""
import csv
from decimal import Decimal, InvalidOperation
import re
import unicodedata

def norm(x):
    return unicodedata.normalize('NFKC',str(x)).replace('−','-').strip()

def label(s):
    return re.sub(r'[\s_-]+','',norm(s)).casefold()

# Decimal factors convert to a shared base only within the same dimension.
# Percentage points and relative percentages are deliberately different.
UNITS = {}
for dim, choices in {
    'time': [('1','s sec secs second seconds 秒'),('0.001','ms msec millisecond milliseconds 毫秒'),
             ('0.000001','μs us 微秒'),('1e-9','ns 纳秒'),('60','min minute minutes 分钟'),('3600','h hour hours 小时')],
    'length': [('1','m 米'),('1e3','km 千米 公里'),('1e-2','cm 厘米'),('1e-3','mm 毫米'),('1e-6','μm 微米'),('1e-9','nm 纳米')],
    'mass': [('1','g 克'),('1e3','kg 千克'),('1e-3','mg 毫克'),('1e-6','μg 微克')],
    'volume': [('1','L 升'),('1e-3','mL ml 毫升'),('1e-6','μL μl 微升')],
    'frequency': [('1','Hz 赫兹'),('1e3','kHz'),('1e6','MHz'),('1e9','GHz')],
    # Concentrations use g/L as base. For speed use m/h, which permits
    # exact decimal factors even for comparisons between km/h and m/s.
    'mass/volume': [('1','g/L g/l 克/升 克每升 mg/mL mg/ml kg/m3'),
                    ('0.001','mg/L mg/l 毫克/升 毫克每升 μg/mL μg/ml ug/mL'),
                    ('0.000001','μg/L μg/l ug/L 微克/升 微克每升 ng/mL ng/ml')],
    'speed': [('3600','m/s 米/秒 米每秒'),('36','cm/s 厘米/秒 厘米每秒'),
              ('3.6','mm/s 毫米/秒 毫米每秒'),('1000','km/h km/hr 公里/小时 千米/小时 千米每小时')],
    'ratio': [('0.01','% percent percentage 百分比 百分数'),('0.001','‰')],
    'points': [('1','pp 百分点')],
}.items():
    for factor, names in choices:
        for unit in names.split():
            UNITS[unit]=(dim,Decimal(factor))

UNIT='(?:'+'|'.join(re.escape(u) for u in sorted(UNITS,key=len,reverse=True))+r')(?![A-Za-z0-9/])'
NUM=r'[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?(?:[eE][+-]?\d+)?|[+-]?\.\d+(?:[Ee][+-]?\d+)?'
VALUE=re.compile(r'(?P<v>'+NUM+r')\s*(?P<u>'+UNIT+r')?')
MISSING={'','n/a','na','n.a.','null','none','--','—','–','-','缺失','未报告'}

def unit_header(text):
    """Split a trailing unit as a whole, never the denominator of a compound."""
    text=norm(text)
    # Parentheses and brackets give exact boundaries, also for unfamiliar units.
    m=re.search(r'(?:\(([^()]+)\)|\[([^\[\]]+)\])$',text)
    if m:
        raw=(m[1] or m[2]).strip()
        compact=re.sub(r'\s*/\s*','/',raw)
        if compact in UNITS or re.fullmatch(r'[a-zA-Zμ°/%0-9.·^-]{1,24}',compact):
            return text[:m.start()].strip(),compact
        return text,''
    if text in UNITS:return text,''
    # Accept 'Metric mg/L' and 'Metric / mg/L'. A slash embedded within
    # a token (including an unfamiliar unit such as mol/L) is not a separator.
    m=re.search(r'(?:\s+/\s*|\s+)('+UNIT+r')$',text)
    if m:
        prefix=text[:m.start()].strip()
        if prefix and not prefix.endswith('/'):
            return prefix,m[1]
    return text,''

def scalar(value, header_unit=''):
    text=norm(value)
    m=VALUE.fullmatch(text)
    if m:
        return m['v'].replace(',',''),m['u'] or header_unit
    # Unknown units must match exactly. Do not infer conversions by resemblance.
    m=re.fullmatch(r'('+NUM+r')\s*([A-Za-z°μ%][A-Za-z°μ0-9/%·^-]*)',text)
    return (m[1].replace(',',''),m[2]) if m else None

def quantity(value,unit):
    dim,factor=UNITS.get(unit,('unit:'+unit,Decimal(1)))
    return (dim,Decimal(value)*factor)

def incompatible(header,cell):
    return bool(header and cell and quantity('1',header)!=quantity('1',cell))

def col_letter(i):
    s=''
    while i:
        i,rem=divmod(i-1,26)
        s=chr(65+rem)+s
    return s

def observations(slide,warnings):
    table=slide.get('table') or []
    if table:
        for i,row in enumerate(table[1:],2):
            if not row:continue
            for j,(head,v) in enumerate(zip(table[0][1:],row[1:]),2):
                metric,u=unit_header(head)
                if re.search(r'\d',norm(v)) and norm(v).casefold() not in MISSING:
                    yield f'table:{i}:{j}',str(row[0]),metric,v,u
    data=slide.get('chart') or {}
    cats=data.get('categories') or []
    for i,series in enumerate(data.get('series',[]),1):
        metric,u=unit_header(series.get('name',''))
        chart_unit=norm(data.get('unit') or '')
        chart_unit=unit_header(chart_unit)[1] or chart_unit
        if incompatible(u,chart_unit):
            warnings.append(f'Chart series {i} unit {u} conflicts with axis unit {chart_unit}.')
        if len(series.get('values',[]))!=len(cats):
            warnings.append('Chart categories and series differ in length.')
        for j,(category,v) in enumerate(zip(cats,series.get('values',[])),1):
            if v is not None:
                yield f'chart:{i}:{j}',str(category),metric,v,chart_unit or u

def rows_from_anchor(item):
    """Yield cells in quoted rows. Use the original row and header, not a flattened quote."""
    quote=norm(item['quote'])
    text=norm(item['text'])
    lines=text.splitlines()
    if not lines:return
    filetype=item['file'].lower().rsplit('.',1)[-1]
    delim={'csv':',','tsv':'\t','xlsx':'\t'}.get(filetype)
    if not delim:
        delim=next((d for d in ['\t','|',','] if sum(d in l for l in lines)>=2),None)
    if not delim:return
    if filetype=='xlsx':
        def cell(r):return re.match(r'^([A-Z]+\d+):(.*)',r)
    else:
        def cell(r):return None
    try:
        parsed=list(csv.reader([l.strip('|') if delim=='|' else l for l in lines],delimiter=delim,strict=True))
    except csv.Error:return
    if len(parsed)!=len(lines):return
    # Header can live in a prior 20-line block for CSV, TSV or Excel.
    headers=item.get('header') or lines[0]
    try:
        names=next(csv.reader([headers.strip('|') if delim=='|' else headers],delimiter=delim,strict=True))
    except (csv.Error,StopIteration):return
    if len(names)<2:return
    hmap={}
    for n,h in enumerate(names,1):
        p=cell(h)
        letter=re.sub(r'\d+$','',p[1]) if p else col_letter(n)
        hmap[letter]=unit_header(p[2] if p else h)
    compact=lambda s:re.sub(r'\s+','',norm(s))
    # The caller has already verified the quote. Restrict matches to its exact span.
    lo=item['offset']
    hi=lo+len(compact(quote))
    pos=0
    match=re.search(r'(?:^|!)L(\d+)',item['locator'])
    first=int(match[1]) if match else 1
    for k,(line,row) in enumerate(zip(lines,parsed)):
        start=pos
        pos+=len(compact(line))
        if len(row)<2 or start<lo or pos>hi:continue
        firstcell=cell(row[0])
        if firstcell and not re.fullmatch(r'A\d+',firstcell[1]):continue
        category=(firstcell[2] if firstcell else row[0]).strip()
        for j,s in enumerate(row[1:],2):
            p=cell(s)
            coord=p[1] if p else f'{col_letter(j)}{first+k}'
            key=re.sub(r'\d+$','',coord)
            if key not in hmap:continue
            metric,u=hmap[key]
            val=scalar(p[2] if p else s,u)
            if val is not None:
                yield dict(row=category,metric=metric,value=val[0],unit=val[1],cell=coord,header_unit=u)

def token(category):
    text=norm(category)
    constrained=re.match('[A-Za-z0-9]',text)
    left=r'(?<![A-Za-z0-9])' if constrained else ''
    right=r'(?![A-Za-z0-9])' if re.search('[A-Za-z0-9]$',text) else ''
    return left+re.escape(text)+right

def statistics(text):
    # Distinguish central tendencies even when a quoted sentence has just one series.
    return {key for key,pattern in (
        ('mean',r'\b(?:mean|average)\b|均值|平均'),
        ('median',r'\bmedian\b|中位'),
        ('sd',r'\b(?:standard deviation|sd)\b|标准差'),
        ('se',r'\b(?:standard error|se)\b|标准误'),
        ('max',r'\b(?:maximum|max)\b|最大'),
        ('min',r'\bminimum\b|最小'),
    ) if re.search(pattern,text,re.I)}

def prose(quote,category,metric,only_metric):
    """Match '12 ms for Group A' or '甲组为12毫秒'. Never assign by number order."""
    s=norm(quote)
    if not norm(category):return
    key=token(category)
    hint=re.escape(metric)
    if not only_metric:
        if not metric or not re.search(hint,s,re.I):return
        parts=[p for p in re.split(r'[;；\n。]',s) if re.search(hint,p,re.I)]
        if len(parts)!=1:return
        s=parts[0]
    terms=statistics(str(metric))
    located=statistics(s)
    if terms and located and terms!=located:return
    pre=r'(?<![a-zA-Z0-9.])'+VALUE.pattern+r'\s+(?i:for|in|of|with)\s+(?i:group\s+)?'+key
    after=(key+r'(?:组)?\s*(?:(?i:had|was|is|has|took|recorded|reported|measured)\s+|为|是|达到|耗时|[:=,|])?\s*'
           +r'(?:(?i:'+hint+r')\s*(?:为|是|[:=]|(?i:was|is))?\s*)?'+VALUE.pattern)
    for pat in (pre,after):
        for m in re.finditer(pat,s):
            yield dict(row=category,metric=metric,value=m['v'].replace(',',''),unit=m['u'] or '',span=m[0].strip())

def compare(slide,anchors,warnings):
    """Return measured cells with provenance plus simple two-group direction checks."""
    items=list(observations(slide,warnings))
    facts=[]
    claims=[]
    bindings={}
    for b in slide.get('bindings') or []:
        if not isinstance(b,dict) or not b.get('target'):
            warnings.append('Invalid observation binding.');continue
        if not isinstance(b['target'],str):
            warnings.append('Binding target must be a string.');continue
        if b['target'] in bindings:warnings.append('Duplicate binding: '+str(b['target']))
        bindings[b['target']]=b
    for a in anchors:
        a['cells']=list(rows_from_anchor(a))
    metrics={label(m) for _,_,m,_,_ in items}
    for target,category,metric,display,u in items:
        binding=bindings.pop(target,{})
        category_hint=binding.get('row',category)
        metric_hint=binding.get('metric',metric)
        candidates=[]
        taken=scalar(display,u)
        fact=dict(target=target,category=category,metric=metric,display=str(display),unit=taken[1] if taken else u,header_unit=u)
        facts.append(fact)
        for a in anchors:
            if 'evidence' in binding and a['index']!=binding['evidence']:continue
            structured=a['file'].lower().endswith(('.csv','.tsv','.xlsx'))
            if a['cells'] or structured:
                where=[c for c in a['cells'] if label(c['row'])==label(category_hint) and label(c['metric'])==label(metric_hint)]
            else:
                where=prose(a['quote'],str(category_hint),str(metric_hint),len(metrics)==1)
            for found in where:
                if 'cell' in binding and found.get('cell')!=binding['cell']:continue
                candidates.append(dict(evidence=a['index'],file=a['file'],locator=a['locator'],**found))
        fact['sources']=candidates[:8]
        fact['state']='manual'
        fact['reason']='group or metric not uniquely located'
        if taken is None:
            fact['reason']='compound measurement needs verification'
        elif incompatible(u,taken[1]):
            fact.update(state='mismatch',reason='displayed cell and header units conflict')
        elif any(incompatible(c.get('header_unit'),c['unit']) for c in candidates):
            fact['reason']='cited cell and header units conflict'
        elif label(category_hint)!=label(category) or label(metric_hint)!=label(metric):
            fact['reason']='source and displayed labels differ; inspect alias'
        elif candidates:
            try:
                originals={quantity(c['value'],c['unit']) for c in candidates}
                if len(originals)==1:
                    original=next(iter(originals))
                    actual=quantity(*taken)
                    if original[0]==actual[0] and candidates[0]['unit']!=taken[1]:
                        base=quantity('1',candidates[0]['unit'])[1]
                        shown=quantity('1',taken[1])[1]
                        fact['conversion']=dict(dimension=actual[0],source_factor=str(base),
                                                display_factor=str(shown),source_base=str(original[1]),
                                                display_base=str(actual[1]))
                    if original==actual:
                        fact.update(state='matched',reason='same quantity' if taken[1]==candidates[0]['unit'] else 'equivalent unit conversion')
                    elif original[0]!=actual[0]:
                        fact.update(state='mismatch',reason='unit dimension differs or unit omitted')
                    elif candidates[0]['unit']!=taken[1]:
                        fact.update(state='mismatch',reason='unit conversion changes magnitude')
                    else:
                        fact.update(state='mismatch',reason='wrong value for group and metric')
                else:fact['reason']='conflicting observations; bind one source row'
            except (ArithmeticError,InvalidOperation):
                fact['reason']='unsupported numeric range'
        if fact['state']!='matched':
            exp=', '.join(c['value']+' '+c['unit'] for c in candidates[:3])
            shown=' '.join(taken).strip() if taken else str(display)
            warnings.append(f"{target} {category} / {metric} {fact['state']}: {fact['reason']}. "
                            f"Shown {shown}"+(f", cited {exp}" if exp else ''))

    for key in bindings:warnings.append('Unknown binding target: '+str(key))
    # A plausible-looking sentence can reverse categories even with the table intact.
    # Recheck only unambiguously labelled claims; absence of a match is not endorsement.
    body=slide.get('body') or []
    statements=[('body:'+str(i),x) for i,x in enumerate([body] if isinstance(body,str) else body,1)]
    statements.extend((field,slide.get(field)) for field in ('title','subtitle','notes','claim'))
    statements.extend(('claim:'+str(i),e.get('claim')) for i,e in enumerate(slide.get('evidence') or [],1) if isinstance(e,dict))
    for field,text in statements:
        if not text or not re.search(r'\d',str(text)):continue
        for f in facts:
            if f['state']!='matched' or not f['sources']:continue
            src=f['sources'][0]
            for observation in prose(str(text),f['category'],f['metric'],len(metrics)==1):
                if not observation['unit'] and src['unit']:continue
                try:
                    if quantity(observation['value'],observation['unit'])!=quantity(src['value'],src['unit']):
                        warnings.append(f"{field}: labelled value contradicts {f['target']}: {observation['span']}")
                except ArithmeticError:
                    warnings.append(f"{field}: numeric range requires verification.")

    # Re-evaluate explicit comparisons against BOTH the source and the rendered
    # numbers. Each quantifier expands to separate tests, never a pooled mean.
    for field,text in statements:
        if not text:continue
        for statement in re.split(r'[。；;\n]|(?<=[a-z])\.\s+',str(text)):
            claims.extend(directions(field,statement,facts,warnings))
    return facts,claims


DIRECTION = re.compile(r'\b(higher|lower|greater|smaller|longer|shorter|fewer|more|less|larger)\b|'
                       r'高于|低于|较低|较高|更低|更高|更短|更长|更少|更多|小于|大于',re.I)
LOWER={'lower','less','smaller','shorter','fewer','低于','较低','更低','更短','更少','小于'}
UNIVERSAL=re.compile(r'\b(both|all|each|every)\b|均(?!值|数|方|匀)|皆|都|所有|每(?:一)?(?:个|项|种|次|组)',re.I)


def directions(field,text,observations,warnings):
    if not observations:return []
    text=norm(text)
    terms=list(DIRECTION.finditer(text))
    if len(terms)!=1 or re.search(r'\b(?:no|not|never|without|neither|whether|if|may|might|could)\b|未|无|不|没有|[?？]|假如|如果|是否',text,re.I):
        return []
    term=terms[0]
    lower=term[0].casefold() in LOWER
    pre=text[:term.start()]
    all_groups={label(f['category']):f['category'] for f in observations}
    if len(all_groups)!=2 or '' in all_groups:return []
    def mentions(name,phrase):
        # A and B can be labels. Never read an indefinite article as arm A.
        flags=0 if len(norm(name))==1 else re.I
        return re.search(token(name),phrase,flags)
    groups=[key for key,name in all_groups.items() if mentions(name,pre)]
    if len(groups)==2 and '比' in pre:
        groups=[key for key,name in all_groups.items() if mentions(name,pre.split('比')[-2])]
    if len(groups)!=1:return []
    keys={label(f['metric']):f['metric'] for f in observations}
    named=[k for k,v in keys.items() if v and re.search(token(v),text,re.I)]
    all_metrics=UNIVERSAL.search(text)
    if len(keys)>1 and not (named or all_metrics):return []
    if len(keys)>1 and not named and re.search(r'\bboth\b',text,re.I) and len(keys)!=2:
        warnings.append(field+': “both” does not identify which two displayed metrics to compare.')
        return []
    selected=named or list(keys)
    checks=[]
    for key in selected:
        cols=[f for f in observations if label(f['metric'])==key]
        if len(cols)!=2 or any(f['state']=='manual' or not f['sources'] for f in cols):
            if all_metrics:warnings.append(field+': missing or ambiguous data for universal comparison: '+key)
            continue
        cols.sort(key=lambda f:label(f['category'])!=groups[0])
        c,d=cols
        if label(c['category'])==label(d['category']):continue
        try:
            x,y=[quantity(f['sources'][0]['value'],f['sources'][0]['unit']) for f in (c,d)]
            a,b=[quantity(*scalar(f['display'],f['unit'])) for f in (c,d)]
        except (ArithmeticError,TypeError):
            continue
        if x[0]!=y[0]:continue
        ok=x[1]<y[1] if lower else x[1]>y[1]
        shown=(a[1]<b[1] if lower else a[1]>b[1]) if a[0]==b[0] else None
        checks.append(dict(subject=c['category'],other=d['category'],metric=c['metric'],field=field,
                           statement=text,direction='lower' if lower else 'higher',
                           relation='equal' if x[1]==y[1] else ('lower' if x[1]<y[1] else 'higher'),
                           matched=ok and shown is True,source_matches=ok,display_matches=shown,
                           sources=[f['sources'][0] for f in cols],targets=[c['target'],d['target']]))
        prefix='Headline' if field=='title' else field
        if not ok:warnings.append(prefix+' direction conflicts with cited values: '+c['metric'])
        elif shown is False:warnings.append(prefix+' direction conflicts with displayed values: '+c['metric'])
    return checks
