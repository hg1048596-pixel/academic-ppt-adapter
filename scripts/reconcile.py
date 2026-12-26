"""Narrow corrections of permutations and accidental relabellings. No estimation."""
from copy import deepcopy
from collections import Counter
from decimal import Decimal
from facts import scalar, label
import evidence, re

def correction(rows,allow_unit):
    if len(rows)<2 or any(r['state']!='mismatch' or len(r['sources'])!=1 for r in rows):return
    sources=[r['sources'][0] for r in rows]
    if len({(s['file'],s['locator']) for s in sources})!=1:return
    for r,s in zip(rows,sources):
        if label(r['category'])!=label(s['row']) or label(r['metric'])!=label(s['metric']):return
    if len({(label(s['row']),label(s['metric'])) for s in sources})!=len(sources):return
    shown=[scalar(r['display'],r['header_unit']) for r in rows]
    if not all(shown):return
    if all(r['reason']=='wrong value for group and metric' for r in rows):
        if len({s['unit'] for s in sources})>1:return
        if Counter(Decimal(x[0]) for x in shown)==Counter(Decimal(s['value']) for s in sources):
            return 'restore permuted observations'
    if (allow_unit and all(r['reason']=='unit conversion changes magnitude' and
        r['target'].startswith('table:') and not r['header_unit'] for r in rows)
        and len({(x[1],s['unit']) for x,s in zip(shown,sources)})==1
        and all(Decimal(x[0])==Decimal(s['value']) for x,s in zip(shown,sources))):
        return 'restore original cell units'

def prepare(plan,idx,task):
    result=[]
    if plan.get('auto_values') is False or plan.get('mode')=='native':return result
    for n,slide in enumerate(plan['slides'],1):
        if not (slide.get('table') or slide.get('chart')) or slide.get('chart_from'):continue
        if slide.get('bindings') or slide.get('derived') or slide.get('auto_values') is False:continue
        if slide.get('table') and len(set(map(len,slide['table'])))!=1:continue
        report=evidence.verify(idx,[slide]);row=report['pages'][0]
        if any('changed since indexing' in w for w in report['warnings']):continue
        if not row['checks'] or not all(c['matched'] and c.get('occurrences')==1 for c in row['checks']):continue
        cells=row['fact_checks']
        if any(r['state']=='manual' for r in cells):continue
        bad=[r for r in cells if r['state']=='mismatch']
        if not bad:continue
        allow=not re.search(r'\b(?:convert|units?|rescale|express|round|seconds? per)\b|换算|单位|以秒|转为|折算|保留.*小数',task,re.I)
        action=correction(bad,allow)
        if not action:continue
        fresh=deepcopy(slide)
        for item in bad:
            source=item['sources'][0]
            typ,a,b=item['target'].split(':');a,b=int(a)-1,int(b)-1
            value=source['value']
            if typ=='chart':
                fresh['chart']['series'][a]['values'][b]=int(value) if re.fullmatch(r'-?\d+',value) else value
            else:
                unit=source['unit'] if not item['header_unit'] else ''
                fresh['table'][a][b]=value+((' ' if unit!='%' else '')+unit if unit else '')
        updated=evidence.verify(idx,[fresh])['pages'][0]
        if updated['warnings'] or len(cells)!=len(updated['fact_checks']) or any(r['state']!='matched' for r in updated['fact_checks']):continue
        plan['slides'][n-1]=fresh
        result.append(dict(page=n,action=action,before=bad,after=[(c['target'],c['display']) for c in updated['fact_checks']]))
    return result
