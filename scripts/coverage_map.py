"""Trace file-use, citations and required statements to their final locations.
Only copy short original statements when scope, target and source are unambiguous.
"""
from pathlib import Path
from zipfile import ZipFile
import re, unicodedata, xml.etree.ElementTree as ET
import case_rules, evidence
from workbook import links, R, A
P='{http://schemas.openxmlformats.org/presentationml/2006/main}'

def flat(x):
    return re.sub(r'[\s\u00ad\u200b]+','',unicodedata.normalize('NFKC',str(x))).casefold()

def terms(s):
    def key(w):
        w=re.sub(r'(?<=[a-z]{4})ing$|(?<=[a-z]{4})s$','',w)
        return w
    words={key(w) for w in re.findall(r'[a-z]{4,}',s.casefold())}
    words-=set('slide page show last final include state body text cite that part exact sentence caveat visible both limitation explicitly required file source evidence quote mention place note warn first report from where their should must present'.split())
    for group in re.findall('[一-鿿]{2,}',s):
        words.update(group[i:i+2] for i in range(len(group)-1))
    return words

def _match(idx,name):
    return evidence._lookup(idx,str(name)) or {}

def obligations(case,task,facts,idx):
    text=case_rules.text_of(case,task)
    required=list(facts['expected'].get('sources',[]))
    must=[]
    for block in re.split(r'[。；;\n]|(?<=\.)\s+',text):
        if not re.search(r'\b(?:cite|quote|reference)\b|须引用|逐一引用|标明出处|注明出处|引述',block,re.I):continue
        if re.search(r'\b(?:do not|need not|no need to|optional to) (?:cite|quote|reference)|无需引用|不必引用',block,re.I):continue
        every=re.search(r'\b(?:all|each|both|every)\b|每份|每个|全部|所有|均须|逐一',block,re.I)
        for path in required+[f['path'] for f in idx['files']]:
            if (every and path in required) or Path(path).name.casefold() in block.casefold():
                if path not in must:must.append(path)
    rows=[]
    for entry in case.get('required_statements',[]) or []:
        if isinstance(entry,dict):rows.append(dict(entry,origin='case',auto=False))
    # A page requirement followed by a source-specific literal quotation instruction.
    for m in re.finditer(r'(?P<target>(?:(?:final|last|first) (?:slide|page)|(?:slide|page)\s*\d+|末页|尾页|最后一页|第\s*\d+\s*页))(?P<topic>[^.\n。]{1,260})[.。]?\s*(?P<ref>[^\n。]{0,180})',text,re.I):
        target,topic,ref=m.group('target','topic','ref')
        if not re.search(r'body|visib|正文|可见',topic,re.I):continue
        if not re.search(r'exact (?:sentence|quote|wording)|verbatim|逐字|原句',topic+ref,re.I):continue
        sources=[f for f in idx['files'] if Path(f['path']).name.casefold() in (topic+' '+ref).casefold()]
        if len(sources)!=1:
            rows.append(dict(page=target,origin=m[0],ambiguous='identify the required source',auto=False))
            continue
        src=sources[0]; scores=[]
        for u in src['units']:
            for s in re.split(r'(?<=[.!?])\s+|(?<=[。！？])|\n',u['text']):
                s=s.strip()
                if not s:continue
                common=sorted(terms(topic)&terms(s))
                scores.append((len(common),s,u['locator'],common))
        scores.sort(reverse=True)
        page=re.search(r'\d+',target)
        page=int(page[0]) if page else (1 if target.lower().startswith('first') else 'last')
        rec=dict(page=page,file=src['path'],origin=m[0],field='body',auto=False)
        if scores and scores[0][0]>=2 and (len(scores)==1 or scores[1][0]+2<=scores[0][0]):
            count,q,loc,words=scores[0]
            rec.update(quote=q,locator=loc,matched_terms=words,auto=len(q)<=180)
        else:rec.update(ambiguous='verify required sentence against the original',candidates=[s[1][:220] for s in scores[:3]])
        rows.append(rec)
    return dict(read=required,cite=must,place=rows)

def requirements(case,task,facts,idx,plan):
    rules=obligations(case,task,facts,idx)
    for rec in plan.get('coverage',[]) or []:
        if isinstance(rec,dict):rules['place'].append(dict(rec,origin='plan',auto=False))
    return rules

def target(n,total):
    if n in ('last','final',-1):return total
    if str(n).isdigit() and 1<=int(n)<=total:return int(n)
    return 0

def prepare(plan,rules,idx):
    changes=[]
    for rec in rules['place']:
        if not rec.get('auto') or plan.get('auto_quote') is False:continue
        n=target(rec.get('page'),len(plan['slides']))
        if not n:continue
        slide=plan['slides'][n-1]
        q=rec['quote'];path=rec['file']
        body=slide.get('body') or []
        if isinstance(body,str):body=[body]
        if bool(re.search('[一-鿿]',q))!=bool(re.search('[一-鿿]',slide['title'])):continue
        if slide.get('kind')=='cover' or len(body)>4:continue
        changed=[]
        # Do not silently change a negation or replace a near paraphrase.
        if flat(q) not in flat(' '.join(body)):
            if any(len(terms(q)&terms(v))>=2 for v in body):continue
            body.append(q);slide['body']=body;changed.append('body')
        if not any(flat(q) in flat(e.get('quote','')) and _match(idx,e.get('file','')).get('path')==path and e.get('locator')==rec['locator'] for e in slide.get('evidence',[])):
            slide.setdefault('evidence',[]).append(dict(file=path,locator=rec['locator'],quote=q,claim=q))
            changed.append('evidence')
        if changed:
            changes.append(dict(page=n,action='insert required quotation',fields=changed,file=path,locator=rec['locator'],quote=q,terms=rec['matched_terms']))
    return changes

def read_surfaces(pptx,pdf):
    fields=[]
    with ZipFile(pptx) as z:
        ids=ET.fromstring(z.read('ppt/presentation.xml')).findall('./'+P+'sldIdLst/'+P+'sldId')
        rel=links(z,'ppt/presentation.xml')
        for item in ids:
            part=rel[item.get(R+'id')][1]
            xml=ET.fromstring(z.read(part));row={'body':'','visible':'','notes':'','pdf':''}
            for sp in xml.iter(P+'sp'):
                label=sp.find('./*/'+P+'cNvPr')
                if label is None or label.get('hidden') in ('true','1'):continue
                value=''.join(t.text or '' for t in sp.iter(A+'t'))
                row['visible']+=' '+value
                ph=sp.find('./*/'+P+'nvPr/'+P+'ph')
                if label.get('name')=='body' or (ph is not None and ph.get('type') in ('body','obj')):
                    row['body']+=' '+value
            for kind,part2 in links(z,part).values():
                if kind=='notesSlide':
                    for sp in ET.fromstring(z.read(part2)).iter(P+'sp'):
                        ph=sp.find('.//'+P+'ph')
                        if ph is not None and ph.get('type')=='body':row['notes']+=''.join(t.text or '' for t in sp.iter(A+'t'))
            fields.append(row)
    if pdf and Path(pdf).is_file():
        import proof
        try:fitz=proof._fitz()
        except ImportError:fitz=None
        if fitz:
            with fitz.open(str(pdf)) as doc:
                for page,row in zip(doc,fields):row['pdf']=page.get_text()
    return fields

def audit(rules,idx,verified,pptx,pdf):
    warnings=[];rows=[];cites={}
    for p in verified['pages']:
        for ch in p['checks']:
            if ch.get('matched'):
                src=_match(idx,ch['file'])
                if src.get('sha256') and ch['sha256']==src['sha256']:
                    cites.setdefault(src['path'],[]).append(dict(page=p['page'],quote=ch['quote'],locator=ch['locator'],sha256=ch['sha256']))
    for file in rules['cite']:
        if not cites.get(file):warnings.append(f'required citation absent: {file}')
    fields=read_surfaces(pptx,pdf) if rules['place'] else []
    for rec in rules['place']:
        n=target(rec.get('page'),len(fields));field=rec.get('field','body')
        q=rec.get('quote','');path=_match(idx,rec.get('file','')).get('path')
        line=rec.get('text') or q
        row=dict(rec,actual_page=n,source_path=path)
        rows.append(row)
        if not n or not path or not q or field not in ('body','visible','notes') or rec.get('ambiguous'):
            warnings.append('required statement unresolved: '+str(rec)[:350]);continue
        data=fields[n-1]
        anchored=any(v['page']==n and flat(q) in flat(v['quote']) and (not rec.get('locator') or v['locator']==rec['locator']) for v in cites.get(path,[]))
        present=flat(line) in flat(data[field])
        rendered=None if field=='notes' else flat(line) in flat(data['pdf'])
        row.update(cited=anchored,pptx_match=present,pdf_match=rendered)
        if not anchored:warnings.append(f'page {n}: missing required quotation from {path}: {q[:120]}')
        if not present or rendered is False:warnings.append(f'page {n}: required {field} statement not confirmed in output: {line[:120]}')
        if flat(q)!=flat(line):row['semantic_review']='Verify the paraphrase against the full source.'
    return dict(warnings=list(dict.fromkeys(warnings)),required_citations=rules['cite'],matched=cites,statements=rows)
