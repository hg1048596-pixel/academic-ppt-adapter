#!/usr/bin/env python3
"""Case adapter for editable research presentations. No network or model calls."""
import argparse, copy, hashlib, json, os, platform, re, shutil, sys, time, traceback
from pathlib import Path
from datetime import datetime, timezone
sys.dont_write_bytecode=True
VERSION='1.0.0'
HERE=Path(__file__).resolve().parent

def read(p):
    return json.loads(Path(p).read_text(encoding='utf-8-sig'))

def save(p, obj):
    p=Path(p)
    p.parent.mkdir(parents=True, exist_ok=True)
    tmp=p.with_suffix(p.suffix+'.tmp')
    tmp.write_text(json.dumps(obj,ensure_ascii=False,indent=2,default=str,allow_nan=False)+'\n',encoding='utf-8')
    os.replace(tmp,p)

def sha(p):
    h=hashlib.sha256()
    with open(p,'rb') as f:
        for chunk in iter(lambda:f.read(1048576),b''): h.update(chunk)
    return h.hexdigest()

def record(p):
    p=Path(p)
    return dict(path=str(p),sha256=sha(p),bytes=p.stat().st_size) if p.is_file() else dict(path=str(p),missing=True)

def contract_keys(c):
    """Discover top-level names, never infer the substance of an answer."""
    if isinstance(c,str):return [c] if re.fullmatch(r'[a-zA-Z_]\w*',c) else []
    if isinstance(c,list):
        return [s for x in c for s in ([x.get('name') or x.get('field') or x.get('key')] if isinstance(x,dict) else contract_keys(x)) if s]
    if not isinstance(c,dict):return []
    names=[]
    if isinstance(c.get('properties'),dict): names.extend(c['properties'])
    for k in ('required','required_fields','fields','output_fields','result_fields','result.json','json_schema','schema'):
        if k in c: names.extend(contract_keys(c[k]))
    if names:return list(dict.fromkeys(names))
    return [k for k in c if k not in {'$schema','additionalProperties','properties','required','type','description','format','example'}]

def locate(name,*roots):
    q=Path(name)
    if q.is_absolute():return q.resolve()
    opts=[(r/q).resolve() for r in roots if r is not None]
    return next((p for p in opts if p.is_file()),opts[0])

def compact(idx):
    return [dict(path=f.get('path'),sha256=f.get('sha256'),units=len(f.get('units',[])),
                 first=[u.get('locator') for u in f.get('units',[])[:3]],warnings=f.get('warnings',[])) for f in idx['files']]

def scan(a,case,work):
    import evidence
    src=Path(a.case).resolve().parent
    paths=[p.resolve() for p in sorted(src.rglob('*')) if p.is_file() and not p.is_symlink() and not (work in p.parents or Path(a.out).resolve() in p.parents)]
    files=[record(p) for p in paths]
    templates={}
    for p in paths:
        if p.suffix.lower() not in ('.pptx','.potx'):continue
        try:
            import deck
            templates[str(p)]=deck.inspect_template(str(p))
        except Exception as ex:templates[str(p)]={'error':str(ex)}
    save(work/'layouts.json',templates)
    idx=evidence.index_files([str(p) for p in paths if p.suffix.lower() in {'.pdf','.pptx','.md','.txt','.csv','.tsv','.docx','.xlsx','.json'} and p!=Path(a.case).resolve()],str(work))
    save(work/'sources.json',idx)
    obj=dict(case_id=case.get('case_id'),files=files,output_contract=case.get('output_contract'),field_hints=contract_keys(case.get('output_contract')),
             sources=compact(idx),warnings=idx.get('warnings',[]),templates=list(templates))
    save(work/'inventory.json',obj)
    print(json.dumps(dict(work=str(work),case_id=obj['case_id'],files=len(files),fields=obj['field_hints'],templates={k:len(v.get('layouts',[])) for k,v in templates.items()},sources=obj['sources'],warnings=obj['warnings']),ensure_ascii=False,indent=2))

def refs(value,bindings):
    if isinstance(value,str) and value.startswith('$') and value[1:] in bindings:return bindings[value[1:]]
    if isinstance(value,list):return [refs(x,bindings) for x in value]
    if isinstance(value,dict):return {k:refs(x,bindings) for k,x in value.items()}
    return value

def validate_type(value,schema,loc,problems):
    if not isinstance(schema,dict):return
    kinds={'string':str,'object':dict,'array':list,'number':(float,int),'integer':int,'boolean':bool,'null':type(None)}
    kind=schema.get('type')
    if isinstance(kind,str) and kind in kinds and (not isinstance(value,kinds[kind]) or (kind in ('number','integer') and type(value)==bool)):
        problems.append(f'{loc}: expected {kind}');return
    if 'enum' in schema and value not in schema['enum']: problems.append(f'{loc}: not in enum')
    if isinstance(value,dict):
        for k in schema.get('required',[]):
            if isinstance(k,str) and k not in value:problems.append(f'{loc}.{k}: omitted')
        props=schema.get('properties',{})
        for k,v in value.items():
            if k not in props and schema.get('additionalProperties') is False:problems.append(f'{loc}.{k}: unexpected')
            validate_type(v,props.get(k,{}),loc+'.'+k,problems)
    if isinstance(value,list):
        if len(value)<schema.get('minItems',0) or len(value)>schema.get('maxItems',float('inf')):problems.append(loc+': array length')
        for i,v in enumerate(value):validate_type(v,schema.get('items',{}),f'{loc}[{i}]',problems)

def assemble(a,case,plan,work,out,start):
    import evidence
    src=Path(a.case).resolve().parent
    base=Path(a.plan).resolve().parent
    resolve=lambda x:locate(x,base,src,work)
    contract=case.get('output_contract',{})
    cid=case.get('case_id',case.get('id'))
    if cid is None:raise ValueError('case_id missing, check original case')
    alerts=[]
    manuscript=copy.deepcopy(plan['slides'])
    if not manuscript:raise ValueError('empty slides')
    template=resolve(plan['template'])
    sources=[resolve(s) for s in plan.get('sources',[])]
    initial=resolve(plan['start']) if plan.get('start') else None
    if initial and initial not in sources:sources.append(initial)
    inputs=[Path(a.case).resolve(),template]+sources
    if (src/'task.md').is_file():inputs.append(src/'task.md')
    spec=plan.get('constraints',{})
    if spec.get('count') and len(manuscript)!=int(spec['count']):alerts.append('slide count differs from constraints.count')
    if not plan.get('summary'):alerts.append('summary missing')
    if not spec.get('audience'):alerts.append('audience unspecified')
    total=sum(s.get('seconds',0) for s in manuscript)
    if spec.get('seconds') and (total>float(spec['seconds']) or not all(s.get('seconds') for s in manuscript)):
        alerts.append(f'check per-page times: planned {total}s, budget {spec["seconds"]}s')
    if not template.is_file():
        save(out/'evidence.json',[dict(page=i,**{k:v for k,v in s.items() if k!='page'}) for i,s in enumerate(manuscript,1)])
        save(out/'run.json',dict(case_id=cid,version=VERSION,status='failed',inputs=[record(p) for p in inputs],warnings=['missing template']))
        raise FileNotFoundError(f'target template: {template}')
    if not sources:alerts.append('no scientific sources selected')
    for x in sources:
        if not x.is_file():alerts.append(f'missing input: {x}')
    idx=evidence.index_files([str(p) for p in sources if p.is_file()],str(work))
    if (work/'inventory.json').is_file():
        inv=read(work/'inventory.json')
        if inv.get('case_id')==cid:
            snap={f['path']:f['sha256'] for f in inv.get('files',[]) if f.get('sha256')}
            for p in inputs:
                if str(p) in snap and (not p.is_file() or sha(p)!=snap[str(p)]):alerts.append('changed since scan: '+str(p))
    save(work/'selected.json',idx)
    alerts+=idx.get('warnings',[])
    pages=[]
    placed=set()
    for i,s in enumerate(manuscript,1):
        warnings=[]
        if not s.get('title'):raise ValueError(f'page {i}: supply a title')
        if isinstance(s.get('body'),str):s['body']=[s['body']]
        if 'table' in s:
            if not s['table'] or len(set(len(r) for r in s['table']))!=1:raise ValueError(f'page {i}: empty/ragged table')
            s['table']=[[str(v) for v in row] for row in s['table']]
        if not s.get('notes'):warnings.append('speaker notes missing')
        if not s.get('source'):warnings.append('visible source missing')
        if not s.get('evidence'):warnings.append('evidence missing')
        if initial and not s.get('from_pages') and not s.get('change'):warnings.append('new page: explain change or link from_pages')
        if not s.get('uncertainty'):warnings.append('uncertainty unspecified')
        old=s.get('from_pages',[])
        placed.update(old)
        page=copy.deepcopy(s)
        page.update(page=i,warnings=warnings)
        if len([k for k in ['figure','figures','table','chart','chart_from'] if s.get(k)])>1:raise ValueError(f'page {i}: combine exhibits manually or choose one native exhibit')
        figures=([s['figure']] if s.get('figure') else s.get('figures') or [])
        if figures:
            page['image_inputs']=[]
            available=[]
            for figure in figures:
                path=resolve(figure['path'])
                figure['path']=str(path)
                inputs.append(path)
                entry=record(path)
                page['image_inputs'].append(entry)
                meta=path.with_suffix(path.suffix+'.json')
                if meta.is_file():
                    entry['crop']=read(meta)
                    inputs.append(meta)
                if path.is_file():
                    available.append(figure)
                else:warnings.append('figure unavailable: '+str(path))
            s.pop('figure',None)
            s.pop('figures',None)
            if len(available)==1:s['figure']=available[0]
            elif available:s['figures']=available
            else:s['kind']='content'
        if s.get('chart_from'):
            chart=s['chart_from']
            path=resolve(chart.get('file',str(initial)))
            chart['file']=str(path)
            inputs.append(path)
            if path not in sources:warnings.append('chart donor absent from sources')
        if s.get('chart'):
            data=s['chart']
            page['chart_data']=data
            s['chart_from']={'caption':data.get('caption','')}
            s['kind']='figure'
        if s.get('chart_from'):s['kind']='figure'
        pages.append(page)
    if initial:
        f=next((f for f in idx['files'] if Path(f['path']).resolve()==initial),{})
        nums=set(range(1,len(f.get('units',[]))+1))
        omitted={int(n) for n,why in plan.get('omit',{}).items() if why}
        if nums-placed-omitted:alerts.append('unaccounted source slides: '+str(sorted(nums-placed-omitted)))
        if (placed|omitted)-nums:alerts.append('unknown source slides: '+str(sorted((placed|omitted)-nums)))
        if placed&omitted:alerts.append('source slides both omitted and used: '+str(sorted(placed&omitted)))
    def checkpoint(state):
        save(out/'evidence.json',pages)
        save(out/'run.json',dict(case_id=cid,version=VERSION,status=state,inputs=[record(p) for p in dict.fromkeys(inputs)],constraints=spec,
             seconds_planned=total,changes=plan.get('changes',[]),omitted=plan.get('omit',{}),warnings=alerts,elapsed_s=round(time.monotonic()-start,3)))
    checkpoint('checking')
    verified=evidence.verify(idx,manuscript)
    save(out/'verification.json',verified)
    alerts+=verified.get('warnings',[])
    def merge(key,rows):
        for j,r in enumerate(rows):
            n=int(r.get('page',j+1))
            if 1<=n<=len(pages):
                pages[n-1][key]=r
                pages[n-1]['warnings'].extend(r.get('warnings',[]))
    merge('verification',verified.get('pages',[]))
    checkpoint('building')
    import deck
    name=plan.get('deck','presentation.pptx')
    if Path(name).name!=name or not name.lower().endswith('.pptx'):raise ValueError('deck must be a simple .pptx name')
    dest=out/name
    if dest.resolve() in inputs:raise ValueError('would overwrite an input')
    info=deck.inspect_template(str(template))
    save(out/'template.json',info)
    valid={str(v['id']) for v in info['layouts']}
    for i,s in enumerate(manuscript):
        if 'layout' in s and str(s['layout']) not in valid:
            pages[i]['warnings'].append(f'layout {s["layout"]} absent, auto-selecting')
            del s['layout']
    draft=work/'built.pptx'
    report=deck.build(str(template),manuscript,str(draft),style=plan.get('style',{}))
    merge('placement',report)
    if len(report)!=len(pages):alerts.append('incomplete placement report')
    if any(s.get('chart_from') for s in manuscript):
        import charts
        merge('chart_check',charts.install(draft,manuscript))
    tmp=out/(name+'.tmp')
    tmp.write_bytes(draft.read_bytes())
    tmp.replace(dest)
    checkpoint('rendering')
    try:
        import proof
        check=proof.run(dest,template,manuscript,out,work)
    except Exception as e:
        check=dict(status='failed',pages=[],pdf=None,previews=[],warnings=[f'render failed: {e}'])
        traceback.print_exc()
    save(out/'proof.json',check)
    merge('render',check.get('pages',[]))
    alerts+=check.get('warnings',[])
    if check.get('status')!='ok':alerts.append('render/structure check: '+str(check.get('status')))
    if len(check.get('previews',[]))!=len(pages) or not check.get('pdf'):alerts.append('incomplete PDF or previews')
    for page in pages:page['warnings']=list(dict.fromkeys(str(w) for w in page['warnings']))
    checkpoint('finishing')
    versions={p.name:sha(p) for p in sorted(HERE.glob('*.py'))}
    info=dict(version=VERSION,utc=datetime.now(timezone.utc).isoformat(),python=platform.python_version(),system=platform.system(),code_sha256=versions,
              inputs=[record(p) for p in dict.fromkeys(inputs)],case_id=cid,plan_sha256=sha(a.plan),constraints=spec,seconds_planned=total,changes=plan.get('changes',[]),
              omitted=plan.get('omit',{}),source_index=compact(idx),review=plan.get('review',{}),source_policy=plan.get('source_policy','see evidence.json'),
              script='brief.py run PLAN --case CASE --work WORK --out OUTPUT',style=plan.get('style',{}))
    replay=copy.deepcopy(plan)
    replay.update(template=str(template),sources=[str(p) for p in sources])
    if initial:replay['start']=str(initial)
    for row in replay['slides']:
        for obj in ([row['figure']] if row.get('figure') else row.get('figures',[])):
            obj['path']=str(resolve(obj['path']))
        if row.get('chart_from',{}).get('file'):
            row['chart_from']['file']=str(resolve(row['chart_from']['file']))
    save(out/'plan.json',replay)
    artifacts=dict(pptx=name,pdf=check.get('pdf'),previews=check.get('previews',[]),evidence='evidence.json',proof='proof.json',verification='verification.json',
                   template='template.json',run='run.json',plan='plan.json')
    info['artifact_sha256']={f:sha(out/f) for f in [name,artifacts['pdf'],*artifacts['previews'],'template.json','verification.json','evidence.json','proof.json','plan.json'] if f and (out/f).is_file()}
    values=dict(case_id=cid,summary=plan.get('summary',''),slides=pages,pages=pages,artifacts=artifacts,pptx=name,pdf=artifacts['pdf'],previews=artifacts['previews'],
                sources=compact(idx),uncertainty=plan.get('uncertainty',[]),changes=plan.get('changes',[]),constraints=spec,warnings=alerts,notes=[s.get('notes','') for s in pages],
                evidence=[dict(page=p['page'],title=p['title'],evidence=p.get('evidence',[]),uncertainty=p.get('uncertainty'),source=p.get('source')) for p in pages])
    values.update(main_result=values['summary'],evidence_map=values['evidence'],page_evidence=values['evidence'],slide_plan=pages,speaker_notes=values['notes'],render_log=check,change_log=values['changes'])
    required=contract_keys(contract)
    strict=isinstance(contract,dict) and contract.get('additionalProperties') is False
    def form(state):
        values['status']=state
        result={} if strict else {k:values[k] for k in ('case_id','status','summary','artifacts','sources','uncertainty','changes','warnings','evidence')}
        optional=set(contract.get('properties',{})) - set(contract.get('required',[])) if isinstance(contract,dict) and 'properties' in contract else set()
        for k in required:
            if k not in optional or k in values:result[k]=values.get(k)
        result.update(refs(plan.get('result',{}),values))
        result['case_id']=cid
        if 'status' in result:result['status']=state
        return result
    preview=form('partial' if alerts or any(p['warnings'] for p in pages) else 'ok')
    for k in required:
        if isinstance(contract,dict) and k in contract.get('properties',{}) and k not in contract.get('required',[]):continue
        if preview.get(k) is None:alerts.append('unresolved contract field: '+str(k))
    validate_type(preview,contract,'result',alerts)
    flagged=[p['page'] for p in pages if p['warnings']]
    if flagged:alerts.append('review pages: '+', '.join(map(str,flagged)))
    state='partial' if alerts else 'ok'
    info.update(status=state,warnings=alerts,elapsed_s=round(time.monotonic()-start,3),review_pages=flagged)
    save(out/'result.json',form(state))
    info['artifact_sha256']['result.json']=sha(out/'result.json')
    save(out/'run.json',info)
    print(json.dumps(dict(status=state,case_id=cid,out=str(out),pages=len(pages),seconds=info['elapsed_s'],warnings=alerts,
                          by_page={s['page']:s['warnings'] for s in pages if s['warnings']}),ensure_ascii=False,indent=2))
    return 0 if state=='ok' else 2

def main():
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument('action',choices=['scan','run'])
    cli.add_argument('plan',nargs='?')
    cli.add_argument('--case',default='/input/case.json')
    cli.add_argument('--work',default='/app/work')
    cli.add_argument('--out',default='/app/output')
    a=cli.parse_args()
    if a.action=='run' and not a.plan:cli.error('run needs a plan')
    work,out=Path(a.work).resolve(),Path(a.out).resolve()
    if work==out or out in work.parents:cli.error('Separate work and final output directories')
    work.mkdir(parents=True,exist_ok=True)
    start=time.monotonic()
    if a.action=='scan':
        scan(a,read(a.case),work)
        return 0
    out.mkdir(parents=True,exist_ok=True)
    case={}
    result=out/'result.json'
    if (out/'run.json').is_file() and result.is_file():
        previous=read(out/'run.json')
        archive=work/'history'/str(time.time_ns())
        archive.mkdir(parents=True)
        # Move only known artifacts of a preceding run. Keep unrelated files in place.
        names=set(previous.get('artifact_sha256',{}))|{'run.json','result.json','proof.json','plan.json','verification.json','evidence.json','template.json'}
        for name in sorted(names):
            old=out/name
            if old.is_file() and not old.is_symlink() and out in old.resolve().parents and old.resolve()!=Path(a.plan).resolve():
                new=archive/old.resolve().relative_to(out)
                new.parent.mkdir(exist_ok=True,parents=True)
                shutil.move(str(old),str(new))
    try:
        case=read(a.case)
        skeleton={k:None for k in contract_keys(case.get('output_contract'))}
        skeleton.update(case_id=case.get('case_id',case.get('id')),status='partial',warnings=['in progress; check run.json before using artifacts'])
        save(result,skeleton)
        return assemble(a,case,read(a.plan),work,out,start)
    except Exception as err:
        traceback.print_exc()
        failure={k:None for k in contract_keys(case.get('output_contract'))}
        failure.update(case_id=case.get('case_id',case.get('id')),status='failed',warnings=[type(err).__name__+': '+str(err)])
        save(result,failure)
        return 1
if __name__=='__main__':
    sys.exit(main())
