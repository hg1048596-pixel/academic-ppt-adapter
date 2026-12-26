#!/usr/bin/env python3
"""Case adapter for editable research presentations. No network or model calls."""
import argparse, copy, hashlib, json, os, platform, re, shutil, sys, time, traceback
from pathlib import Path
from datetime import datetime, timezone
sys.dont_write_bytecode=True
import case_rules, result_schema, delivery
from result_schema import contract_keys, validate_type
VERSION='3.0.0'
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
    obj['requirements']=case_rules.extract(case,a.case,case_rules.read_task(a.case))
    obj['schema']=result_schema.normalize(case.get('output_contract',{}))
    import coverage_map
    obj['source_duties']=coverage_map.obligations(case,case_rules.read_task(a.case),obj['requirements'],idx)
    save(work/'inventory.json',obj)
    print(json.dumps(dict(work=str(work),case_id=obj['case_id'],files=len(files),fields=obj['field_hints'],templates={k:len(v.get('layouts',[])) for k,v in templates.items()},sources=obj['sources'],warnings=obj['warnings']),ensure_ascii=False,indent=2))

def refs(value,bindings):
    if isinstance(value,str) and value.startswith('$') and value[1:] in bindings:return bindings[value[1:]]
    if isinstance(value,list):return [refs(x,bindings) for x in value]
    if isinstance(value,dict):return {k:refs(x,bindings) for k,x in value.items()}
    return value

def overlay(style,patch):
    merged=copy.deepcopy(style or {})
    for k,v in patch.items():
        merged[k]=overlay(merged.get(k),v) if isinstance(v,dict) else v
    return merged

def compile_deck(template,ms,style,dest,stage,work,checkpoint=None,edit=False):
    import deck, charts, proof
    if edit:
        import native_edit
        reports=native_edit.build(template,ms,dest,style)
        native=[]
    else:
        reports=deck.build(str(template),ms,str(dest),style=style)
        native=charts.install(dest,ms) if any(s.get('chart_from') for s in ms) else []
    if checkpoint:checkpoint()
    try:
        check=proof.run(dest,template,ms,stage,work,style=style)
    except Exception as ex:
        check=dict(status='failed',pages=[],pdf=None,previews=[],warnings=['render failed: '+str(ex)])
    return reports,native,check

def assemble(a,case,plan,work,out,start):
    import evidence
    src=Path(a.case).resolve().parent
    base=Path(a.plan).resolve().parent
    resolve=lambda x:locate(x,base,src,work)
    raw_contract=case.get('output_contract',{})
    contract=result_schema.normalize(raw_contract)
    task_text=case_rules.read_task(a.case)
    facts=case_rules.extract(case,a.case,task_text)
    cid=case.get('case_id',case.get('id'))
    if cid is None:raise ValueError('case_id missing, check original case')
    alerts=list(facts['conflicts'])
    manuscript=plan['slides']
    if not manuscript:raise ValueError('empty slides')
    template=resolve(plan['template'])
    sources=[resolve(s) for s in plan.get('sources',[])]
    initial=resolve(plan['start']) if plan.get('start') else None
    if initial and initial not in sources:sources.append(initial)
    inputs=[Path(a.case).resolve(),template]+sources
    if (src/'task.md').is_file():inputs.append(src/'task.md')
    spec=plan.get('constraints',{})
    # Never allow a plan's local style to lower a hard threshold from the case.
    style=copy.deepcopy(plan.get('style',{}))
    minimum=facts['expected'].get('min_body_pt',0)
    if minimum:
        style['min_body_pt']=max(minimum,style.get('min_body_pt',0))
        for slide in manuscript:
            local=slide.get('style',{})
            if 'min_body_pt' in local:local['min_body_pt']=max(minimum,local['min_body_pt'])
    obligations=case_rules.compare(facts,plan,len(manuscript),template=template,initial=initial,sources=sources)
    save(out/'requirements.json',obligations)
    alerts.extend(obligations['warnings'])
    if spec.get('count') and len(manuscript)!=int(spec['count']):alerts.append('slide count differs from constraints.count')
    if not plan.get('summary'):alerts.append('summary missing')
    if not spec.get('audience') and not facts['expected'].get('audience'):alerts.append('audience unspecified')
    total=sum(s.get('seconds',0) for s in manuscript)
    if spec.get('seconds') and (total>float(spec['seconds']) or not all(s.get('seconds') for s in manuscript)):
        alerts.append(f'check per-page times: planned {total}s, budget {spec["seconds"]}s')
    if not template.is_file():
        save(out/'evidence.json',[dict(page=i,**{k:v for k,v in s.items() if k!='page'}) for i,s in enumerate(manuscript,1)])
        save(out/'run.json',dict(case_id=cid,version=VERSION,status='failed',inputs=[record(p) for p in inputs],warnings=['missing template']))
        raise FileNotFoundError(f'target template: {template}')
    if any(Path(a.out).resolve() in x.parents for x in inputs):raise ValueError('Keep template, original and sources outside output')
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
    import science_guard, coverage_map, branding, typography
    duties=coverage_map.requirements(case,task_text,facts,idx,plan)
    edit=plan.get('mode')=='native'
    if edit and initial!=template:raise ValueError('native editing requires the starting deck as template')
    repairs=[] if edit else coverage_map.prepare(plan,duties,idx)
    import reconcile
    repairs.extend(reconcile.prepare(plan,idx,case_rules.text_of(case,task_text)))
    if plan.get('mode')!='native' and plan.get('auto_science') is not False:
        repairs.extend(science_guard.prepare(plan,idx,resolve))
    manuscript=copy.deepcopy(plan['slides'])
    typography.apply(case,task_text,style,manuscript)
    if repairs:
        for item in repairs:
            plan.setdefault('changes',[]).append('Source reconciliation: '+json.dumps(item,ensure_ascii=False,default=str))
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
        if not edit and not s.get('source'):warnings.append('visible source missing')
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
    def merge(key,rows):
        for j,r in enumerate(rows):
            n=int(r.get('page',j+1))
            if 1<=n<=len(pages):
                pages[n-1][key]=r
                pages[n-1]['warnings'].extend(r.get('warnings',[]))
    checkpoint('building')
    import deck
    name=plan.get('deck','presentation.pptx')
    if Path(name).name!=name or not name.lower().endswith('.pptx'):raise ValueError('deck must be a simple .pptx name')
    dest=out/name
    if (Path(a.out)/name).resolve() in inputs or dest.resolve() in inputs:raise ValueError('would overwrite an input')
    info=deck.inspect_template(str(template))
    save(out/'template.json',info)
    valid={str(v['id']) for v in info['layouts']}
    for i,s in enumerate(manuscript):
        if 'layout' in s and str(s['layout']) not in valid:
            pages[i]['warnings'].append(f'layout {s["layout"]} absent, auto-selecting')
            del s['layout']
    import objects
    checkpoint('rendering')
    def first_draft():
        # Expose the first editable file while Office is running, never replace a previous version.
        if not getattr(a,'first_delivery',False):return
        draft=work/'drafts'/out.name
        draft.mkdir(parents=True,exist_ok=False)
        for item in (name,'evidence.json','requirements.json','template.json'):
            shutil.copyfile(out/item,draft/item)
        msg='Draft only: awaiting source, object, schema and rendering checks. Do not use as verified.'
        details=read(out/'run.json')
        details['warnings']=[msg]+alerts
        partial=result_schema.project(dict(case_id=cid,status=result_schema.enum_status(contract,'partial',plan.get('status_map')),
            summary=plan.get('summary',''),artifacts=dict(pptx=name,evidence='evidence.json'),warnings=[msg]+alerts),contract)
        partial['case_id']=cid
        save(draft/'result.json',partial)
        details['artifact_sha256']={p.name:sha(p) for p in draft.iterdir() if p.is_file()}
        save(draft/'run.json',details)
        delivery.promote(draft,Path(a.out).resolve(),work/'history'/('draft-'+out.name))
    report,native,check=compile_deck(template,manuscript,style,dest,out,work,first_draft,edit=edit)
    corrections=[]
    for r in check.get('pages',[]):
        if edit or not r.get('retry_style'):continue
        slide=manuscript[int(r['page'])-1]
        before=slide.get('style',{})
        slide['style']=overlay(before,r['retry_style'])
        corrections.append(dict(page=r['page'],before_style=before,after_style=slide['style'],
                                before_render=r,before_placement=report[int(r['page'])-1]))
    if corrections:
        again=out.parent/(out.name+'-repair')
        again.mkdir(exist_ok=True)
        try:
            fixed,charts2,second=compile_deck(template,manuscript,style,again/name,again,work)
            def severity(log):
                return (int(not log.get('pdf')),max(0,len(manuscript)-len(log.get('previews',[]))),
                        len(log.get('warnings',[]))+sum(len(s.get('warnings',[])) for s in log.get('pages',[])))
            accepted=severity(second)<severity(check) or second.get('status')=='ok'
            if accepted:
                for rel in [name,second.get('pdf'),*second.get('previews',[])]:
                    if rel:
                        (out/rel).parent.mkdir(parents=True,exist_ok=True)
                        shutil.copyfile(again/rel,out/rel)
                report,native,check=fixed,charts2,second
            for r in corrections:
                r['accepted']=accepted
                if not accepted:manuscript[r['page']-1]['style']=r['before_style']
                r['after_render']=next((p for p in second.get('pages',[]) if p['page']==r['page']),None)
        except Exception as ex:
            alerts.append('render retry failed: '+str(ex))
            for r in corrections:
                r['accepted']=False
                manuscript[r['page']-1]['style']=r['before_style']
    check['retries']=corrections
    merge('placement',report)
    if len(report)!=len(pages):alerts.append('incomplete placement report')
    merge('chart_check',native)
    objects_report=objects.audit(initial,dest,manuscript,case,task_text)
    bound=objects.evidence_slides(manuscript,objects_report)
    verified=evidence.verify(idx,bound)
    checked=coverage_map.audit(duties,idx,verified,dest,out/check['pdf'] if check.get('pdf') else None)
    scientific=science_guard.audit(bound,idx,dest)
    if edit:
        import native_edit
        brands=native_edit.audit(template,dest,manuscript,style)
    else:brands=branding.audit(template,dest,manuscript,style)
    for group in (checked,scientific,brands):
        verified['warnings'].extend(group.get('warnings',[]))
    verified.update(source_coverage=checked,scientific=scientific,branding=brands,source_repairs=repairs)
    if edit:verified['native_edit']=verified.pop('branding')
    save(out/'verification.json',verified)
    alerts+=verified.get('warnings',[])
    merge('verification',verified.get('pages',[]))
    save(out/'objects.json',objects_report)
    merge('objects',objects_report['pages'])
    alerts.extend(objects_report.get('warnings',[]))
    obligations=case_rules.compare(facts,plan,check.get('slide_count'),template=template,initial=initial,sources=sources)
    obligations['source_duties']=duties
    save(out/'requirements.json',obligations)
    alerts.extend(obligations['warnings'])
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
              script='brief.py run PLAN --case CASE --work WORK --out OUTPUT',source_repairs=repairs,style=style,repair_pages=[v['page'] for v in corrections if v.get('accepted')])
    replay=copy.deepcopy(plan)
    replay.update(template=str(template),sources=[str(p) for p in sources])
    if initial:replay['start']=str(initial)
    for row in replay['slides']:
        if row.get('chart_from') and not row['chart_from'].get('file') and initial:row['chart_from']['file']=str(initial)
        for obj in ([row['figure']] if row.get('figure') else row.get('figures',[])):
            obj['path']=str(resolve(obj['path']))
        if row.get('chart_from',{}).get('file'):
            row['chart_from']['file']=str(resolve(row['chart_from']['file']))
    save(out/'plan.json',replay)
    artifacts=dict(pptx=name,pdf=check.get('pdf'),previews=check.get('previews',[]),evidence='evidence.json',proof='proof.json',verification='verification.json',
                   template='template.json',run='run.json',plan='plan.json',objects='objects.json',requirements='requirements.json')
    info['artifact_sha256']={f:sha(out/f) for f in [name,artifacts['pdf'],*artifacts['previews'],'template.json','verification.json','evidence.json','proof.json','plan.json','objects.json','requirements.json'] if f and (out/f).is_file()}
    values=dict(case_id=cid,summary=plan.get('summary',''),slides=pages,pages=pages,artifacts=artifacts,pptx=name,pdf=artifacts['pdf'],previews=artifacts['previews'],
                sources=compact(idx),uncertainty=plan.get('uncertainty',[]),changes=plan.get('changes',[]),constraints=spec,warnings=alerts,notes=[s.get('notes','') for s in pages],
                evidence=[dict(page=p['page'],title=p['title'],evidence=p.get('evidence',[]),uncertainty=p.get('uncertainty'),source=p.get('source')) for p in pages])
    values.update(main_result=values['summary'],evidence_map=values['evidence'],page_evidence=values['evidence'],slide_plan=pages,speaker_notes=values['notes'],render_log=check,change_log=values['changes'])
    required=contract_keys(raw_contract)
    strict=isinstance(contract,dict) and contract.get('additionalProperties') is False
    def form(state):
        values['status']=result_schema.enum_status(contract,state,plan.get('status_map'))
        result={} if strict else {k:values[k] for k in ('case_id','status','summary','artifacts','sources','uncertainty','changes','warnings','evidence')}
        optional=set(contract.get('properties',{})) - set(contract.get('required',[])) if isinstance(contract,dict) and 'properties' in contract else set()
        for k in required:
            if k not in optional or k in values:result[k]=values.get(k)
        result.update(refs(plan.get('result',{}),values))
        result['case_id']=cid
        if 'status' in result:result['status']=values['status']
        result=result_schema.project(result,contract)
        result['case_id']=cid
        return result
    flagged=[p['page'] for p in pages if p['warnings']]
    if flagged:alerts.append('review pages: '+', '.join(map(str,flagged)))
    alerts[:]=list(dict.fromkeys(alerts))
    state='partial' if alerts else 'ok'
    for _ in range(2):
        save(out/'result.json',form(state))
        final=read(out/'result.json')
        errors=[]
        validate_type(final,contract,'result',errors)
        for key in contract.get('required',[]):
            if final.get(key) is None:errors.append('unresolved contract field: '+str(key))
        for error in errors:
            if error not in alerts:alerts.append(error)
        if state=='partial' or not errors:break
        state='partial'
    info.update(status=state,warnings=alerts,elapsed_s=round(time.monotonic()-start,3),review_pages=flagged)
    info['artifact_sha256']['result.json']=sha(out/'result.json')
    save(out/'run.json',info)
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
    if work in out.parents:cli.error('Do not place final output inside working directory')
    if any(out in Path(x).resolve().parents for x in (a.case,a.plan)):
        cli.error('Keep the source case and original authoring plan outside the publication directory')
    case=read(a.case)
    with delivery.exclusive(out):
        return delivery.dispatch(a,case,work,out,assemble,read,save)
if __name__=='__main__':
    sys.exit(main())
