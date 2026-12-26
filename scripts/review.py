#!/usr/bin/env python3
"""Read-only final check. Independently reopen the final package and compare to recorded evidence."""
from pathlib import Path
from zipfile import ZipFile
import argparse, json, sys
sys.dont_write_bytecode=True
from brief import sha, read, validate_type
import proof, case_rules, result_schema, objects, tempfile
import evidence as source_api

def audit(folder, original_case=None):
    base=Path(folder).resolve()
    issues=[]
    run=read(base/'run.json')
    final=read(base/'result.json')
    plan=read(base/'plan.json')
    log=read(base/'proof.json')
    evidence=read(base/'evidence.json')
    path=base/plan.get('deck','presentation.pptx')
    if final.get('case_id')!=run['case_id']:issues.append('case_id changed')
    if run.get('status')!='ok':issues.append('inspect run.json: '+str(run.get('status')))
    for f,h in run['artifact_sha256'].items():
        p=(base/f).resolve()
        if base not in p.parents or not p.is_file() or sha(p)!=h:issues.append('changed or missing artifact: '+f)
    for f,h in run['code_sha256'].items():
        p=Path(__file__).resolve().parent/f
        if not p.is_file() or sha(p)!=h:issues.append('script version differs: '+f)
    for rec in run['inputs']:
        p=Path(rec['path'])
        if not p.is_file() or sha(p)!=rec.get('sha256'):issues.append('changed or absent input: '+str(p))
    casefile=Path(original_case or run['inputs'][0]['path']).resolve()
    if not casefile.is_file():raise ValueError('original case unavailable')
    if casefile!=Path(run['inputs'][0]['path']).resolve():issues.append('case path differs from manifest')
    case=read(casefile)
    if case.get('case_id',case.get('id'))!=run.get('case_id'):issues.append('case identifier differs from input')
    task=case_rules.read_task(casefile)
    raw=case.get('output_contract',{})
    contract=result_schema.normalize(raw)
    for k in contract.get('required',[]):
        if final.get(k) is None:issues.append('missing or null result field: '+str(k))
    validate_type(final,contract,'result',issues)
    if 'status' in final and run.get('status') in ('ok','partial','failed'):
        if final['status']!=result_schema.enum_status(contract,run['status'],plan.get('status_map')):
            issues.append('published status disagrees with run')
    if 'result.json' not in run['artifact_sha256']:issues.append('unsealed result.json')
    assets=final.get('artifacts',{})
    if isinstance(assets,dict):
        for k,f in [('pptx',path.name),('pdf',log.get('pdf')),('previews',log.get('previews'))]:
            if k in assets and assets[k]!=f and (k!='previews' and assets[k]!=str(base/str(f)) or k=='previews'):
                issues.append('result artifact differs: '+k)
    for key in ('slides','slide_plan','pages','evidence','evidence_map','page_evidence'):
        rows=final.get(key)
        if not isinstance(rows,list) or not all(isinstance(r,dict) and 'page' in r for r in rows):continue
        for row in rows:
            n=row['page']
            if not isinstance(n,int) or not 1<=n<=len(evidence):
                issues.append(f'{key} unexpected page: {n}');continue
            schema=contract.get('properties',{}).get(key,{})
            ref=result_schema.project(evidence[n-1],schema.get('items',{}) if isinstance(schema,dict) else {})
            for field in ('title','body','notes','table','chart','source','evidence','uncertainty'):
                if field in row and field in ref and row[field]!=ref[field]:issues.append(f'{key} page {n}: changed {field}')
    if log.get('pptx_sha256')!=sha(path):issues.append('preview not tied to this deck')
    if not log.get('pdf') or not (base/log['pdf']).is_file() or sha(base/log['pdf'])!=log.get('pdf_sha256'):
        issues.append('missing or stale PDF')
    previews=sorted(str(p.relative_to(base)) for p in (base/'previews').glob('page-*.png'))
    if sorted(log.get('previews',[]))!=previews:issues.append('missing or stale PNGs')
    n=len(plan['slides'])
    if any(k!=n for k in (len(evidence),len(log['pages']),log.get('pdf_pages'),len(previews))):
        issues.append('logical page count mismatch')
    with ZipFile(path) as z:
        if z.testzip():issues.append('corrupt PPTX member')
    template=Path(plan['template'])
    def collect(report):
        issues.extend(report.get('warnings',[]))
        for i,row in enumerate(report.get('pages',[]),1):
            issues.extend('page %s: %s'%(row.get('page',i),w) for w in row.get('warnings',[]))
    facts=case_rules.extract(case,casefile,task)
    style=dict(plan.get('style',{}))
    if facts['expected'].get('min_body_pt'):
        style['min_body_pt']=max(style.get('min_body_pt',0),facts['expected']['min_body_pt'])
    import copy
    slides=copy.deepcopy(plan['slides'])
    for row in slides:
        if isinstance(row.get('body'),str):row['body']=[row['body']]
        if 'min_body_pt' in row.get('style',{}):
            row['style']['min_body_pt']=max(row['style']['min_body_pt'],facts['expected'].get('min_body_pt',0))
    import typography, coverage_map, branding, science_guard
    typography.apply(case,task,style,slides)
    fresh={'warnings':[],'pages':[]}
    if template.is_file():
        proof._inspect(path,template,slides,fresh,style=style)
        if log.get('pdf') and (base/log['pdf']).is_file():
            proof.verify_pdf(base/log['pdf'],slides,fresh,style=style)
        collect(fresh)
        if plan.get('mode')=='native':
            import native_edit
            if not plan.get('start') or Path(plan['start']).resolve()!=template.resolve():
                issues.append('native editing requires the starting deck as template')
            issues.extend(native_edit.audit(template,path,slides,style).get('warnings',[]))
        else:issues.extend(branding.audit(template,path,slides,style).get('warnings',[]))
    else:issues.append('original template unavailable')
    sources=plan.get('sources',[])
    req=case_rules.compare(facts,plan,fresh.get('slide_count'),template=template,initial=plan.get('start'),sources=sources)
    collect(req)
    inventory=objects.audit(plan.get('start'),path,slides,case,task)
    bound=objects.evidence_slides(slides,inventory)
    collect(inventory)
    with tempfile.TemporaryDirectory(prefix='evidence-review-') as tmp:
        idx=source_api.index_files([str(p) for p in sources if Path(p).is_file()],tmp)
        collect(idx)
        verified=source_api.verify(idx,bound)
        issues.extend(verified['warnings'])
        issues.extend(science_guard.audit(bound,idx,path).get('warnings',[]))
        duties=coverage_map.requirements(case,task,facts,idx,plan)
        duty_report=coverage_map.audit(duties,idx,verified,path,base/log['pdf'] if log.get('pdf') else None)
        issues.extend(duty_report['warnings'])
        for n,(published,planned) in enumerate(zip(evidence,slides),1):
            if published.get('evidence')!=planned.get('evidence'):
                issues.append(f'page {n}: published anchors differ from verified plan')
    rows=[]
    for i,(s,r) in enumerate(zip(evidence,log['pages']),1):
        checks=s.get('verification',{}).get('checks',[])
        matches=sum(bool(c.get('matched')) for c in checks)
        if s['page']!=i or r['page']!=i or not checks or matches!=len(checks):
            issues.append('page %d: check evidence and ordering'%i)
        rows.append(dict(page=i,layout=r.get('layout','').split('/')[-1],matched=matches,anchors=len(checks),warnings=s['warnings'],
                         fonts_to_review=r.get('pdf',{}).get('theme_fonts_not_seen',[])+r.get('pdf',{}).get('font_substitution_candidates',[])))
    return dict(case_id=run['case_id'],issues=list(dict.fromkeys(issues)),pages=rows,scope='Original inputs, contract, object mapping, numeric anchors, PPTX and PDF. Human review is still needed for scientific meaning, complex derivations and visual quality.')

if __name__=='__main__':
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument('folder',nargs='?',default='/app/output')
    cli.add_argument('--case',help='original case.json, independently selected')
    try:
        args=cli.parse_args()
        report=audit(args.folder,args.case)
        print(json.dumps(report,ensure_ascii=False,indent=2))
        sys.exit(2 if report['issues'] else 0)
    except Exception as e:
        print('Incomplete run or unreadable artifact:',str(e),file=sys.stderr)
        sys.exit(1)
