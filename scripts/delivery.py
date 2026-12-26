"""Publish a completed candidate while keeping prior outputs usable on a failed rebuild."""
from pathlib import Path
import json, os, shutil, time, tempfile
from contextlib import contextmanager

def known_outputs(out):
    run=out/'run.json'
    if not run.is_file():return set()
    try:record=json.loads(run.read_text(encoding='utf8'))
    except (OSError,ValueError):return set()
    accepted={'run.json','result.json','template.json','evidence.json','plan.json','proof.json','verification.json','objects.json','requirements.json'}
    for name in record.get('artifact_sha256',{}):
        p=Path(name)
        if (p.parent==Path('.') and p.suffix in ('.pdf','.pptx')) or (p.parent==Path('previews') and p.name.startswith('page-') and p.suffix=='.png'):
            accepted.add(name)
    return {f for f in accepted if (out/f).is_file()}

def digest_status(out):
    try:
        rec=json.loads((out/'run.json').read_text(encoding='utf8'))
        return rec.get('status'),rec.get('case_id')
    except (OSError,ValueError):return None,None

def promote(stage,out,archive):
    """The output may be a bind mount. Use sister files, not a directory rename."""
    old=known_outputs(out)
    new={p.relative_to(stage).as_posix() for p in stage.rglob('*') if p.is_file()}
    if not new:raise ValueError('No staged output')
    before=set()
    # Prepare all backups before changing the delivery. Never traverse a symlink.
    for name in sorted(old|new):
        p=out/name
        if out not in p.resolve().parents or p.is_symlink() or p.parent.is_symlink():
            raise ValueError('unsafe output path: '+name)
        if p.is_file():
            if name not in old and name not in ('result.json','run.json') and not (out/'run.json').is_file():
                raise ValueError('choose a clean dedicated output directory: '+name)
            dest=archive/name
            dest.parent.mkdir(parents=True,exist_ok=True)
            shutil.copy2(p,dest)
            before.add(name)
    def put(src,dest):
        dest.parent.mkdir(parents=True,exist_ok=True)
        with tempfile.NamedTemporaryFile(dir=dest.parent,delete=False) as f:
            temp=Path(f.name)
        try:
            shutil.copy2(src,temp)
            os.replace(temp,dest)
        finally:temp.unlink(missing_ok=True)
    changed=[]
    try:
        for name in sorted(new,key=lambda x:(x=='result.json',x=='run.json',x)):
            put(stage/name,out/name)
            changed.append(name)
        for name in sorted(old-new):
            (out/name).unlink()
            changed.append(name)
    except BaseException:
        for name in reversed(changed):
            if name in before:put(archive/name,out/name)
            else:(out/name).unlink(missing_ok=True)
        raise

@contextmanager
def exclusive(out):
    # POSIX advisory lock released by the OS even after an interrupted process.
    try:import fcntl
    except ImportError:
        yield;return
    fd=os.open(out,os.O_RDONLY)
    try:
        fcntl.flock(fd,fcntl.LOCK_EX|fcntl.LOCK_NB)
        yield
    finally:os.close(fd)

def dispatch(a,case,work,out,builder,read,save):
    import review
    start=time.monotonic()
    token=str(time.time_ns())
    cid=case.get('case_id',case.get('id'))
    stage=work/'candidates'/token
    stage.mkdir(parents=True)
    old_state,old_case=digest_status(out)
    prior=bool(known_outputs(out) or (out/'result.json').exists())
    if old_case is not None and cid!=old_case:
        raise ValueError('Choose a separate output directory for each case')
    a.first_delivery=not prior and not any(out.iterdir())
    rc=1
    meta=dict(case_id=cid,previous=old_state,candidate=str(stage),published=False,output=str(out),run_id=token)
    try:
        plan=read(a.plan)
        rc=builder(a,case,plan,work,stage,start)
        if rc==0:
            issues=review.audit(stage,a.case)['issues']
            if issues:raise ValueError('candidate verification failed: '+str(issues[:10]))
        meta['status']='ok' if rc==0 else 'partial'
    except Exception as exc:
        import traceback
        from result_schema import normalize, project, enum_status, contract_keys
        rc=1
        meta.update(status='failed',error=type(exc).__name__+': '+str(exc))
        (stage/'failure.log').write_text(traceback.format_exc(),encoding='utf-8')
        raw=case.get('output_contract',{})
        schema=normalize(raw)
        failure={k:None for k in contract_keys(raw)}
        failure.update(case_id=cid,status=enum_status(schema,'failed',plan.get('status_map') if 'plan' in locals() and isinstance(plan,dict) else None),warnings=[meta['error']])
        failure=project(failure,schema)
        failure['case_id']=cid
        save(stage/'result.json',failure)
        run=read(stage/'run.json') if (stage/'run.json').exists() else {}
        run.update(case_id=cid,status='failed',warnings=[meta['error']])
        import hashlib
        run['artifact_sha256']={p.relative_to(stage).as_posix():hashlib.sha256(p.read_bytes()).hexdigest()
                                for p in stage.rglob('*') if p.is_file() and p.name not in ('run.json','failure.log')}
        save(stage/'run.json',run)
    try:
        # Preserve the last usable output whenever an attempted improvement is worse.
        if rc==0 or not prior or (rc==2 and old_state in ('failed','building','rendering','checking','finishing')):
            failure_log=stage/'failure.log'
            if failure_log.is_file():failure_log.replace(work/('failure-'+token+'.log'))
            promote(stage,out,work/'history'/token)
            meta['published']=True
        else:meta['retained_previous']=True
    except Exception as exc:
        rc=1
        meta.update(status='failed',error='delivery: '+str(exc))
    meta['elapsed_s']=round(time.monotonic()-start,3)
    save(work/'last-attempt.json',meta)
    result=read(stage/'run.json') if (stage/'run.json').is_file() else {}
    pages=read(stage/'evidence.json') if (stage/'evidence.json').is_file() else []
    print(json.dumps(dict(**meta,pages=len(pages),warnings=result.get('warnings',[]),
                          by_page={s.get('page'):s.get('warnings') for s in pages if s.get('warnings')}),ensure_ascii=False,indent=2))
    return rc
