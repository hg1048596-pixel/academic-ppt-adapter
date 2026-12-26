#!/usr/bin/env python3
"""Small offline experiment on the illustrative input, never a competition answer."""
import argparse, copy, json, os, sys, tempfile
from pathlib import Path
sys.dont_write_bytecode=True
from brief import read, save, sha
import review, subprocess
S=Path(__file__).resolve().parent

def test(root,template):
    work,out=root/'work',root/'output'
    demo=S.parent/'examples'
    case=read(demo/'case.json')
    case['output_contract']['required_fields'].append('slide_plan')
    save(root/'case.json',case)
    plan=read(demo/'plan.json')
    plan['sources']=[str(demo/'method.txt')]
    plan['template']=str(template)
    def build(plan):
        save(root/'plan.json',plan)
        args=[sys.executable,str(S/'brief.py'),'run',str(root/'plan.json'),'--case',str(root/'case.json'),'--out',str(out),'--work',str(work)]
        proc=subprocess.run(args,capture_output=True,text=True,timeout=240)
        if proc.returncode not in (0,2):
            raise RuntimeError(proc.stderr[-1200:])
        meta=read(work/'last-attempt.json')
        current=out if meta['published'] else Path(meta['candidate'])
        return read(current/'run.json'),read(current/'evidence.json')
    first,src=build(plan)
    audit=review.audit(out)
    ppt=out/'presentation.pptx'
    before=sha(ppt)
    again,rows=build(plan)
    report={'scope':'illustrative input, local mechanical checks only','template_sha256':sha(template),'runtime':read(out/'proof.json')['tools'],
            'baseline_issues':audit['issues'],'repeat_pptx_identical':before==sha(ppt),'initial_seconds':first['elapsed_s'],
            'rerun_seconds':again['elapsed_s'],'matched':[p['matched'] for p in audit['pages']]}
    original=(out/'result.json').read_bytes()
    altered=read(out/'result.json')
    altered['artifacts']['pptx']='absent.pptx'
    altered['slide_plan'][2]['table'][2][1]='999 ms'
    save(out/'result.json',altered)
    report['edited_manifest_detected']=review.audit(out)['issues']
    (out/'result.json').write_bytes(original)
    bad=copy.deepcopy(plan)
    bad['slides'][1]['evidence'][0]['locator']='L99'
    bad['slides'][2]['table'][2][1]='999 ms'
    bad['slides'][3]['figure']={'path':'absent.png','caption':'Unavailable'}
    bad['slides'][3]['layout']=999999
    _,rows=build(bad)
    report['fault_warnings']={p['page']:p['warnings'] for p in rows if p['warnings']}
    report['wrong_number_in_sync_across_files']=not rows[2]['render'].get('pdf_missing',['no PDF']) and not rows[2]['render'].get('pptx_missing',['no PPTX'])
    plan['slides'][2].pop('table')
    plan['slides'][2]['chart']=dict(type='column',unit='ms',categories=['A','B'],series=[dict(name='Median',values=[80,65])],caption='Median time per batch')
    created,rows=build(plan)
    donor=root/'source.pptx'
    donor.write_bytes(ppt.read_bytes())
    plan['start']=str(donor)
    for i,s in enumerate(plan['slides'],1):s['from_pages']=[i]
    del plan['slides'][2]['chart']
    plan['slides'][2]['chart_from']=dict(file=str(donor),slide=3,index=1,caption='Median time per batch')
    transferred,new=build(plan)
    def signatures(p):
        c=p['render']['charts'][0]
        return [c['sha256'],c['workbook']['sha256']]
    report['chart_and_book_identical']=signatures(rows[2])==signatures(new[2])
    report['chart_status']=[created['status'],transferred['status']]
    # A faithfully migrated chart can disagree with the cited study.
    revised=root/'method.txt'
    revised.write_text((demo/'method.txt').read_text(encoding='utf-8').replace('65 ms','61 ms'),encoding='utf-8')
    revised_plan=copy.deepcopy(plan)
    revised_plan['sources']=[str(revised)]
    item=revised_plan['slides'][2]['evidence'][0]
    for field in ['claim','quote']:item[field]=item[field].replace('65 ms','61 ms')
    before={p.relative_to(out):sha(p) for p in out.rglob('*') if p.is_file()}
    check,migrated=build(revised_plan)
    facts=migrated[2]['verification']['fact_checks']
    candidate=Path(read(work/'last-attempt.json')['candidate'])
    findings=review.audit(candidate)['issues']
    report['migrated_source_conflict']=dict(status=check['status'],states=[p['state'] for p in facts],issues=findings)
    report['last_good_preserved']=before=={p.relative_to(out):sha(p) for p in out.rglob('*') if p.is_file()}
    report['final_issues']=review.audit(out)['issues']
    msg=' '.join(report['edited_manifest_detected'])
    flags=report['fault_warnings']
    report['passed']=all([report['last_good_preserved'],check['status']=='partial',
                          [p['state'] for p in facts]==['matched','mismatch'],
                          any('chart:1:2' in msg and '61 ms' in msg for msg in findings),not audit['issues'],not report['final_issues'],report['repeat_pptx_identical'],
                          report['matched']==[1,1,1,1],report['chart_and_book_identical'],report['chart_status']==['ok','ok'],
                          report['wrong_number_in_sync_across_files'],'changed table' in msg,'artifact differs: pptx' in msg,
                          'locator not found' in str(flags.get(2)),'999' in str(flags.get(3)),
                          'figure unavailable' in str(flags.get(4)),'999999' in str(flags.get(4))])
    return report

if __name__=='__main__':
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument('template',type=Path)
    args=cli.parse_args()
    with tempfile.TemporaryDirectory(prefix='template-check-') as directory:
        report=test(Path(directory),args.template.resolve())
    print(json.dumps(report,indent=2,ensure_ascii=False))
    sys.exit(0 if report['passed'] else 2)
