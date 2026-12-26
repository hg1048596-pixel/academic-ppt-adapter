"""Source-bound repairs and a second check of exported slide text and panel objects.

No extrapolation from pixels, no inference from filenames. A permutation requires
a bijection of printed labels, source quotes and matching crops of the same page.
"""
from copy import deepcopy
from pathlib import Path
import hashlib
import json
import re
import tempfile
import xml.etree.ElementTree as ET
from zipfile import ZipFile

import evidence
import facts


def _figures(slide):
    return [slide['figure']] if slide.get('figure') else slide.get('figures') or []


def _normalized(text):
    return evidence._compact(text).casefold()


def _panel_id(text):
    # Match printed labels, not arbitrary references inside paragraphs.
    head=re.match(r'(?:fig(?:ure)?\.?|图)\s*(s?\d+(?:[.-]\d+)*)(?:\s*\(([a-z])\)|([a-z])\b)?(?![a-z0-9])',
                  facts.norm(text),re.I)
    return (head[1]+(head[2] or head[3] or '')).casefold() if head else None


def _panel(figure,slide,idx):
    p=Path(figure['path'])
    meta=Path(str(p)+'.json')
    cap=figure.get('caption') or ''
    entry=dict(path=str(p),caption=cap,expected=_panel_id(cap),warnings=[],verified=False)
    if not meta.is_file():
        entry['scope']='no crop metadata; inspect visually'
        return entry
    try:
        info=json.loads(meta.read_text(encoding='utf8'))
        if 'crop_ltrb' not in info:return entry
        l,t,r,b=[float(x) for x in info['crop_ltrb']]
        if not (0<=l<r<=1 and 0<=t<b<=1):raise ValueError('invalid bounding box')
        image=evidence.digest(p)
        if info['image_sha256']!=image:raise ValueError('image digest differs from crop record')
        matches=[]
        for e in slide.get('evidence') or []:
            if not isinstance(e,dict) or e.get('locator')!=info['locator']:continue
            src=evidence._lookup(idx,e.get('file'))
            if src and src['sha256']==info['sha256'] and src['path'].lower().endswith('.pdf'):
                matches.append((src,e))
        if not matches:raise ValueError('no cited PDF at this source hash and page')
        src=matches[0][0]
        if not re.fullmatch(r'p\.[1-9]\d*',info['locator']):raise ValueError('invalid PDF page')
        page=int(info['locator'][2:])
        entry.update(source=src['path'],sha256=src['sha256'],locator=info['locator'],page=page,
                     image_sha256=image,crop_ltrb=[l,t,r,b],dpi=info.get('dpi'))
        try:
            import pymupdf as fitz
        except ImportError:
            import fitz
        with fitz.open(src['path']) as doc:
            pg=doc[page-1]
            rect=pg.rect
            clip=fitz.Rect(l*rect.width,t*rect.height,r*rect.width,b*rect.height)*pg.derotation_matrix
            lines=pg.get_text('text',clip=clip).splitlines()
        labels=[line.strip() for line in lines if _panel_id(line)]
        ids=sorted({_panel_id(line) for line in labels})
        entry['labels']=labels
        entry['observed']=ids[0] if len(ids)==1 else None
        if not entry['observed']:
            entry['scope']='no unique printed label inside crop; inspect visually'
            return entry
        anchored={_normalized(e.get('quote','')) for _,e in matches}
        entry['verified']=len(labels)==1 and _normalized(labels[0]) in anchored
    except Exception as ex:
        entry['warnings'].append('cannot verify figure crop: '+str(ex))
    return entry


def _repair_panels(slide,idx,resolve,n):
    figs=_figures(slide)
    if len(figs)<2 or any(set(f)-{'path','caption'} for f in figs):return []
    entries=[_panel(dict(f,path=str(resolve(f['path']))),slide,idx) for f in figs]
    if not all(x['verified'] and x['expected'] for x in entries):return []
    if len({(x['sha256'],x['page']) for x in entries})!=1:return []
    by_id={x['observed']:x for x in entries}
    if len(by_id)!=len(figs) or set(by_id)!={x['expected'] for x in entries}:return []
    if all(x['expected']==x['observed'] for x in entries):return []
    if not all(_normalized(x['caption'])==_normalized(by_id[x['expected']]['labels'][0]) for x in entries):
        return []
    # Independently regenerate the actual pixels before changing a placement.
    # A different renderer, DPI, revised crop or ambiguous metadata prevents edits.
    try:
        with tempfile.TemporaryDirectory(prefix='panel-replay-') as tmp:
            for x in entries:
                rec=evidence.crop(x['source'],x['page'],*x['crop_ltrb'],Path(tmp)/'check.png',dpi=int(x['dpi']))
                if rec['image_sha256']!=x['image_sha256'] or rec['sha256']!=x['sha256']:return []
    except Exception:
        return []
    repairs=[]
    paths={x['observed']:f['path'] for x,f in zip(entries,figs)}
    for j,(x,f) in enumerate(zip(entries,figs),1):
        if x['expected']==x['observed']:continue
        target=by_id[x['expected']]
        repairs.append(dict(page=n,action='bind_printed_caption',slot=j,caption=x['caption'],
                            before=f['path'],after=paths[x['expected']],source=target['source'],
                            locator=target['locator'],sha256=target['sha256'],crop_ltrb=target['crop_ltrb'],
                            image_sha256=target['image_sha256'],reproduced=True))
        f['path']=paths[x['expected']]
    return repairs


def _repair_direction(slide,verified,n):
    findings=[x for x in verified['direction_checks'] if x.get('field')=='title']
    values=verified['fact_checks']
    # Edit only a plain descriptive comparison supported by every displayed
    # metric and exactly two categories. Mixed directions and ties need wording.
    if not findings or not values or not all(c['matched'] for c in verified['checks']):return []
    if any(not w.startswith('Headline direction conflicts with cited values:') for w in verified['warnings']):return []
    if any(v['state']!='matched' or len(v['sources'])!=1 for v in values):return []
    if len(findings)*2!=len(values) or any(x['source_matches'] or x['relation']=='equal' for x in findings):return []
    if len({(x['subject'],x['other'],x['relation']) for x in findings})!=1:return []
    title=slide['title']
    x=findings[0]
    a,b=map(re.escape,(x['subject'],x['other']))
    simple=(rf'(?:{a})\s+(?:(?:is|was|were|are)\s+)?(?:higher|lower)(?:\s+than\s+{b})?'
            r'(?:\s+(?:in|for|across|at|on)\s+(?:both|all)\s+(?:bands|series|measures|metrics|time points|conditions|wavelengths|outcomes))?[.]?')
    chinese=(rf'{a}(?:组)?(?:在)?(?:(?:两|各|所有|全部)(?:个|种|项)?(?:波段|指标|测量|条件|时点|波长)(?:中|上|下)?)?'
             rf'(?:均|都|皆)?(?:(?:较高|较低|更高|更低)|(?:高于|低于){b}(?:组)?)。?')
    if not re.fullmatch(simple+'|'+chinese,title,re.I):return []
    flip={'higher':'lower','lower':'higher','高于':'低于','低于':'高于','更低':'更高','更高':'更低','较高':'较低','较低':'较高'}
    terms=list(facts.DIRECTION.finditer(title))
    if len(terms)!=1 or terms[0][0].casefold() not in flip:return []
    token=terms[0]
    new=flip[token[0].casefold()]
    if token[0].isupper():new=new.upper()
    elif token[0].istitle():new=new.title()
    slide['title']=title[:token.start()]+new+title[token.end():]
    return [dict(page=n,action='correct_comparison',before=title,after=slide['title'],basis=findings)]


def prepare(plan,idx,resolve):
    """Mutate only unambiguous title predicates and image assignments; log every edit."""
    repairs=[]
    numerical=[]
    for n,slide in enumerate(plan['slides'],1):
        if slide.get('table') or slide.get('chart'):numerical.append((n,slide))
        if slide.get('figures'):repairs+=_repair_panels(slide,idx,resolve,n)
    if numerical:
        report=evidence.verify(idx,[slide for _,slide in numerical])
        if not any('changed since indexing' in w for w in report['warnings']):
            for (n,slide),page in zip(numerical,report['pages']):
                repairs+=_repair_direction(slide,page,n)
    return repairs


def _box(obj):
    at=obj.find('./{*}spPr/{*}xfrm/{*}off')
    size=obj.find('./{*}spPr/{*}xfrm/{*}ext')
    return [round(int(v)/12700,3) for v in (at.get('x'),at.get('y'),size.get('cx'),size.get('cy'))]


def _placement(z,rels,shapes,suffix,fig,entry):
    name='figure'+suffix
    pic=shapes[name]
    rid=pic.find('./{*}blipFill/{*}blip').get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
    kind,target=rels[rid]
    digest=hashlib.sha256(z.read(target)).hexdigest()
    import deck
    blob=deck.image(fig['path'])[0]
    entry.update(object=name,part=target,embedded_sha256=digest,image_box=_box(pic))
    if kind!='image' or digest!=hashlib.sha256(blob).hexdigest():
        entry['warnings'].append('PPTX image bytes do not match this panel')
    if not fig.get('caption'):return
    caption=shapes['caption'+suffix]
    visible=evidence._text(caption)
    entry.update(visible=visible,caption_box=_box(caption))
    if _normalized(visible)!=_normalized(fig['caption']):
        entry['warnings'].append('PPTX caption differs from panel plan')
    x,y,w,h=entry['image_box']
    u,v,a,b=entry['caption_box']
    if not u-1<=x+w/2<=u+a+1 or v<y+h-1:
        entry['warnings'].append('caption is not under its image; inspect placement')


def audit(slides,idx,pptx):
    """Inspect relationship targets, geometry, captions and exported directional text."""
    result=dict(warnings=[],pages=[])
    try:
        with ZipFile(pptx) as z:
            main='ppt/presentation.xml'
            parts=evidence._rels(z,main)
            order=ET.fromstring(z.read(main)).findall('./{*}sldIdLst/{*}sldId')
            if len(order)!=len(slides):result['warnings'].append('science audit: slide count differs')
            numeric=[]
            for n,(sid,slide) in enumerate(zip(order,slides),1):
                part=parts[evidence._rid(sid)][1]
                rels=evidence._rels(z,part)
                root=ET.fromstring(z.read(part))
                shapes={tag.get('name'):s for s in root.findall('./{*}cSld/{*}spTree/*')
                        for tag in s.findall('./*/{*}cNvPr')}
                row=dict(page=n,panels=[],warnings=[])
                result['pages'].append(row)
                if slide.get('chart') or slide.get('table'):
                    displayed=deepcopy(slide)
                    header=shapes.get('title')
                    if header is None:
                        header=next((obj for obj in root.findall('./{*}cSld/{*}spTree/{*}sp')
                            if any(ph.get('type') in ('title','ctrTitle') for ph in obj.findall('./*/{*}nvPr/{*}ph'))),None)
                    title=evidence._text(header) if header is not None else ''
                    if _normalized(title)!=_normalized(slide.get('title','')):
                        row['warnings'].append('exported comparison title differs from plan')
                    displayed['title']=title
                    numeric.append((row,displayed))
                figs=_figures(slide)
                for j,f in enumerate(figs,1):
                    entry=_panel(f,slide,idx)
                    row['panels'].append(entry)
                    try:
                        _placement(z,rels,shapes,'-'+str(j) if len(figs)>1 else '',f,entry)
                    except Exception as ex:entry['warnings'].append('panel placement not verified: '+str(ex))
                    if entry['expected'] and entry.get('observed') and entry['expected']!=entry['observed']:
                        entry['warnings'].append('caption / crop mismatch: expected figure '+entry['expected']+', found '+entry['observed'])
                    elif entry['expected'] and entry.get('crop_ltrb') and not entry.get('observed') and len(figs)>1:
                        entry['warnings'].append('no unique printed figure ID inside crop; verify panel assignment visually')
                    row['warnings'].extend('panel '+str(j)+': '+w for w in entry['warnings'])
            if numeric:
                reread=evidence.verify(idx,[slide for _,slide in numeric])
                for (row,_),v in zip(numeric,reread['pages']):
                    row['directions']=v['direction_checks']
                    row['warnings'].extend(w for w in v['warnings'] if 'direction conflicts' in w)
    except Exception as ex:result['warnings'].append('science audit incomplete: '+str(ex))
    for r in result['pages']:
        result['warnings'].extend('slide '+str(r['page'])+': '+w for w in r['warnings'])
    return result
