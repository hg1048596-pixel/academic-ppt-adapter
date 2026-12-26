"""Keep native slide-level branding without cloning example data or active links.

All page numbers follow the presentation roster. Positions use points. Only
standalone text and local embedded pictures are eligible for automatic reuse.
"""
from collections import defaultdict
from copy import deepcopy
from hashlib import sha256
from pathlib import Path
from urllib.parse import quote
import posixpath
import re

import deck
from deck import NS, q, parse, relationships, relfile, PRES
from visual import normalize, collision

PREFIX = 'template-mark-'
TAG = re.compile(r'word[ _-]?mark|logo(?:type)?|emblem|crest|\bseal\b|brand(?:ing)?|校徽|院徽|会徽|标识|标志|字标|商标', re.I)
INSTITUTE = re.compile(r'\b(?:lab(?:oratory)?|university|college|institute|foundation|academy)\b|大学|实验室|研究所|研究院|学院|中心', re.I)
SAMPLE = re.compile(r'click to|insert (?:your )?|sample (?:text|data)|placeholder|lorem ipsum|^your\b|示例|请[插输填]|占位|单击', re.I)


def _roster(parts):
    refs = relationships(parts, PRES)
    for node in parse(parts[PRES]).findall('./p:sldIdLst/p:sldId', NS):
        yield refs.get(node.get(q('r:id')))


def _layout(parts, path):
    return next((v for v in relationships(parts, path).values()
                 if v.startswith('ppt/slideLayouts/')), None)


def _images(parts, path):
    """Only package-local embedded images. No hyperlinks, files or external resources."""
    if relfile(path) not in parts:
        return {}
    images = {}
    for r in parse(parts[relfile(path)]):
        if r.get('TargetMode') == 'External' or not r.get('Type','').endswith('/image'):
            continue
        target = deck.target(path, r.get('Target',''))
        if target.startswith('ppt/media/') and target in parts:
            images[r.get('Id')] = target
    return images


def _identify(shape, images, parts):
    """Canonicalize the native XML, resolving relationship IDs to byte digests."""
    digests = {}
    def token(item):
        attrs = {}
        for k, v in item.attrib.items():
            if item.tag == q('p:cNvPr') and k in ('name', 'id'):
                continue
            if k.startswith('{'+NS['r']+'}'):
                if k != q('r:embed') or v not in images:
                    raise ValueError('external or non-picture relationship')
                digests[v] = sha256(parts[images[v]]).hexdigest()
                v = digests[v]
            attrs[k] = v
        text = item.text if item.tag == q('a:t') else (item.text or '').strip()
        return item.tag, sorted(attrs.items()), text, tuple(token(c) for c in item)
    fingerprint = sha256(repr(token(shape)).encode()).hexdigest()
    return fingerprint, list(digests.values())


def scan(parts, info, raw=None):
    """Inventory by original slide and cNvPr id. Retain detached objects only during build."""
    W,H = info['size']
    layouts = {l['path']:l for l in info['layouts']}
    pages = info['samples'] = []
    repeated = defaultdict(set)
    for i, path in enumerate(_roster(parts), 1):
        if path not in parts:
            info.setdefault('warnings',[]).append(f'missing template sample {i}')
            continue
        root = parse(parts[path])
        layout = layouts.get(_layout(parts,path),{})
        layout.setdefault('sample_pages',[]).append(i)
        sample = dict(page=i, part=path, layout=layout.get('id'), master=layout.get('master'),
                      hidden=root.get('show') in ('0','false'), cover=layout.get('type')=='title',
                      objects=[])
        pages.append(sample)
        images = _images(parts,path)
        for sp in root.findall('./p:cSld/p:spTree/*',NS):
            nv = sp.find('./*/p:cNvPr', NS)
            if nv is None or nv.get('hidden') in ('1','true') or sp.find('./*/p:nvPr/p:ph', NS) is not None:
                continue
            name = nv.get('name','')
            ident = nv.get('id')
            text = ''.join(n.text or '' for n in sp.iter(q('a:t'))).strip()
            kind = sp.tag.split('}')[-1]
            box = deck.bbox(sp)
            obj = dict(id=ident, name=name, kind=kind, box=box, text=text[:160],
                       auto=False, eligible=False)
            sample['objects'].append(obj)
            if (not ident or kind not in ('sp','pic') or not box or
                    (kind=='sp' and not text) or sp.find('.//a:fld', NS) is not None or
                    any(t.get('action') or t.tag in (q('a:hlinkClick'),q('a:hlinkHover')) for t in sp.iter())):
                obj['reason']='unsupported, dynamic or interactive object'
                continue
            x,y,w,h=box
            if min(w,h)<=0 or min(x,y)<-.1 or x+w>W+.1 or y+h>H+.1:
                obj['reason']='outside slide'
                continue
            try:
                fid,media=_identify(sp,images,parts)
            except ValueError as ex:
                obj['reason']=str(ex)
                continue
            if kind=='pic' and not media:
                obj['reason']='picture without an internal image'
                continue
            obj.update(eligible=True, sha256=fid, media_sha256=media)
            if raw is not None:
                raw[i,ident]=(sp,images)
            if not sample['hidden']:
                repeated[fid].add(i)
    for sample in pages:
        for obj in sample['objects']:
            if not obj['eligible']:continue
            x,y,w,h=obj['box']
            edge = y+h<=H*.21 or y>=H*.79
            compact = h<=H*.2 and w*h<=W*H*.07
            text=obj['text']
            repeat = len(repeated[obj['sha256']])
            if SAMPLE.search(text) or len(text)>100:
                continue
            if TAG.search(obj['name']) and w*h<=W*H*.20:
                obj.update(auto=True,reason='named brand object')
            elif repeat>=2 and edge and compact:
                if obj['kind']=='pic' and w<=W*.28 and (x<=W*.16 or x+w>=W*.84):
                    obj.update(auto=True,reason='identical corner picture')
                elif INSTITUTE.search(text) and len(text)<=75:
                    obj.update(auto=True,reason='repeated institutional text')
    return info


def select(info, layout, slide, page, report):
    """Resolve an optional sample_page and keep_marks (source ids); never copy all content."""
    samples = info.get('samples',[])
    requested = slide.get('sample_page')
    keep = slide.get('keep_marks')
    warn = report['warnings'].append
    if keep is not None and not isinstance(keep,list):
        warn('keep_marks must be a list of sample object IDs')
        return []
    if requested is not None:
        sample = next((p for p in samples if str(p['page'])==str(requested)), None)
        if not sample:
            warn(f'template sample {requested} absent')
            return []
        if sample['master']!=layout['master']:
            warn(f'template sample {requested} uses a different master, inspect theme')
    else:
        if keep:
            warn('supply sample_page with keep_marks so object IDs are unambiguous')
            return []
        candidates = [p for p in samples if not p['hidden'] and p['master']==layout['master']
                      and p['cover']==(slide.get('kind')=='cover')]
        exact = [p for p in candidates if p['layout']==layout['id']]
        pool = exact or candidates
        if not pool or keep==[]:return []
        sample = next((p for p in pool if p['page']==page),None)
        if sample is None:
            groups = {tuple(sorted(o['sha256'] for o in p['objects'] if o['auto'])) for p in pool}
            if len(groups)!=1:
                warn('candidate template pages differ in branding, specify sample_page and keep_marks')
                return []
            sample=pool[0]
    report['sample_page']=sample['page']
    if keep is not None:
        wanted={str(v) for v in keep}
        unknown=wanted-{o['id'] for o in sample['objects'] if o['eligible']}
        if unknown:warn('missing or ineligible template objects: '+', '.join(sorted(unknown)))
    selected=[]
    for o in sample['objects']:
        if not o['eligible'] or not (o['auto'] if keep is None else o['id'] in wanted):
            continue
        if any(o['text'] and o['text']==m.get('text') and collision(o['box'],m['box'])
               for m in layout.get('protected',[])):
            continue
        selected.append(dict(o, sample_page=sample['page'], source_name=o['name'],
                             name=f"{PREFIX}{sample['page']}-{o['id']}"))
    return selected


def place(info, marks, tree, links):
    """Recreate local image relationships. Append native objects after generated content."""
    largest=max(int(v.get('id','0')) for v in tree.iter(q('p:cNvPr')))
    for j,mark in enumerate(marks,1):
        original,images=info['_sample_raw'][mark['sample_page'],mark['id']]
        shape=deepcopy(original)
        nv=shape.find('./*/p:cNvPr',NS)
        nv.set('id',str(largest+j))
        nv.set('name',mark['name'])
        for node in shape.iter():
            rid=node.get(q('r:embed'))
            if rid:
                target=quote(posixpath.relpath(images[rid],'ppt/slides'),safe='/')
                node.set(q('r:embed'),deck.link(links,'image',target))
        tree.append(shape)


def _rendered(page, mark):
    x,y,w,h=mark['box']
    if mark['text']:
        spans = (s for b in page.get_text('dict',flags=0)['blocks'] for line in b.get('lines',[])
                 for s in line['spans'])
        words=[]
        for span in spans:
            l,t,r,b=span['bbox']
            if collision([x,y,w,h],[l,t,r-l,b-t],.05):
                words.append(span['text'])
        if normalize(mark['text']) not in normalize(''.join(words)):return False
    if mark['kind']=='pic':
        for item in page.get_image_info():
            l,t,r,b=item['bbox']
            if max(abs(a-b) for a,b in zip([x,y,x+w,y+h],[l,t,r,b]))<2:
                return True
        return False
    return True


def audit(template, dest, slides, style=None):
    """Re-read both real packages and the exported PDF; never trust a placement log."""
    report = dict(warnings=[],pages=[])
    pdf=None
    try:
        original=deck.read_parts(template)
        info=scan(original,deck.describe(original))
        result=deck.read_parts(dest)
        roster=list(_roster(result))
        if len(roster)!=len(slides):
            report['warnings'].append('template audit: final page count mismatch')
        for n,(slide,part) in enumerate(zip(slides,roster),1):
            row=dict(page=n,warnings=[],marks=[])
            report['pages'].append(row)
            layout=next(l for l in info['layouts'] if l['path']==_layout(result,part))
            if slide.get('sample_page') is not None and slide.get('layout') is None:
                if str(slide['sample_page']) not in {str(p) for p in layout.get('sample_pages',[])}:
                    row['warnings'].append('requested sample layout not applied')
            expected=select(info,layout,slide,n,row)
            root=parse(result[part])
            stored={}
            for obj in root.findall('./p:cSld/p:spTree/*',NS):
                nv=obj.find('./*/p:cNvPr',NS)
                if nv is not None and nv.get('name','').startswith(PREFIX):
                    name=nv.get('name')
                    if name in stored:row['warnings'].append('duplicate template object '+name)
                    stored[name]=obj
            for mark in expected:
                name=mark['name']
                actual=stored.pop(name,None)
                check=dict(name=name,text=mark['text'],sha256=mark['sha256'],box=mark['box'],
                           media_sha256=mark['media_sha256'],matched=False,rendered=None)
                row['marks'].append(check)
                if actual is not None:
                    fid,_=_identify(actual,_images(result,part),result)
                    check['matched']=fid==mark['sha256']
                if not check['matched']:
                    row['warnings'].append('template mark missing or changed: '+name)
                try:
                    if pdf is None:
                        import proof
                        pdf=proof._fitz().open(str(Path(dest).with_suffix('.pdf')))
                    check['rendered']=_rendered(pdf[n-1],mark)
                    if not check['rendered']:
                        row['warnings'].append('template mark not verified at expected PDF location: '+name)
                except Exception as ex:
                    row['warnings'].append(f'cannot verify rendered mark {name}: {ex}')
            for name in stored:
                row['warnings'].append('unexpected template object '+name)
            report['warnings'].extend(f'page {n}: {w}' for w in row['warnings'])
    except Exception as ex:
        report['warnings'].append('template mark audit incomplete: '+str(ex))
    finally:
        if pdf is not None:pdf.close()
    return report
