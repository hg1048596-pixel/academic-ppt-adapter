"""Compare the source deck and the final package, independently of plan content.

IDs are display page, kind and position among that kind on the page, all one-based.
The ledger also retains original OOXML IDs. Tables may be split across mapped
slides, or merged, if each header and associated data row survives.
"""
from collections import Counter, defaultdict
from hashlib import sha256
from pathlib import Path
from zipfile import ZipFile
import json
import re
import unicodedata
import xml.etree.ElementTree as ET
from workbook import A, C, R, links, chart, compare_plan

P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
EXHIBITS = {'table', 'chart', 'image'}
NUM = re.compile(r'(?<![\d.])[+−-]?(?:\d+(?:[.,]\d+)*|\.\d+)(?:[Ee][+−-]?\d+)?'
                 r'(?:\s*(?:[%‰℃°]|[µμmunckM]?(?:s|g|m|L|Hz|Pa|V|W|A|mol)\b|毫秒|秒|分钟|克|千克))?')
NAMES = dict(table=r'\btables?\b|表格|数据表|原表|对照表', chart=r'\b(?:charts?|graphs?)\b|图表|曲线图|柱状图',
             image=r'\b(?:pictures?|images?|photos?|figures?)\b|图片|插图|照片|原图',
             notes=r'\b(?:speaker |presenter )?notes\b|备注|讲稿',
             numbers=r'\b(?:values|numbers|measurements|figures and units)\b|数值|数字|数据点')
KEEP = r'\b(?:preserve|keep|retain|maintain|carry over)\b|保留|沿用|保持|不得删|不可删'
PAGE = r'\b(?:slide|page)\s*#?\s*(\d+)\b|第?\s*(\d+)\s*页'


def _plain(s):
    return ' '.join(unicodedata.normalize('NFC', str(s)).split()).replace('−', '-')


def _text(node):
    return _plain(' '.join(''.join(el.text or '' for el in p.iter(A + 't'))
                           for p in node.iter(A + 'p')))


def _fingerprint(value):
    return sha256(json.dumps(value, ensure_ascii=False, sort_keys=True).encode()).hexdigest()


def _inventory(file):
    pages = []
    with ZipFile(file) as z:
        pres = 'ppt/presentation.xml'
        roster = links(z, pres)
        listing = ET.fromstring(z.read(pres)).findall(P+'sldIdLst/'+P+'sldId')
        for n, entry in enumerate(listing, 1):
            _, part = roster[entry.get(R + 'id')]
            root = ET.fromstring(z.read(part))
            rels = links(z, part)
            page = dict(page=n, part=part, hidden=root.get('show') in ('0', 'false'),
                        warnings=[], objects=[])
            pages.append(page)
            sequence = Counter()

            def add(kind, data, shape=None, **props):
                sequence[kind] += 1
                obj = dict(id=f'{n}:{kind}:{sequence[kind]}', kind=kind, content=data,
                           fingerprint=_fingerprint(data), **props)
                if shape is not None:
                    ident = shape.find('./*/' + P + 'cNvPr')
                    if ident is not None:
                        obj['shape_id'] = ident.get('id')
                        obj['name'] = ident.get('name')
                        if ident.get('hidden') in ('1','true'):
                            obj['hidden'] = True
                page['objects'].append(obj)
                return obj

            text = []
            for shape in root.iter():
                if shape.tag == P+'sp':
                    ph = shape.find('.//'+P+'ph')
                    label = shape.find('./*/'+P+'cNvPr')
                    if ph is not None and ph.get('type') in ('dt','sldNum','ftr','hdr'):
                        continue
                    if label is not None and (label.get('name') in ('page','source')
                                               or label.get('hidden') in ('1','true')):
                        continue
                    value = _text(shape)
                    if value:
                        text.append(value)
                elif shape.tag == P+'pic':
                    blip = shape.find('.//'+A+'blip')
                    item = rels.get(blip.get(R+'embed')) if blip is not None else None
                    if not item or item[0]!='image' or item[1] not in z.NameToInfo:
                        page['warnings'].append('picture missing or externally linked')
                        continue
                    src = shape.find('.//'+A+'srcRect')
                    trim = [int(src.get(k, '0')) if src is not None else 0 for k in 'ltrb']
                    add('image', dict(sha256=sha256(z.read(item[1])).hexdigest(), crop=trim),
                        shape, part=item[1])
                elif shape.tag == P+'graphicFrame':
                    for table in shape.iter(A+'tbl'):
                        rows = [[_text(c) for c in row.findall(A+'tc')] for row in table.findall(A+'tr')]
                        add('table', rows, shape)
                    for ch in shape.iter(C+'chart'):
                        try:
                            kind, path = rels[ch.get(R+'id')]
                            if kind != 'chart':
                                raise ValueError('incorrect relationship type')
                            result = chart(z, path)
                            data = {k:result.pop(k) for k in ('series','axes')}
                            add('chart', data, shape, **result)
                            page['warnings'].extend(result['warnings'])
                        except Exception as e:
                            page['warnings'].append('chart data unreadable: '+str(e))
                    for node in shape.iter(A+'graphicData'):
                        if node.get('uri','').endswith(('/diagram','/chartex','/ole')):
                            page['warnings'].append('review unsupported graphic: '+node.get('uri',''))
            for kind, path in rels.values():
                if kind!='notesSlide':
                    continue
                notes = []
                for sp in ET.fromstring(z.read(path)).iter(P+'sp'):
                    ph = sp.find('.//'+P+'ph')
                    if ph is None or ph.get('type') not in ('sldImg','sldNum','dt','ftr','hdr'):
                        notes.append(_text(sp))
                value = _plain(' '.join(notes))
                if value:
                    add('notes', value, part=path)
            numbers = [re.sub(r'\s+', '', s) for s in NUM.findall(' '.join(text))]
            if numbers:
                add('numbers', numbers)
    return pages


def _selector(value):
    if isinstance(value, str):
        value = [value]
    if not isinstance(value, list):
        return set()
    out = set()
    for item in value:
        if isinstance(item, dict):
            item = f"{item.get('page')}:{item.get('kind')}:{item.get('index',1)}"
        out.add(str(item))
    return out


def _policy(case, task, existing, errors):
    """A structured scope wins. Free text is used only for conservative flags."""
    raw = case.get('constraints') or {}
    limits = raw if isinstance(raw, dict) else {}
    requested = case.get('preserve_objects', limits.get('preserve_objects'))
    permitted = _selector(case.get('allow_object_changes', limits.get('allow_object_changes')))
    explicit = _selector(requested)
    ids = set(existing)
    malformed = []
    for key in ('preserve_objects','allow_object_changes'):
        if case.get(key,limits.get(key)) is not None and not _selector(case.get(key,limits.get(key))):
            malformed.append(key)
    if malformed:
        errors.append('empty/unrecognized object selectors: '+', '.join(malformed))
    for key in sorted((explicit | permitted) - ids):
        errors.append('source object selector not found: '+key)
    rules = [str(task)] + [str(case.get(k,'')) for k in ('task','request','instructions','prompt','brief','description','requirements')]
    clauses = re.split(r'[.。;；!?！？\n]', ' '.join(rules))
    selected = defaultdict(set)
    restricted = False
    for clause in clauses:
        keep = re.search(KEEP, clause, re.I)
        if not keep:
            continue
        for typ, pattern in NAMES.items():
            for m in re.finditer(pattern, clause, re.I):
                if typ=='notes' and re.search(r'\b(?:new|rewrite|write|add|draft|prepare|generate)\b|新写|重写|新增|生成',
                                              clause[max(0,m.start()-30):m.start()],re.I):
                    continue
                if re.search(r'(?:\b(?:preserve|keep|retain)\s+only\b|\bonly\s+(?:preserve|keep|retain)\b|(?:仅|只)(?:需|须)?(?:保留|沿用))[^，,]{0,35}$',
                             clause[:m.start()],re.I):
                    restricted = True
                near = clause[max(0,m.start()-18):m.end()+19]
                page = re.search(PAGE, near, re.I)
                selected[typ].add(int(page[1] or page[2]) if page else 0)
    if requested is not None and explicit & ids:
        return explicit & ids, permitted, explicit & ids
    must, required = set(), set()
    for key in ids:
        num, kind, _ = key.split(':')
        pages = selected.get(kind, set())
        if pages and (0 in pages or int(num) in pages):
            must.add(key)
        if not restricted and kind in EXHIBITS and (not pages or 0 in pages or int(num) in pages):
            required.add(key)
    if restricted and not must and existing:
        errors.append('requested preservation scope has no matching object')
    return required | must, permitted, must


def _candidates(item, possible, used):
    """Exact identity first, then merge/split via headers and associated rows."""
    kind, data = item['kind'], item['content']
    eligible = [o for o in possible if o['kind']==kind and not o.get('hidden')]
    for other in eligible:
        if kind=='table' and any((other['id'],j) in used for j in range(1,len(other['content']))):
            continue
        if other['id'] not in used and other['fingerprint']==item['fingerprint']:
            if kind in EXHIBITS:
                used.add(other['id'])
            return [other['id']], 'exact'
    if kind=='table' and len(data)>1:
        missing = Counter(tuple(row) for row in data[1:])
        matched = []
        for other in eligible:
            rows = other['content']
            if not rows or data[0]!=rows[0] or other['id'] in used:
                continue
            for n, row in enumerate(rows[1:], 1):
                token = (other['id'], n)
                key = tuple(row)
                if token not in used and missing[key]>0:
                    matched.append(token)
                    missing[key] -= 1
        if not any(missing.values()):
            used.update(matched)
            return sorted({k for k,_ in matched}), 'header_and_rows'
    if kind=='numbers':
        remaining = Counter(data)
        for o in eligible:
            remaining -= Counter(o['content'])
        if not remaining:
            return [o['id'] for o in eligible], 'visible_numbers'
    if kind=='notes' and data in _plain(' '.join(o['content'] for o in eligible)):
        return [o['id'] for o in eligible], 'notes_retained'
    return [], 'missing' if not eligible else 'changed'


def _compare_charts(record, slide, sources):
    native = [o for o in record['objects'] if o['kind']=='chart']
    warnings = record['warnings']
    if not (slide.get('chart') or slide.get('chart_from')):
        return
    if len(native)!=1:
        warnings.append('expected one visible native chart')
        return
    actual = native[0]
    if actual.get('hidden'):
        warnings.append('native chart hidden')
    if slide.get('chart'):
        warnings.extend(compare_plan(actual['content'],slide['chart']))
        return
    donor = slide['chart_from']
    try:
        f = donor.get('file')
        if f:
            path = str(Path(f).resolve())
            if path not in sources:
                sources[path] = _inventory(path)
            book = sources[path]
        else:
            book = sources[None]
        n, i = int(donor['slide']), int(donor.get('index',1))
        if min(n,i)<1:
            raise ValueError('chart indices start at 1')
        orig = [o for o in book[n-1]['objects'] if o['kind']=='chart'][i-1]
        for k in ('chart_sha256','workbook_sha256'):
            if not actual.get(k) or actual.get(k)!=orig.get(k):
                warnings.append('copied chart differs from donor: '+k)
    except Exception as ex:
        warnings.append('cannot verify chart donor: '+str(ex))



def _requested_append(n,old,possible,spec,task):
    """Accept one explicitly requested literal addition, without ignoring other edits."""
    if spec.get('from_pages')!=[n]:return []
    changes=[e for e in spec.get('edits',[]) if isinstance(e,dict) and e.get('part')=='notes']
    if len(changes)!=1:return []
    before,after=(_plain(changes[0].get(k,'')) for k in ('before','after'))
    if not before or old.count(before)!=1 or not after.startswith(before):return []
    extra=after[len(before):].strip()
    if not extra or extra in old:return []
    for line in re.split(r'[;；\n]|(?<=[.。！？])\s+(?![”」])',task):
        if re.search(r'\b(?:do not|never|must not)\b|禁止|不得|不可|勿',line,re.I):continue
        page=re.search(PAGE,line,re.I)
        if not page or int(page[1] or page[2])!=n:continue
        if not re.search(r'\b(?:append|add|insert)\b|追加|添加|补充|插入',line,re.I):continue
        if not re.search(r'\b(?:notes?|speaker cue|narration|script)\b|讲稿|备注|讲解',line,re.I):continue
        if not any(_plain(q)==extra for q in re.findall(r'["“「]([^"”」]+)["”」]',line)):continue
        expected=old.replace(before,after,1)
        return [o['id'] for o in possible if o['kind']=='notes' and o['content']==expected]
    return []

def audit(start, dest, slides, case, task_text=''):
    """Return a JSON-safe object migration ledger and independent workbook checks."""
    report = dict(pages=[],warnings=[],mapping=[],source=[],scope={})
    errors = report['warnings']
    try:
        report['pages'] = actual = _inventory(dest)
    except Exception as e:
        errors.append('cannot read final object inventory: '+str(e))
        return report
    old = []
    if start:
        try:
            report['source'] = old = _inventory(start)
        except Exception as e:
            errors.append('cannot read original object inventory: '+str(e))
    if len(actual)!=len(slides):
        errors.append('object inventory slide count differs from plan')
    source_files = {None:old}
    if start:
        source_files[str(Path(start).resolve())] = old
    routes, changes = defaultdict(list), {}
    for page, spec in zip(actual,slides):
        page['migration'] = []
        _compare_charts(page, spec, source_files)
        for n in dict.fromkeys(spec.get('from_pages',[])):
            if str(n).isdigit() and 1<=int(n)<=len(old):
                routes[int(n)].append(page)
            else:
                page['warnings'].append('invalid source page: '+str(n))
        for ch in spec.get('object_changes',[]):
            if not isinstance(ch,dict) or not ch.get('source'):
                page['warnings'].append('invalid object change declaration')
                continue
            key = str(ch['source'])
            if key in changes:
                page['warnings'].append('duplicate change for '+key)
            changes[key] = (ch, page)
    original = {o['id']:o for p in old for o in p['objects']}
    required, permitted, must = _policy(case, task_text, original, errors)
    report['scope'] = dict(required=sorted(required),allowed_changes=sorted(permitted),
                           explicit=sorted(must))
    for key in sorted(set(changes)-set(original)):
        errors.append('change for unknown source object '+key)
    used = set()
    for src in old:
        n = src['page']
        mapped = routes[n]
        possible = [o for p in mapped if not p['hidden'] for o in p['objects']]
        if src['warnings'] and (any(o['id'] in required for o in src['objects']) or not case.get('preserve_objects')):
            errors.extend(f'source slide {n}: {w}' for w in src['warnings'])
        for item in src['objects']:
            key = item['id']
            mandatory = key in required
            targets, state = _candidates(item, possible, used if mandatory else set())
            if (item['kind']=='notes' and not targets and n<=len(slides) and len(mapped)==1
                    and key not in changes and not case.get('preserve_objects')
                    and isinstance(case.get('constraints',{}),dict) and not case.get('constraints',{}).get('preserve_objects')):
                task='\n'.join([str(task_text)]+[str(case.get(k,'')) for k in ('task','request','instructions','prompt','brief','description','requirements')])
                targets=_requested_append(n,item['content'],possible,slides[n-1],task)
                if targets:state='original_retained_with_requested_append'
            row = dict(source=key,required=mandatory,targets=targets,status=state)
            warnings = mapped[0]['warnings'] if mapped else errors
            if key in changes:
                declaration, owner = changes[key]
                row['declaration'] = declaration
                action = declaration.get('action')
                allowed = key in permitted and key not in must and str(declaration.get('reason','')).strip()
                if not allowed or action not in ('omit','replace'):
                    warnings.append('unapproved change or missing reason: '+key)
                elif action=='replace':
                    dest_id = declaration.get('target')
                    replacement = next((o for o in owner['objects'] if o['id']==dest_id and not o.get('hidden')),None)
                    if replacement and owner in mapped and not owner['hidden']:
                        row.update(targets=[dest_id],status='approved_replacement')
                    else:
                        warnings.append('replacement object missing or unmapped: '+key)
                elif targets:
                    warnings.append('declared omission still present: '+key)
                else:
                    row['status'] = 'approved_omission'
            if mandatory and not row['targets'] and row['status']!='approved_omission':
                warnings.append(f"source object {key} {state}: check required native {item['kind']} and its contents")
            if not mandatory and not row['targets'] and row['status']!='approved_omission':
                row['status']='outside_preservation_scope'
            report['mapping'].append(row)
            for page in mapped:
                page['migration'].append(row)
    return report

def evidence_slides(slides,inventory):
    """Bind copied charts to the scientific evidence too, using the final native cache."""
    from copy import deepcopy
    prepared=deepcopy(slides)
    for page,s in zip(inventory['pages'],prepared):
        donor=s.get('chart_from')
        if not donor or s.get('chart'):continue
        charts=[obj for obj in page['objects'] if obj['kind']=='chart']
        if len(charts)!=1:continue   # already rejected in _compare_charts
        data=charts[0]['content']
        series=data.get('series',[])
        axes=data.get('axes',[])
        if not series or len(axes)>1 or not all(
                row.get('cat') and row.get('cat')==series[0].get('cat')
                and len(row.get('tx',[]))==1 and len(row.get('val',[]))==len(row['cat'])
                for row in series):
            page['warnings'].append('review copied chart data: unsupported axes, labels or category structure')
            continue
        s['chart']=dict(categories=series[0]['cat'],unit=axes[0] if axes else '',
                        series=[dict(name=row['tx'][0],values=row['val']) for row in series],
                        caption=donor.get('caption',''))
    return prepared
