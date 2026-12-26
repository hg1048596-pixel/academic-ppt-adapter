"""Page and line evidence for academic slides. All locator numbers start at 1."""
import argparse
from decimal import Decimal
import hashlib
import json
from pathlib import Path
import posixpath
import re
import shutil
import struct
import subprocess
import tempfile
import unicodedata
from urllib.parse import unquote
import xml.etree.ElementTree as ET
import zipfile


def digest(file):
    h = hashlib.sha256()
    with Path(file).open('rb') as f:
        for block in iter(lambda: f.read(1024*1024), b''):
            h.update(block)
    return h.hexdigest()


def _pdf(path, warnings):
    """Physical page numbers, including covers, supplements and image-only pages."""
    errors = []
    if shutil.which('pdftotext'):
        try:
            proc = subprocess.run(['pdftotext', '-layout', '-enc', 'UTF-8', str(path), '-'],
                                  check=True, capture_output=True, timeout=75)
            if proc.stderr.strip():
                warnings.append('pdftotext: ' + proc.stderr.decode('utf8','replace')[:300])
            text = proc.stdout.decode('utf8', 'replace')
            if text:
                return 'pdftotext -layout', text.removesuffix('\f').split('\f')
        except Exception as exc:
            errors.append(str(exc))
    for tool in ('fitz','pypdf','pdfplumber'):
        try:
            if tool == 'fitz':
                try:
                    import pymupdf as fitz
                except ImportError:
                    import fitz
                with fitz.open(str(path)) as doc:
                    # Coordinate-based word reconstruction can drop ligature characters.
                    # Keep source order for exact matching. Inspect multi-column reading visually.
                    pages = [p.get_text('text') for p in doc]
            elif tool == 'pypdf':
                from pypdf import PdfReader
                pages = [p.extract_text() or '' for p in PdfReader(str(path)).pages]
            else:
                import pdfplumber
                with pdfplumber.open(str(path)) as doc:
                    pages = [p.extract_text() or '' for p in doc.pages]
            if pages:
                failures = [x for x in errors if not x.startswith('No module named')]
                if failures:
                    warnings.append('PDF fallback: ' + ' | '.join(failures)[:250])
                return tool, pages
        except Exception as exc:
            errors.append(str(exc))
    raise ValueError('Cannot extract PDF. Install Poppler or pypdf: ' + ' | '.join(errors)[:350])


def _rels(z, part):
    folder, name = posixpath.split(part)
    rels = posixpath.join(folder, '_rels', name + '.rels')
    if rels not in z.namelist():
        return {}
    found = {}
    for el in ET.fromstring(z.read(rels)):
        if el.get('TargetMode','Internal') != 'Internal':
            continue
        target = posixpath.normpath(posixpath.join(folder, unquote(el.get('Target',''))))
        if target.startswith('../'):
            continue
        found[el.get('Id')] = (el.get('Type','').rsplit('/',1)[-1], target.lstrip('/'))
    return found


def _rid(el):
    return next((v for k,v in el.attrib.items() if k.endswith('}id')), None)


def _text(xml):
    # Join adjacent runs within a paragraph. Retain separate cells and paragraphs.
    return '\n'.join(''.join('\n' if n.tag.endswith('}br') else n.text or ''
                               for n in p.iter() if n.tag.endswith(('}t','}br')))
                     for p in xml.iterfind('.//{*}p')).strip()


def _chart_rows_text(series):
    """Tabulate original cached chart values, without applying display number formats."""
    def pt(s,k):
        vals = s.get(k) or {}
        return vals if isinstance(vals,dict) else {str(i):v for i,v in enumerate(vals)}
    lines = []
    for s in series:
        name = pt(s,'tx').get('0')
        if name:
            lines.append(name)
        xs = pt(s,'cat') or pt(s,'xVal')
        ys = pt(s,'val') or pt(s,'yVal')
        bs = pt(s,'bubbleSize')
        for idx in sorted(xs.keys()|ys.keys()|bs.keys(), key=lambda i:int(i or 0)):
            lines.append('\t'.join((col.get(idx) or '') for col in (xs,ys,bs) if col))
    return '\n'.join(lines)


def _pptx(z, media, warnings):
    main = 'ppt/presentation.xml'
    rel = _rels(z, main)
    units = []
    for n, entry in enumerate(ET.fromstring(z.read(main)).findall('./{*}sldIdLst/{*}sldId'), 1):
        unit = dict(locator='slide '+str(n), text='', media=[], charts=[], notes='')
        units.append(unit)
        try:
            _, part = rel[_rid(entry)]
            slide = ET.fromstring(z.read(part))
            unit.update(part=part, text=_text(slide), hidden=slide.get('show') in ('0','false'))
            for _, (kind, target) in _rels(z, part).items():
                try:
                    if kind == 'image':
                        ext = Path(target).suffix.lower()
                        if ext not in {'.jpg','.jpeg','.png','.svg','.gif','.emf','.wmf','.bmp','.tif','.tiff','.webp'}:
                            warnings.append('Unsupported image ' + target)
                            continue
                        data = z.read(target)
                        sha = hashlib.sha256(data).hexdigest()
                        media.mkdir(parents=True,exist_ok=True)
                        dest = media/(sha+ext)
                        if dest.is_symlink():
                            raise ValueError('unsafe destination')
                        dest.write_bytes(data)
                        unit['media'].append(dict(part=target,path=str(dest),sha256=sha))
                    elif kind == 'notesSlide':
                        root = ET.fromstring(z.read(target))
                        notes = []
                        for sp in root.iterfind('.//{*}sp'):
                            ph = sp.find('.//{*}ph')
                            if ph is None or ph.get('type') not in ('sldNum','dt','ftr','hdr','sldImg'):
                                notes.append(_text(sp))
                        unit['notes'] = '\n'.join(notes).strip()
                    elif kind == 'chart':
                        chart = ET.fromstring(z.read(target))
                        series = []
                        for s in chart.iterfind('.//{*}ser'):
                            row = {}
                            for node in s:
                                key = node.tag.rsplit('}',1)[-1]
                                if key in ('tx','cat','val','xVal','yVal','bubbleSize'):
                                    pts = {p.get('idx'):p.findtext('{*}v') for p in node.iterfind('.//{*}pt')}
                                    row[key] = pts or [v.text for v in node.iterfind('.//{*}v')]
                            series.append(row)
                        unit['charts'].append(dict(part=target,text=_text(chart),cache=series,
                                                   rows=_chart_rows_text(series)))
                    elif kind in ('oleObject','diagramData','chartEx','video','audio'):
                        warnings.append(f'slide {n}: inspect {kind} manually ({target})')
                except Exception as exc:
                    warnings.append(f'slide {n}: {target}: {exc}')
        except Exception as exc:
            warnings.append(f'slide {n}: {exc}')
    return units


def _lines(lines, prefix=''):
    for i in range(0,len(lines),20):
        chunk = lines[i:i+20]
        key = f'L{i+1}' + (f'-L{i+len(chunk)}' if len(chunk)>1 else '')
        yield dict(locator=prefix+key, text='\n'.join(chunk))


def _xlsx(z):
    main = 'xl/workbook.xml'
    rel = _rels(z, main)
    strings = []
    if 'xl/sharedStrings.xml' in z.namelist():
        strings = [''.join(si.itertext()) for si in ET.fromstring(z.read('xl/sharedStrings.xml'))]
    units = []
    for sheet in ET.fromstring(z.read(main)).findall('./{*}sheets/{*}sheet'):
        kind,part = rel[_rid(sheet)]
        if kind != 'worksheet':
            continue
        rows = []
        for row in ET.fromstring(z.read(part)).iterfind('.//{*}row'):
            cells = []
            for c in row.findall('{*}c'):
                value = c.findtext('{*}v','')
                if c.get('t') == 's':
                    value = strings[int(value)]
                elif c.get('t') == 'inlineStr':
                    value = ''.join(t.text or '' for t in c.iterfind('.//{*}t'))
                formula = c.findtext('{*}f')
                if formula:
                    value += ' [='+formula+']'
                cells.append(c.get('r','')+':'+value)
            if cells:
                rows.append('\t'.join(cells))
        units.extend(_lines(rows, sheet.get('name','')+'!'))
    return units


def index_files(paths, work_dir):
    """Return a serializable index. Write only extracted, hash-named media in work_dir."""
    root = Path(work_dir).resolve()
    root.mkdir(parents=True,exist_ok=True)
    index = {'files':[], 'warnings':[]}
    for path in dict.fromkeys(Path(p).resolve() for p in paths):
        record = {'path': str(path),'sha256': None,'units':[], 'warnings':[]}
        index['files'].append(record)
        warnings = record['warnings']
        ext = path.suffix.lower()
        try:
            if not path.is_file():
                raise FileNotFoundError('Missing source file')
            record['sha256'] = digest(path)
            if ext == '.pdf':
                record['engine'], pages = _pdf(path, warnings)
                for n,t in enumerate(pages,1):
                    record['units'].append(dict(locator=f'p.{n}', text=t))
                    if len(re.sub(r'\s+','',t)) < 10 or t.count('\ufffd') > 3:
                        warnings.append(f'p.{n}: sparse or damaged text. Inspect image and OCR if necessary.')
            elif ext in ('.pptx','.pptm','.potx','.docx','.xlsx'):
                with zipfile.ZipFile(path) as z:
                    if sum(i.file_size for i in z.infolist()) > 1024**3:
                        raise ValueError('Expanded Office file exceeds 1 GiB. Inspect separately.')
                    if ext == '.docx':
                        record['units'] = list(_lines(_text(ET.fromstring(z.read('word/document.xml'))).splitlines()))
                        record['scope'] = 'document body paragraphs and tables only'
                    elif ext == '.xlsx':
                        record['units'] = _xlsx(z)
                        record['scope'] = 'raw cell values and formulas, L counts nonempty rows. Check number formats and cached values.'
                    else:
                        if (root/'media').is_symlink():
                            raise ValueError('Unsafe media directory')
                        record['units'] = _pptx(z, root/'media', warnings)
                        record['scope'] = 'slide text, notes, chart caches, original media. Inspect grouping, crop, visual order, and hidden slides separately.'
            elif ext in ('.txt','.md','.rst','.csv','.tsv','.json','.jsonl','.tex','.yaml','.yml','.xml'):
                record['units'] = list(_lines(path.read_text(encoding='utf-8-sig').splitlines()))
            elif ext in ('.png','.jpg','.jpeg','.webp','.tif','.tiff','.svg','.emf','.wmf','.gif','.bmp'):
                record['units'] = [dict(locator='image',text='', visual_only=True)]
                record['scope'] = 'visual only. Verify image content against a cited caption/data source.'
            else:
                warnings.append('Unsupported input. Inspect or convert a copy.')
            if not record['units'] and not warnings:
                warnings.append('No readable material.')
        except Exception as exc:
            warnings.append(f'{type(exc).__name__}: {exc}')
        index['warnings'].extend(f'{path.name}: {w}' for w in warnings)
    return index


def _lookup(index, name):
    if not name:
        return None
    matches = [f for f in index['files'] if f['path'] == name or Path(f['path']).name == name]
    return matches[0] if len(matches) == 1 else None


def _norm(s):
    return unicodedata.normalize('NFKC',str(s)).replace('−','-').replace('\u00ad','')


def _compact(s):
    return re.sub(r'\s+', '', _norm(s))


# Avoid treating supporting page/figure numbers, headings and [1] citations as results.
REF = re.compile(r'(?i)(\bfig(?:ure)?\.?|\btab(?:le)?\.?|图|表)\s*([sS]?\d+(?:[.-]\d+)*[a-z]?)')
NUM = re.compile(r'(?<![a-zA-Z\d])(?:[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?|[+-]?\.\d+)(?:[Ee][+-]?\d+)?(?:[ \t]*[%‰])?')


def _numbers(s):
    s = REF.sub(' ',_norm(s))
    s = re.sub(r'(?i)\bpp?\.\s*\d+(?:[-–]\d+)?|\[\d+(?:[,–-]\d+)*\]', ' ', s)
    return {re.sub(r'[\s,]','',n) for n in NUM.findall(s)}


def _equal_numeric(value):
    """Normalize trailing zeros for display comparisons without rounding or changing units."""
    return Decimal(value.rstrip('%‰')), value[-1] if value.endswith(('%','‰')) else ''


def _difference(values, quoted):
    keys = {_equal_numeric(v) for v in quoted}
    return {v for v in values if _equal_numeric(v) not in keys}


def _anchor(text, quote):
    # Keep numeric boundaries. "1.2%" cannot be quoted from "11.2%" or "-1.2%".
    norm = _norm(text)
    offsets = [i for i,c in enumerate(norm) if not c.isspace()]
    haystack, needle = _compact(norm), _compact(quote)
    found = []
    start = haystack.find(needle)
    while start >= 0:
        left = norm[max(0,offsets[start]-3):offsets[start]]
        right = norm[offsets[start+len(needle)-1]+1:][:3]
        cut_left = needle[0].isdigit() and re.search(r'[\d.+-]$',left)
        cut_right = needle[-1].isdigit() and re.match(r'(\d|[.,]\d|[%‰])',right)
        # A table's neighboring cells "1  2" must not become a single quoted "12".
        span = norm[offsets[start]:offsets[start+len(needle)-1]+1]
        split = lambda s: re.findall(r'(?<=[0-9])\s+(?=[0-9])',s)
        if not (cut_left or cut_right) and len(split(span))==len(split(_norm(quote))):
            found.append(start)
        start = haystack.find(needle,start+1)
    return found


def _chart_rows(data, quotes, warnings):
    """Flag row swaps when a category occurs in exactly one simple cited data row."""
    labels = data.get('categories') or []
    units = _compact(data.get('unit',''))
    suffix = '%' if '%' in units else '‰' if '‰' in units else ''
    rows = [r.strip() for r in re.split('[;；\n]',quotes) if r.strip()]
    points = []
    for series in data.get('series',[]):
        if len(series.get('values',[])) != len(labels):
            warnings.append('Chart categories and series differ in length.')
        for key, value in zip(labels,series.get('values') or []):
            if value is None:
                continue
            rendered = str(value)+suffix
            related = [r for r in rows if _compact(r).startswith(_compact(key)) and
                       re.match(r'[\s,|:：=\t]',r[len(str(key)):])]
            state = 'manual'
            if len(related) == 1:
                cells = _numbers(related[0][len(str(key)):])
                if cells:
                    state = 'mismatch' if _difference(_numbers(rendered),cells) else 'value_present'
                    if state == 'mismatch':
                        warnings.append(f'Chart row {key}: verify {series.get("name","")} {rendered} against the quoted row.')
            points.append(dict(category=key,series=series.get('name',''),value=rendered,row_check=state))
    return points


def _refs(s):
    return {('Fig.' if k.lower().startswith('f') or k=='图' else 'Table ')+v.lower()
            for k,v in REF.findall(_norm(s))}


def verify(index, slides):
    """Literal checks and discrepancy candidates. Never infer entailment or certify data."""
    report = {'pages':[], 'warnings':[], 'scope':'Literal source anchoring, number and figure review flags. Inspect claim meaning, units, panels and uncertainty manually.'}
    stale = set()
    for rec in index['files']:
        if not rec.get('sha256'):
            continue
        try:
            changed = not Path(rec['path']).is_file() or digest(rec['path']) != rec['sha256']
        except OSError:
            changed = True
        if changed:
            stale.add(rec['path'])
            report['warnings'].append('Source missing or changed since indexing: '+rec['path'])
    for n, slide in enumerate(slides,1):
        warnings, checks, grounded = [], [], []
        contents = [slide.get(k,'') for k in ('title','subtitle','notes','claim')]
        body = slide.get('body') or []
        contents += [body] if isinstance(body,str) else body
        contents += [v for row in slide.get('table') or [] for v in row]
        figure = slide.get('figure') or {}
        figures = [figure] if figure else slide.get('figures',[])
        contents.extend(f.get('caption','') for f in figures)
        data = slide.get('chart') or {}
        donor = slide.get('chart_from') or {}
        contents += [donor.get('caption',''),data.get('caption',''),data.get('unit','')]
        contents += data.get('categories') or []
        contents += [s.get('name','') for s in data.get('series',[])]
        if (data or donor) and not (data.get('caption') or donor.get('caption')):
            warnings.append('Missing chart caption.')
        if not slide.get('evidence'):
            warnings.append('No page evidence.')
        for i,e in enumerate(slide.get('evidence') or [],1):
            if not isinstance(e,dict):
                warnings.append(f'Evidence {i}: expected an object.')
                continue
            name, loc = str(e.get('file') or ''), str(e.get('locator') or '')
            quote, claim = str(e.get('quote') or '').strip(), str(e.get('claim') or '').strip()
            check = dict(file=name,locator=loc,claim=claim,quote=quote,matched=False)
            checks.append(check)
            rec = _lookup(index,name)
            if not claim:
                warnings.append(f'Evidence {i}: missing claim.')
            if not rec or not rec.get('sha256'):
                warnings.append(f'Evidence {i}: file missing or ambiguous: {name}')
                continue
            check['sha256'] = rec['sha256']
            if rec['path'] in stale:
                warnings.append(f'Evidence {i}: rebuild stale index for {name}')
                continue
            unit = next((u for u in rec['units'] if u['locator']==loc), None)
            if not unit:
                warnings.append(f'Evidence {i}: locator not found: {name} {loc}')
                continue
            if not _compact(quote):
                warnings.append(f'Evidence {i}: no quote. Inspect {name} {loc} directly.')
                continue
            fields = [('text',unit['text']),('notes',unit.get('notes',''))]
            for chart in unit.get('charts',[]):
                fields.append((chart['part'],chart['text']))
                fields.append((chart['part']+'#cache',chart.get('rows','')))
            for field, text in fields:
                matches = _anchor(text,quote)
                if not matches:
                    continue
                check.update(matched=True,field=field,normalized_offset=matches[0],occurrences=len(matches))
                grounded.append(quote)
                if len(_compact(quote)) < 4 or check['occurrences'] > 1:
                    warnings.append(f'Evidence {i}: short or repeated quote. Add identifying context.')
                break
            if not check['matched']:
                warnings.append(f'Evidence {i}: quote not found in {name} {loc}.')
            elif claim:
                for label, scan in (('numbers',_numbers),('references',_refs)):
                    delta = _difference(scan(claim),scan(quote)) if scan is _numbers else scan(claim)-scan(quote)
                    if delta:
                        check['review_'+label] = sorted(delta)
                        warnings.append(f'Evidence {i}: check {label} against its quote: '+', '.join(sorted(delta)))
        # Do not count the source footer as scientific text. Check it for figure IDs.
        quotes = '\n'.join(grounded)
        points = _chart_rows(data,quotes,warnings)
        contents.extend(p['value'] for p in points)
        visible = '\n'.join(str(x) for x in contents if x is not None)
        numbers = sorted(_difference(_numbers(visible), _numbers(quotes)))
        refs = sorted(_refs(visible+'\n'+str(slide.get('source','')))-_refs(quotes))
        if numbers:
            warnings.append('Numbers not found in matched quotes: '+', '.join(numbers))
        if refs:
            warnings.append('Figure/table IDs not found in matched quotes: '+', '.join(refs))
        details = []
        for figure in figures:
            if figure and not figure.get('caption'):
                warnings.append('Missing figure caption.')
            image_info = {}
            if figure.get('path'):
                try:
                    path = Path(figure['path'])
                    if not path.is_file():
                        raise FileNotFoundError('Figure file missing')
                    image_info['sha256'] = digest(path)
                    meta = Path(str(path)+'.json')
                    if meta.is_file():
                        info = json.loads(meta.read_text('utf8'))
                        if 'crop_ltrb' in info and 'image_sha256' in info:
                            image_info['crop'] = info
                            if image_info['sha256'] != info['image_sha256']:
                                warnings.append('Figure changed since PDF crop.')
                            if not any(c.get('sha256') == info.get('sha256') and c['locator'] == info.get('locator') for c in checks):
                                warnings.append('Crop page is not cited in this slide.')
                except Exception as exc:
                    warnings.append('Image verification: '+str(exc))
            details.append(image_info)
        image_info = details[0] if details else {}
        report['pages'].append(dict(page=n,checks=checks,warnings=warnings,figure=image_info,figures=details,chart_points=points,
                                    review_numbers=numbers,review_references=refs))
        report['warnings'].extend(f'slide {n}: {msg}' for msg in warnings)
    return report


def crop(file, page, left, top, right, bottom, dest, dpi=180):
    """Render a normalized visual rectangle from an uncropped physical PDF page."""
    src, dest = Path(file).resolve(), Path(dest).absolute()
    if dest.suffix.lower() != '.png' or dest==src:
        raise ValueError('Choose a separate .png destination.')
    if page < 1 or not (0 <= left < right <= 1 and 0 <= top < bottom <= 1) or not 36 <= dpi <= 450:
        raise ValueError('Expected a one-based page, normalized L T R B and 36..450 dpi')
    meta = Path(str(dest)+'.json')
    if dest.is_symlink() or meta.is_symlink():
        raise ValueError('Refusing to write through symlink')
    dest.parent.mkdir(parents=True, exist_ok=True)
    if shutil.which('pdftoppm'):
        with tempfile.TemporaryDirectory(dir=dest.parent) as tmp:
            prefix = str(Path(tmp)/'page')
            def render(*extra):
                p = subprocess.run(['pdftoppm','-cropbox','-f',str(page),'-l',str(page),
                                    '-singlefile','-png','-r',str(dpi),*extra,str(src),prefix],
                                   capture_output=True,timeout=70)
                if p.returncode:
                    raise RuntimeError(p.stderr.decode('utf8','replace')[:400])
            render()
            png = Path(prefix+'.png')
            with png.open('rb') as stream:
                w,h = struct.unpack('>II',stream.read(24)[16:24])
            l,t,r,b = round(left*w),round(top*h),round(right*w),round(bottom*h)
            if l>=r or t>=b:
                raise ValueError('Selected crop smaller than one pixel')
            try:
                from PIL import Image
                with Image.open(png) as im:
                    im.crop((l,t,r,b)).save(dest,format='PNG')
                engine = 'pdftoppm + Pillow'
            except ImportError:
                render('-x',str(l),'-y',str(t),'-W',str(r-l),'-H',str(b-t))
                shutil.copyfile(png,dest)
                engine = 'pdftoppm'
    else:
        try:
            import pymupdf as fitz
        except ImportError:
            import fitz
        with fitz.open(str(src)) as doc:
            pg = doc[page-1]
            width,height = pg.rect.width,pg.rect.height
            clip = fitz.Rect(left*width,top*height,right*width,bottom*height)
            pg.get_pixmap(matrix=fitz.Matrix(dpi/72,dpi/72),clip=clip).save(str(dest))
            engine = 'PyMuPDF'
    record = dict(source=str(src),sha256=digest(src),locator=f'p.{page}',dpi=dpi,engine=engine,
                  crop_ltrb=[left,top,right,bottom],image_sha256=digest(dest))
    meta.write_text(json.dumps(record,ensure_ascii=False,indent=2)+'\n',encoding='utf8')
    return record


def main():
    p = argparse.ArgumentParser(description=__doc__)
    commands = p.add_subparsers(dest='cmd',required=True)
    a = commands.add_parser('index',help='write sources.json and extract slide images')
    a.add_argument('work')
    a.add_argument('files',nargs='+')
    a = commands.add_parser('show',help='print units by exact locator, or all if omitted')
    a.add_argument('index')
    a.add_argument('file')
    a.add_argument('locators',nargs='*')
    a = commands.add_parser('crop',help='crop a PDF page, coordinates from top left in [0,1]')
    a.add_argument('file')
    a.add_argument('page',type=int)
    for key in ('left','top','right','bottom'):
        a.add_argument(key,type=float)
    a.add_argument('dest')
    a.add_argument('--dpi',type=int,default=180)
    a = commands.add_parser('verify',help='verify a plan against sources.json')
    a.add_argument('index')
    a.add_argument('plan')
    args = p.parse_args()
    if args.cmd=='index':
        data=index_files(args.files,args.work)
        output=Path(args.work)/'sources.json'
        if output.is_symlink() or output.resolve() in {Path(f).resolve() for f in args.files}:
            p.error('Choose a dedicated working directory.')
        output.write_text(json.dumps(data,ensure_ascii=False,indent=2)+'\n',encoding='utf8')
        result={'index':str(output),'units':{f['path']:len(f['units']) for f in data['files']},'warnings':data['warnings']}
    elif args.cmd=='crop':
        result=crop(args.file,args.page,args.left,args.top,args.right,args.bottom,args.dest,args.dpi)
    elif args.cmd=='verify':
        data=json.loads(Path(args.index).read_text('utf8'))
        plan=json.loads(Path(args.plan).read_text('utf8'))
        result=verify(data,plan['slides'] if isinstance(plan,dict) else plan)
    else:
        rec=_lookup(json.loads(Path(args.index).read_text('utf8')),args.file)
        if not rec:
            p.error('File missing or ambiguous. Pass its absolute path from the index.')
        missing=set(args.locators)-{u['locator'] for u in rec['units']}
        if missing:
            p.error('Unknown locator(s): '+', '.join(sorted(missing)))
        result=[u for u in rec['units'] if not args.locators or u['locator'] in args.locators]
    print(json.dumps(result,ensure_ascii=False,indent=2))


if __name__ == '__main__':
    main()
