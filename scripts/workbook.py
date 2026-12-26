"""Reconcile native chart caches with the cells actually linked in the PPTX.

Reads ordinary A1 ranges only. Never opens linked files or recalculates formulas.
"""
from decimal import Decimal, InvalidOperation
from hashlib import sha256
from io import BytesIO
from pathlib import PurePosixPath
from urllib.parse import unquote
from zipfile import ZipFile
import posixpath
import re
import xml.etree.ElementTree as ET

R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
C = '{http://schemas.openxmlformats.org/drawingml/2006/chart}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
MAX_POINTS = 100000
FIELDS = ('tx', 'cat', 'val', 'xVal', 'yVal', 'bubbleSize')


def links(z, part):
    """Resolve internal relationships relative to their owning part."""
    here = PurePosixPath(part)
    rels = str(here.parent / '_rels' / (here.name + '.rels'))
    result = {}
    if rels not in z.NameToInfo:
        return result
    for r in ET.fromstring(z.read(rels)):
        if r.get('TargetMode', 'Internal') != 'Internal':
            continue
        target = unquote(r.get('Target', '').split('#')[0])
        name = posixpath.normpath(posixpath.join(str(here.parent), target)).lstrip('/')
        if name.startswith('../'):
            continue
        result[r.get('Id')] = (r.get('Type', '').rsplit('/', 1)[-1], name)
    return result


def _column(n):
    label = ''
    while n:
        n, i = divmod(n - 1, 26)
        label = chr(65 + i) + label
    return label


def _addresses(formula):
    if '!' not in formula:
        raise ValueError('named or calculated range')
    sheet, addr = formula.lstrip('=').rsplit('!', 1)
    sheet = sheet.strip("'").replace("''", "'")
    if not sheet or '[' in sheet or ']' in sheet:
        raise ValueError('workbook-qualified or external range')

    def rc(cell):
        m = re.fullmatch(r'\$?([A-Z]{1,3})\$?([1-9]\d{0,6})', cell.upper())
        if not m:
            raise ValueError('unsupported cell reference')
        col = 0
        for ch in m[1]:
            col = col * 26 + ord(ch) - 64
        return int(m[2]), col

    start, _, end = addr.partition(':')
    top, left = rc(start)
    bottom, right = rc(end or start)
    if bottom < top or right < left or (bottom != top and right != left):
        raise ValueError('need an ordered row or column')
    if max(bottom - top, right - left) >= MAX_POINTS:
        raise ValueError('range too long')
    return sheet, [_column(col) + str(row) for row in range(top, bottom + 1)
                   for col in range(left, right + 1)]


def _read_book(data, needed):
    sheets = {}
    text = lambda e: ''.join(t.text or '' for t in e.iterfind('.//{*}t'))
    with ZipFile(BytesIO(data)) as z:
        if sum(i.file_size for i in z.infolist()) > 256 * 1024**2:
            raise ValueError('workbook exceeds 256 MiB uncompressed')
        wb = 'xl/workbook.xml'
        rel = links(z, wb)
        strings = []
        shared = next((part for typ, part in rel.values() if typ == 'sharedStrings'), None)
        if shared:
            strings = [text(si) for si in ET.fromstring(z.read(shared)).findall('{*}si')]
        for item in ET.fromstring(z.read(wb)).findall('{*}sheets/{*}sheet'):
            sheet = item.get('name')
            if sheet not in needed:
                continue
            kind, part = rel[item.get(R + 'id')]
            if kind != 'worksheet':
                raise ValueError('chart source is not a worksheet')
            cells = sheets[sheet] = {}
            for cell in ET.fromstring(z.read(part)).iterfind('.//{*}row/{*}c'):
                key = cell.get('r', '').upper()
                if key not in needed[sheet]:
                    continue
                if key in cells:
                    raise ValueError('duplicate workbook cell ' + key)
                kind = cell.get('t', 'n')
                val = cell.findtext('{*}v')
                if kind == 's':
                    val = strings[int(val)]
                elif kind == 'inlineStr':
                    val = text(cell)
                elif kind == 'e':
                    raise ValueError('error cell ' + key)
                cells[key] = (val, cell.find('{*}f') is not None)
    return sheets


def _equal(x, y, numeric):
    if x in (None, '') or y in (None, ''):
        return x in (None, '') and y in (None, '')
    if numeric:
        try:
            return Decimal(str(x)) == Decimal(str(y))
        except InvalidOperation:
            return False
    return str(x) == str(y)


def _series(root, result, warn):
    ranges, needed = [], {}
    for i, series in enumerate(root.iter(C + 'ser'), 1):
        stored = {}
        result['series'].append(stored)
        for field in FIELDS:
            node = series.find(C + field)
            if node is None:
                continue
            literal = node.find(C + 'v')
            if literal is not None:
                stored[field] = [literal.text]
                continue
            ref = next(iter(node), None)
            if ref is None:
                warn(f'empty series {i}/{field}')
                continue
            formula = ref.findtext(C + 'f')
            cache = next((e for e in ref if e.tag in (C+'numCache', C+'strCache')), None)
            if ref.tag in (C + 'numLit', C + 'strLit'):
                cache = ref
            if cache is None:
                warn(f'unreadable/multilevel chart cache series {i}/{field}')
                continue
            count = cache.find(C + 'ptCount')
            pts = {}
            for pt in cache.findall(C + 'pt'):
                k = int(pt.get('idx'))
                if k < 0 or k in pts:
                    raise ValueError('invalid point index')
                pts[k] = pt.findtext(C + 'v')
            n = int(count.get('val')) if count is not None else max(pts, default=-1) + 1
            if n > MAX_POINTS or n < 0 or any(k >= n for k in pts):
                raise ValueError('invalid point count')
            stored[field] = [pts.get(k) for k in range(n)]
            if not formula:
                if field != 'tx':
                    warn(f'no editable worksheet link for series {i}/{field}')
                continue
            try:
                sheet, addresses = _addresses(formula)
            except ValueError as exc:
                warn(f'cannot verify {formula}: {exc}')
                continue
            if len(addresses) != n:
                warn(f'range length differs from cache {formula} ({len(addresses)} vs {n})')
            needed.setdefault(sheet, set()).update(addresses)
            ranges.append((i, field, formula, sheet, addresses, stored[field],
                           cache.tag == C+'numCache'))
        if not stored.get('val') and not stored.get('yVal'):
            warn(f'missing numeric data for series {i}')
    if not result['series']:
        warn('chart has no readable series')
    return ranges, needed


def chart(z, part):
    """Return the cached data and the independently checked workbook ranges."""
    xml = z.read(part)
    root = ET.fromstring(xml)
    result = dict(part=part, chart_sha256=sha256(xml).hexdigest(),
                  series=[], axes=[], ranges=[], warnings=[])
    warn = result['warnings'].append
    for axis in root.iter(C + 'valAx'):
        title = axis.find(C + 'title')
        if title is not None:
            result['axes'].append(''.join(t.text or '' for t in title.iter(A + 't')))
    ranges, needed = _series(root, result, warn)
    ext = root.find(C + 'externalData')
    rel = links(z, part).get(ext.get(R+'id')) if ext is not None else None
    if not rel or rel[0] != 'package':
        warn('embedded chart workbook missing or linked externally')
        return result
    try:
        data = z.read(rel[1])
        result.update(workbook=rel[1], workbook_sha256=sha256(data).hexdigest())
        book = _read_book(data, needed)
    except Exception as exc:
        warn('cannot read embedded workbook: ' + str(exc))
        return result
    for i, field, formula, sheet, addresses, values, numeric in ranges:
        detail = dict(series=i, field=field, formula=formula, compared=0, mismatch_count=0,
                      mismatches=[], formula_cells=[])
        result['ranges'].append(detail)
        if sheet not in book:
            warn('missing sheet ' + sheet)
            continue
        for key, value in zip(addresses, values):
            actual, is_formula = book[sheet].get(key, (None, False))
            detail['compared'] += 1
            if is_formula:
                detail['formula_cells'].append(key)
            if not _equal(value, actual, numeric):
                detail['mismatch_count'] += 1
                if len(detail['mismatches']) < 10:
                    detail['mismatches'].append(dict(cell=key, cache=value, workbook=actual))
        if detail['formula_cells']:
            warn(f'{formula}: verify formula results, spreadsheet not recalculated')
        if detail['mismatch_count']:
            first = detail['mismatches'][0]
            warn(f"chart cache/workbook mismatch series {i}/{field} {sheet}!{first['cell']}: "
                 f"{first['cache']} vs {first['workbook']} ({detail['mismatch_count']} mismatch)")
    return result


def compare_plan(record, planned):
    """Check the finished chart against the plan, including missing points and labels."""
    labels = list(map(str, planned.get('categories', [])))
    series = planned.get('series', [])
    if len(series) != len(record['series']):
        yield 'native chart series count differs from plan'
    for i, (actual, spec) in enumerate(zip(record['series'], series), 1):
        for field, expected in [('tx', [str(spec.get('name', ''))]), ('cat', labels),
                                ('val', spec.get('values', []))]:
            values = actual.get(field, [])
            if len(values) != len(expected) or any(not _equal(v, e, field == 'val')
                                                   for v, e in zip(values, expected)):
                yield f'chart series {i}/{field} differs from plan'
    if planned.get('unit') and str(planned['unit']).strip() not in record['axes']:
        yield 'chart unit differs from plan'
