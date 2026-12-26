"""Minimal text-only edits in an existing, unencrypted Transitional PPTX.

The manifest uses display order, one-based. Locate every replacement in the
original, then apply disjoint patches to the raw XML character data. Verify
every decompressed ZIP member, including those with no planned change.
"""
from copy import copy
from hashlib import sha256
from pathlib import Path
import os
import re
import tempfile
import xml.etree.ElementTree as ET
from xml.parsers import expat
from xml.sax.saxutils import escape
from zipfile import ZipFile
from workbook import links, A, R

P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
MAIN = 'ppt/presentation.xml'


def _text_ranges(xml, root):
    """Map each a:t to the exact byte range of its text, including XML entities."""
    xml.decode('utf-8-sig')
    parser = expat.ParserCreate('UTF-8', namespace_separator='}')
    offsets = []

    def begin(tag, attrs):
        if tag == (A+'t')[1:]:
            offsets.append([None, None])

    def chars(value):
        if offsets and offsets[-1][1] is None and offsets[-1][0] is None:
            offsets[-1][0] = parser.CurrentByteIndex

    def end(tag):
        if tag == (A+'t')[1:]:
            offsets[-1][1] = parser.CurrentByteIndex

    parser.StartElementHandler = begin
    parser.CharacterDataHandler = chars
    parser.EndElementHandler = end
    parser.Parse(xml, True)
    nodes = list(root.iter(A+'t'))
    if len(nodes) != len(offsets):
        raise ValueError('native: text index mismatch')
    result = {}
    for node, (start, stop) in zip(nodes, offsets):
        if not node.text:
            continue
        raw = xml[start:stop].decode('utf-8')
        if '<' in raw or raw.startswith('<![CDATA['):
            raise ValueError('native: unsupported markup inside text')
        boundaries = [start]
        for token in re.finditer(r'&[^;]+;|\r\n|.', raw, re.S):
            boundaries.append(boundaries[-1]+len(token[0].encode('utf-8')))
        if len(boundaries) != len(node.text)+1 or boundaries[-1] != stop:
            raise ValueError('native: unsupported character encoding')
        result[node] = boundaries
    return result


def _segments(xml, notes):
    # No cross-paragraph, field, line-break or table edits.
    if b'<!DOCTYPE' in xml or b'<![CDATA[' in xml or b'\x00' in xml:
        raise ValueError('native: unsupported XML declaration or CDATA')
    root = ET.fromstring(xml)
    if root.tag != P+('notes' if notes else 'sld'):
        raise ValueError('native: wrong XML target for requested edit')
    spans = _text_ranges(xml, root)
    for shape in root.iter(P+'sp'):
        nv = shape.find('./'+P+'nvSpPr/'+P+'cNvPr')
        ph = shape.find('./'+P+'nvSpPr/'+P+'nvPr/'+P+'ph')
        role = ph.get('type') if ph is not None else None
        if nv is None or role in ('dt','sldNum','ftr','hdr','sldImg'):
            continue
        if notes and role != 'body':
            continue
        if nv.get('hidden') in ('1','true'):
            continue
        for para in shape.findall('./'+P+'txBody/'+A+'p'):
            chunk = []
            for run in para:
                t = run.find(A+'t') if run.tag == A+'r' else None
                if t is not None and t in spans:
                    chunk.append((t.text, spans[t]))
                elif run.tag != A+'r' and chunk:
                    yield nv.get('id'), chunk
                    chunk = []
            if chunk:
                yield nv.get('id'), chunk


def _patch(xml, edits, notes):
    segments = list(_segments(xml, notes))
    operations, records = [], []
    for edit in edits:
        before, after = edit.get('before'), edit.get('after')
        if not isinstance(before,str) or not before.strip() or not isinstance(after,str):
            raise ValueError('native: supply a nonblank before and a string after')
        if before == after or re.search(r'[\x00-\x1f]',before+after):
            raise ValueError('native: unchanged or multiline text, specify one actual edit')
        expected_id = edit.get('shape_id')
        hits = []
        for shape_id, chunk in segments:
            if expected_id is not None and str(expected_id) != shape_id:
                continue
            value = ''.join(t for t,_ in chunk)
            at = value.find(before)
            while at >= 0:
                hits.append((shape_id,chunk,at))
                at = value.find(before,at+1)
        if len(hits) != 1:
            raise ValueError(f'native: {len(hits)} matches for {before[:80]!r}, require one, check shape_id')
        shape_id,chunk,offset = hits[0]
        end = offset + len(before)
        cursor = 0
        count = 0
        for text, boundaries in chunk:
            a = max(0,offset-cursor)
            b = min(len(text),end-cursor)
            if a < b:
                replacement = escape(after).encode('utf-8') if count == 0 else b''
                operations.append((boundaries[a],boundaries[b],replacement))
                count += 1
            cursor += len(text)
        records.append(dict(shape_id=shape_id,before=before,after=after,runs=count,
                            part='notes' if notes else 'slide'))
    result = bytearray()
    cursor = 0
    for a,b,replacement in sorted(operations):
        if a < cursor:
            raise ValueError('native: overlapping edits in original text')
        result.extend(xml[cursor:a])
        result.extend(replacement)
        cursor = b
    result.extend(xml[cursor:])
    ET.fromstring(result)
    return bytes(result), records


def _expect(z, slides):
    if len(z.namelist()) != len(z.NameToInfo):
        raise ValueError('native: duplicate ZIP members')
    if any(x.lower().endswith('vbaproject.bin') or x.lower().startswith('_xmlsignatures/') for x in z.namelist()):
        raise ValueError('native: use an unsigned, macro-free original')
    parts = links(z,MAIN)
    ids = ET.fromstring(z.read(MAIN)).findall('./'+P+'sldIdLst/'+P+'sldId')
    if len(ids) != len(slides) or not slides:
        raise ValueError('native: require one entry per original page, in order')
    changed, rows, seen, note_owners = {}, [], set(), set()
    for n,(item,spec) in enumerate(zip(ids,slides),1):
        if spec.get('from_pages',[n]) != [n]:
            raise ValueError(f'native: page {n} must retain its original index')
        kind, slide = parts[item.get(R+'id')]
        if kind != 'slide' or slide in seen:
            raise ValueError('native: invalid slide roster')
        seen.add(slide)
        rel = links(z,slide)
        for typ,target in rel.values():
            if typ=='notesSlide':
                if target in note_owners:
                    raise ValueError('native: shared notes part')
                note_owners.add(target)
        row = dict(page=n,mode='native',part=slide,boxes=[],warnings=[],adjustments=[],parts=[])
        rows.append(row)
        edits = spec.get('edits',[])
        if not isinstance(edits,list) or any(not isinstance(e,dict) or e.get('part','slide') not in ('slide','notes') for e in edits):
            raise ValueError(f'native: page {n} edits require slide or notes')
        for mode in ('slide','notes'):
            selected = [e for e in edits if e.get('part','slide') == mode]
            if not selected:
                continue
            candidates = [slide] if mode == 'slide' else [p for t,p in rel.values() if t=='notesSlide']
            if len(candidates) != 1 or candidates[0] in changed:
                raise ValueError(f'native: page {n} missing or shared {mode} part')
            name = candidates[0]
            xml = z.read(name)
            try:
                patched, records = _patch(xml,selected,mode=='notes')
            except ValueError as exc:
                raise ValueError(f'page {n}, {mode}: {exc}') from exc
            changed[name] = patched
            row['parts'].append(dict(part=name,before_sha256=sha256(xml).hexdigest(),after_sha256=sha256(patched).hexdigest()))
            row['adjustments'].extend(records)
            if any(r['runs']>1 for r in records):
                row['warnings'].append('native: replacement spans runs; verify first-run styling on the rendered page')
    return changed, rows


def build(template,slides,dest,style=None):
    """Write only after every replacement in every part has a unique match."""
    src,path = Path(template),Path(dest)
    if src.resolve()==path.resolve() or (path.exists() and src.samefile(path)):
        raise ValueError('native: destination would replace the original')
    with ZipFile(src) as z:
        changed, rows = _expect(z,slides)
        path.parent.mkdir(exist_ok=True,parents=True)
        with tempfile.TemporaryDirectory(dir=path.parent) as work:
            temp = Path(work)/'edited.pptx'
            with ZipFile(temp,'w') as out:
                out.comment = z.comment
                for item in z.infolist():
                    name = item.filename
                    out.writestr(copy(item),changed[name] if name in changed else z.read(item))
            os.replace(temp,path)
    return rows


def audit(template,dest,slides,style=None):
    """Rebuild the expected byte changes from the original. Read all final members."""
    result = dict(warnings=[],pages=[],edited_parts=[],unchanged_parts=0)
    try:
        with ZipFile(template) as original, ZipFile(dest) as written:
            expected, rows = _expect(original,slides)
            result['pages'] = rows
            result['edited_parts'] = sorted(expected)
            for row in rows:
                result['warnings'].extend(f"page {row['page']}: {s}" for s in row['warnings'])
            if original.namelist()!=written.namelist() or original.comment!=written.comment:
                result['warnings'].append('native: package member list or comment changed')
            for name in original.namelist():
                data = expected[name] if name in expected else original.read(name)
                if name not in written.NameToInfo or written.read(name)!=data:
                    result['warnings'].append('native: unexpected package change: '+name)
                elif name not in expected:
                    result['unchanged_parts'] += 1
    except Exception as exc:
        result['warnings'].append('native verification incomplete: '+str(exc))
    return result
