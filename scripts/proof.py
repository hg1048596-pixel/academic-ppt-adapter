"""Inspect the saved presentation, render it in Office, then compare each PDF page.
No authoring library or network required. Geometry is in points, pages are 1-based.
"""
import hashlib
import typography
from visual import collision, measured, static_marks
from io import BytesIO
import os
import posixpath as pp
import re
import shutil
import subprocess
import tempfile
import unicodedata
import xml.etree.ElementTree as ET
from collections import defaultdict
from pathlib import Path
from urllib.parse import unquote
from zipfile import ZipFile

NS = dict(p="http://schemas.openxmlformats.org/presentationml/2006/main",
          a="http://schemas.openxmlformats.org/drawingml/2006/main",
          c="http://schemas.openxmlformats.org/drawingml/2006/chart",
          r="http://schemas.openxmlformats.org/officeDocument/2006/relationships")
RID = "{%s}id" % NS["r"]
PRES = "ppt/presentation.xml"


def _digest(b):
    return hashlib.sha256(b).hexdigest()


def _clean(s):
    # Ignore layout whitespace, not minus signs, decimal points, or units.
    s = unicodedata.normalize("NFKC", str(s))
    return re.sub(r"[\s\u200b\u00ad\ufeff]+", "", s).replace("−", "-")


def _text(root):
    return "".join(t.text or "" for t in root.iterfind(".//a:t", NS))


def _rels(z, part):
    key = pp.join(pp.dirname(part), "_rels", pp.basename(part) + ".rels")
    if key not in z.NameToInfo:
        return {}
    return {r.get("Id"): (r.get("Type", "").split("/")[-1],
                           pp.normpath(pp.join(pp.dirname(part), unquote(r.get("Target", "")))).lstrip("/"))
            for r in ET.fromstring(z.read(key)) if r.get("TargetMode") != "External"}


def _first(z, part, rel):
    return next((path for kind, path in _rels(z, part).values() if kind == rel), None)


def _ph(shape):
    return shape.find("./*/p:nvPr/p:ph", NS)


def _box(shape):
    # graphicFrame uses p:xfrm; text and pictures use a:xfrm.
    if shape is None:
        return None
    for k in ("p:spPr/a:xfrm", "p:xfrm"):
        x = shape.find(k, NS)
        if x is not None:
            o, e = x.find("a:off", NS), x.find("a:ext", NS)
            if o is not None and e is not None:
                return [round(int(v) / 12700, 2) for v in
                        (o.get("x"), o.get("y"), e.get("cx"), e.get("cy"))]
    return None


def _placeholders(root):
    return {ph.get("idx", "0"): shape for shape in root.findall("p:cSld/p:spTree/*", NS)
            for ph in [_ph(shape)] if ph is not None}


def _overlap(a, b):
    x, y, w, h = a
    u, v, r, s = b
    dx, dy = min(x+w, u+r)-max(x, u), min(y+h, v+s)-max(y, v)
    return dx > 2 and dy > 2 and dx*dy > 0.04*min(w*h, r*s)


def _expected(plan):
    for field in ("title", "subtitle", "source"):
        if plan.get(field):
            yield field, str(plan[field])
    body = plan.get("body") or []
    for i, line in enumerate([body] if isinstance(body, str) else body, 1):
        yield "body.%d" % i, str(line)
    caption = (plan.get("figure") or plan.get("chart_from") or plan.get("chart") or {}).get("caption")
    if caption:
        yield "caption", str(caption)
    for i, fig in enumerate(plan.get("figures") or [], 1):
        if fig.get("caption"):
            yield "caption.%d" % i, str(fig["caption"])
    for i, row in enumerate(plan.get("table") or [], 1):
        for j, value in enumerate(row, 1):
            if str(value).strip():
                yield "cell.%d.%d" % (i, j), str(value)


def _compare(page, plan, text, medium):
    corpus = _clean(text)
    missing = [key for key, value in _expected(plan) if _clean(value) not in corpus]
    page[medium + "_missing"] = missing
    if missing:
        page["warnings"].append(medium + " text unresolved: " + ", ".join(missing[:12]))


def report_members(z, owner, query):
    links = _rels(z, owner)
    return {links[el.get(RID)][1] for el in ET.fromstring(z.read(owner)).findall(query, NS)
            if el.get(RID) in links}


def _check_slide(z, ref, part, plan, page, size, assets, style=None):
    warnings = page["warnings"]
    slide = ET.fromstring(z.read(part))
    layer = _first(z, part, "slideLayout")
    master = _first(z, layer, "slideMaster") if layer else None
    theme = _first(z, master, "theme") if master else None
    if master and master not in report_members(z, PRES, "p:sldMasterIdLst/p:sldMasterId"):
        warnings.append("master absent from presentation roster")
    if master and layer and layer not in report_members(z, master, "p:sldLayoutIdLst/p:sldLayoutId"):
        warnings.append("layout absent from master roster")
    for role, path in [("layout", layer), ("master", master), ("theme", theme)]:
        page[role] = path
        if path and path not in assets:
            raw = z.read(path)
            same = path in ref.NameToInfo and ref.read(path) == raw
            changed = []
            # A byte-identical layout can still point to a replacement master or logo.
            original = _rels(ref, path)
            current = _rels(z, path)
            for key, (typ, target) in original.items():
                if typ in ("slideMaster", "theme", "image") and current.get(key) != (typ, target):
                    changed.append(key)
                elif typ == "image" and target in ref.NameToInfo and (
                        target not in z.NameToInfo or z.read(target) != ref.read(target)):
                    changed.append(target)
            assets[path] = dict(sha256=_digest(raw), identical_to_template=same, changed_links=changed)
            if role == "theme":
                th = ET.fromstring(raw)
                assets[path]["families"] = {k: {f.get("script", f.tag.split("}")[-1]):f.get("typeface")
                    for f in th.findall(".//a:fontScheme/a:"+k+"/*", NS)
                    if f.get("typeface") and f.get("script") in (None,"Hans","Hant","Jpan","Hang")}
                    for k in ("majorFont", "minorFont")}
        if not path or not assets[path]["identical_to_template"] or assets[path]["changed_links"]:
            warnings.append(role + " absent or differs from template")
    if plan.get("layout") and layer and not layer.endswith("/slideLayout%s.xml" % plan["layout"]):
        warnings.append("requested layout differs from bound layout")
    if slide.get("show") in ("0", "false"):
        warnings.append("hidden slide")
    if slide.get("showMasterSp") in ("0", "false"):
        warnings.append("master artwork disabled")
    layout_root=ET.fromstring(z.read(layer)) if layer else None
    page['protected']=static_marks(layout_root,size)
    if (master and layout_root is not None and layout_root.get('showMasterSp') not in ('0','false')
            and slide.get('showMasterSp') not in ('0','false')):
        page['protected'].extend(static_marks(ET.fromstring(z.read(master)),size))
    layout_ph = _placeholders(ET.fromstring(z.read(layer))) if layer else {}
    mast_ph = _placeholders(ET.fromstring(z.read(master))) if master else {}
    boxes = page["boxes"] = []
    anchors = page["placeholders"] = []
    fonts = set()
    for font in slide.iter():
        if font.get("typeface") and not font.get("typeface").startswith("+"):
            fonts.add(font.get("typeface"))
    page["explicit_fonts"] = sorted(fonts)
    if slide.find(".//p:grpSp", NS) is not None:
        warnings.append("group transformations need visual review")
    for shape in slide.findall("p:cSld/p:spTree/*", NS):
        kind = shape.tag.split("}")[-1]
        if kind not in ("sp", "pic", "graphicFrame"):
            continue
        label = shape.find("./*/p:cNvPr", NS)
        name = label.get("name", kind) if label is not None else kind
        box, origin = _box(shape), "slide"
        ph = _ph(shape)
        if ph is not None:
            idx = ph.get("idx", "0")
            lp = layout_ph.get(idx)
            typ = _ph(lp).get("type", "obj") if lp is not None else ph.get("type", "obj")
            if any(a["idx"] == idx for a in anchors):
                warnings.append("duplicate placeholder index " + idx)
            anchors.append(dict(idx=idx, type=typ, bound=lp is not None))
            if lp is None:
                warnings.append("unbound placeholder " + idx)
            if not box:
                box, origin = _box(lp), "layout"
            if not box:
                mt = {"ctrTitle": "title", "subTitle": "body", "obj": "body"}.get(typ, typ)
                mp = next((m for m in mast_ph.values() if _ph(m).get("type") == mt), None)
                box, origin = _box(mp), "master"
        if kind == "sp" and not _text(shape).strip():
            continue
        if not box:
            warnings.append("unknown geometry: " + name)
            continue
        x, y, w, h = box
        if min(x, y) < -0.8 or x+w > size[0]+0.8 or y+h > size[1]+0.8 or min(w, h) <= 0:
            warnings.append("outside canvas or degenerate: " + name)
        for other in boxes:
            if _overlap(box, other["pt"]):
                warnings.append("box overlap, inspect: " + name + " / " + other["name"])
        for mark in page['protected']:
            if collision(box,mark['box']):
                warnings.append('box crosses template mark: '+name+' / '+mark['name'])
        record=dict(name=name,kind=kind,pt=box,geometry=origin)
        if kind in ('sp','graphicFrame') and _text(shape):
            record['label']=_text(shape)
            pts=[int(t.get('sz'))/100 for t in shape.findall('.//a:rPr',NS) if t.get('sz')]
            if pts:record['min_xml_pt']=min(pts)
            global_floor=(style or {}).get('min_body_pt')
            floor=(plan.get('style') or {}).get('min_body_pt',global_floor if global_floor is not None else 16)
            if global_floor is not None:floor=max(float(global_floor),float(floor))
            if name=='body' and pts and min(pts)<float(floor)-.01:warnings.append('body XML below minimum')
        boxes.append(record)
    if not any(p["bound"] and p["type"] not in ("dt", "ftr", "sldNum") for p in anchors):
        warnings.append("no bound content/title placeholder; document fallback")
    texts = _text(slide)
    _compare(page, plan, texts, "pptx")
    page["editable_text_shapes"] = len([sp for sp in slide.findall(".//p:sp", NS) if _text(sp).strip()])
    if not page["editable_text_shapes"]:
        warnings.append("no editable text")
    rows = [[_clean(_text(cell)) for cell in tr.findall("a:tc", NS)]
            for tr in slide.findall(".//a:tbl/a:tr", NS)]
    if plan.get("table") and rows != [[_clean(v) for v in row] for row in plan["table"]]:
        warnings.append("native table absent or cell order differs")
    notes = _first(z, part, "notesSlide")
    note_text = ""
    if notes:
        if _first(z, notes, "slide") != part:
            warnings.append("notes back-reference mismatch")
        note_text = _text(ET.fromstring(z.read(notes)))
    page["notes"] = notes
    page["notes_match"] = bool(_clean(plan.get("notes") or "") and
                               _clean(plan["notes"]) in _clean(note_text))
    if not page["notes_match"]:
        warnings.append("speaker notes missing or mismatched")
    links = _rels(z, part)
    charts = page["charts"] = []
    for frame in slide.findall(".//p:graphicFrame", NS):
        node = frame.find("a:graphic/a:graphicData/c:chart", NS)
        if node is None:
            continue
        target = links.get(node.get(RID))
        if not target or target[0] != "chart" or target[1] not in z.NameToInfo:
            warnings.append("native chart relationship missing or external")
            continue
        path = target[1]
        xml = z.read(path)
        root = ET.fromstring(xml)
        chart = dict(part=path, sha256=_digest(xml), workbook=None, box=_box(frame),
                     expected=typography.labels(root, NS))
        charts.append(chart)
        if root.find("c:chart/c:plotArea", NS) is None:
            warnings.append("missing chart plot area")
        sheet = root.find("c:externalData", NS)
        if sheet is not None:
            item = _rels(z, path).get(sheet.get(RID))
            if not item or item[0] != "package" or item[1] not in z.NameToInfo:
                warnings.append("chart workbook unresolved or linked externally")
                continue
            raw = z.read(item[1])
            chart["workbook"] = dict(part=item[1], sha256=_digest(raw))
            try:
                with ZipFile(BytesIO(raw)) as book:
                    if "xl/workbook.xml" not in book.NameToInfo or book.testzip():
                        warnings.append("invalid embedded chart workbook")
            except Exception as exc:
                warnings.append("cannot check embedded workbook: " + str(exc))
        elif plan.get("chart"):
            warnings.append("new chart has no embedded workbook")
    if (plan.get("chart_from") or plan.get("chart")) and not charts:
        warnings.append("no native chart bound to slide")
    media = page["media"] = []
    for pic in slide.findall(".//p:pic", NS):
        info = pic.find("./*/p:cNvPr", NS)
        if info is not None and info.get("name", "").startswith("template-mark-"):
            continue
        blip = pic.find(".//a:blip", NS)
        target = links.get(blip.get("{%s}embed" % NS["r"])) if blip is not None else None
        if not target or target[1] not in z.NameToInfo:
            warnings.append("missing embedded picture")
            continue
        data = z.read(target[1])
        entry = dict(part=target[1], sha256=_digest(data))
        media.append(entry)
        try:
            from PIL import Image
            with Image.open(BytesIO(data)) as img:
                entry["px"] = list(img.size)
                b = _box(pic)
                if b and min(b[2:]) > 0:
                    src = pic.find(".//a:srcRect", NS)
                    trim = lambda k: int(src.get(k, 0))/100000 if src is not None else 0
                    ratio = img.width*(1-trim("l")-trim("r")) / (img.height*(1-trim("t")-trim("b")))
                    entry["aspect_error"] = round(abs(b[2]/b[3]/ratio-1), 4)
                    if entry["aspect_error"] > .015:
                        warnings.append("picture aspect ratio differs >1.5%")
        except Exception:
            entry["px"] = None
    intended = [plan["figure"]] if plan.get("figure") else plan.get("figures", [])
    if len(intended) != len(media) and intended:
        warnings.append("unexpected picture count")
    for k, item in enumerate(intended):
        p = Path(item["path"])
        if not p.is_file() or k >= len(media) or _digest(p.read_bytes()) != media[k]["sha256"]:
            warnings.append("source picture bytes unmatched; inspect conversion or wrong figure")


def _inspect(deck, template, slides, report, style=None):
    warnings = report["warnings"]
    with ZipFile(deck) as z, ZipFile(template) as ref:
        if len(z.namelist()) != len(z.NameToInfo):
            warnings.append("duplicate package entries")
        for name in z.namelist():
            if name.endswith(".rels"):
                base = pp.dirname(pp.dirname(name))
                for r in ET.fromstring(z.read(name)):
                    if r.get("TargetMode") == "External":
                        continue
                    target = unquote(r.get("Target", "").split("#")[0])
                    if target and pp.normpath(pp.join(base, target)).lstrip("/") not in z.NameToInfo:
                        warnings.append("dangling relationship: %s -> %s" % (name, target))
        pres = ET.fromstring(z.read(PRES))
        sz = pres.find("p:sldSz", NS)
        size = report["size_pt"] = [round(int(sz.get(k))/12700, 2) for k in ("cx", "cy")]
        if sz.attrib != ET.fromstring(ref.read(PRES)).find("p:sldSz", NS).attrib:
            warnings.append("slide size differs from template")
        refs = _rels(z, PRES)
        items = pres.findall("p:sldIdLst/p:sldId", NS)
        report["slide_count"] = len(items)
        if len(report_members(z, PRES, "p:sldIdLst/p:sldId")) != len(items):
            warnings.append("slide part duplicate or missing in presentation roster")
        if not items:
            raise ValueError("empty presentation")
        if len(items) != len(slides):
            warnings.append("slide count differs from plan")
        assets = report["template_components"] = {}
        groups = defaultdict(list)
        for n, item in enumerate(items, 1):
            plan = slides[n-1] if n <= len(slides) else {}
            page = dict(page=n, warnings=[])
            report["pages"].append(page)
            try:
                part = page["part"] = refs[item.get(RID)][1]
                _check_slide(z, ref, part, plan, page, size, assets, style)
                for box in page["boxes"]:
                    if box["kind"] == "sp" and re.search(r"title|标题|footer|页脚|source|^page$", box["name"], re.I):
                        groups[(page["layout"], box["name"])].append((page, box["pt"][:2]))
            except Exception as e:
                page["warnings"].append("slide check incomplete: " + str(e))
        for (_, name), values in groups.items():
            if len(values) > 1:
                for pg, xy in values:
                    if max(abs(a-b) for a,b in zip(xy, values[0][1])) > 3:
                        pg["warnings"].append("anchor differs >3 pt from first use: " + name)


def _call(args, timeout=40):
    cmd = [str(v) for v in args]
    proc = subprocess.run(cmd, capture_output=True, text=True, errors="replace", timeout=timeout,
                          env=dict(os.environ, LC_ALL="C", SAL_USE_VCLPLUGIN="svp"))
    if proc.returncode:
        raise RuntimeError("%s exited %d: %s" % (Path(cmd[0]).name, proc.returncode,
                                                (proc.stderr or proc.stdout)[-500:]))
    return proc.stdout


def _fitz():
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz
    return fitz


def _read_page(fitz,page,report,slides,n,style):
    scale=1500/max(page.rect.width,page.rect.height)
    pix=page.get_pixmap(matrix=fitz.Matrix(scale,scale),alpha=False)
    spans=[s for b in page.get_text("dict",flags=0)["blocks"] for l in b.get("lines",[])
           for s in l["spans"] if s["text"].strip()]
    if n<=len(report['pages']) and n<=len(slides):
        row=report['pages'][n-1]
        size=[page.rect.width,page.rect.height]
        if any(abs(a-b)>1 for a,b in zip(size,report.get('size_pt',size))):
            row['warnings'].append('PDF page size differs from slide')
        try:
            measured(row,slides[n-1],spans,pix,size,style)
            theme=report['template_components'].get(row.get('theme'),{}).get('families',{})
            typography.verify(row,slides[n-1],spans,pix,size,style,theme)
        except Exception as exc:
            row['warnings'].append('glyph audit incomplete: '+str(exc))
    return pix,spans


def verify_pdf(pdf, slides, report, style=None):
    """Reopen final PDF, using fresh _inspect output. No reliance on reported measurements."""
    try:
        fitz=_fitz()
        with fitz.open(str(pdf)) as doc:
            if len(doc)!=len(slides) or len(doc)!=len(report['pages']):
                report['warnings'].append('PDF page count differs from slide count')
            for n,page in enumerate(doc,1):
                _,spans=_read_page(fitz,page,report,slides,n,style)
                if n<=min(len(slides),len(report['pages'])):
                    row=report['pages'][n-1]
                    _compare(row,slides[n-1],page.get_text(),'pdf')
                    if hasattr(page,'get_texttrace') and any(g==0 and u>32 and not chr(u).isspace()
                            for run in page.get_texttrace() for u,g,*_ in run['chars']):
                        row['warnings'].append('PDF uses glyph 0; inspect font coverage and re-render')
                    if any(min(s['bbox'][:2]) < -2 or s['bbox'][2] > page.rect.width+2
                           or s['bbox'][3] > page.rect.height+2 for s in spans):
                        row['warnings'].append('PDF text outside canvas')
    except Exception as exc:
        report['warnings'].append('independent PDF audit incomplete: '+str(exc))
    return report


def _pdf_data(pdf, temp, report, slides, style=None):
    """Read page content from the actual exported bytes. Keep nulls for unmeasured facts."""
    tools = report["tools"]
    attempts = report["fallbacks"]
    try:
        fitz=_fitz()
        tools["fitz"] = str(fitz.VersionBind)
        data = []
        with fitz.open(str(pdf)) as doc:
            for n, page in enumerate(doc, 1):
                pix,spans=_read_page(fitz,page,report,slides,n,style)
                pix.save(str(temp/("p-%d.png"%n)))
                images = page.get_image_info()
                zero = None
                if hasattr(page, "get_texttrace"):
                    zero = sum(1 for run in page.get_texttrace() for u,g,*_ in run["chars"]
                               if g == 0 and u > 32 and not chr(u).isspace())
                data.append(dict(text=page.get_text(), fonts=sorted({s["font"] for s in spans}),
                                 zero_glyphs=zero, images=len(images), size_pt=[page.rect.width, page.rect.height],
                                 image_bounds_pt=[[round(x, 2) for x in img["bbox"]] for img in images],
                                 text_outside=sum(1 for s in spans if min(s["bbox"][:2]) < -2 or
                                    s["bbox"][2] > page.rect.width+2 or s["bbox"][3] > page.rect.height+2)))
        return data
    except Exception as e:
        tools.pop("fitz",None)
        attempts.append("PyMuPDF: " + str(e))
        for p in temp.glob("p-*.png"):
            p.unlink()
    if shutil.which("pdftoppm"):
        try:
            _call(["pdftoppm", "-png", "-scale-to", "1500", pdf, temp/"p"], 110)
            tools["raster"] = "pdftoppm"
        except Exception as e:
            attempts.append(str(e))
    data = []
    try:
        import pypdf
        reader = pypdf.PdfReader(str(pdf))
        tools["pypdf"] = pypdf.__version__
        for page in reader.pages:
            res = page["/Resources"].get_object()
            objects = res["/XObject"].get_object() if "/XObject" in res else {}
            fonts = res["/Font"].get_object() if "/Font" in res else {}
            # PDF pages often share a single resource dictionary. Count actual Do and Tf operations.
            ops = page.get_contents().operations if page.get_contents() is not None else []
            used_objects = [args[0] for args, op in ops if op == b"Do" and args and args[0] in objects]
            used_fonts = {args[0] for args, op in ops if op == b"Tf" and args and args[0] in fonts}
            data.append(dict(text=page.extract_text(), size_pt=[float(page.mediabox.width), float(page.mediabox.height)],
                             fonts=sorted({str(fonts[f].get_object().get("/BaseFont","")).lstrip("/") for f in used_fonts}),
                             images=sum(objects[obj].get_object().get("/Subtype")=="/Image" for obj in used_objects)))
        return data
    except Exception as e:
        attempts.append("pypdf: " + str(e))
    count = None
    if shutil.which("pdfinfo"):
        try:
            count = int(re.search(r"Pages:\s+(\d+)", _call(["pdfinfo", pdf])).group(1))
        except Exception as e:
            attempts.append(str(e))
    texts = []
    if shutil.which("pdftotext"):
        try:
            texts = _call(["pdftotext", "-raw", "-enc", "UTF-8", pdf, "-"]).split("\f")
            if texts and not texts[-1].strip():
                texts.pop()
        except Exception as e:
            attempts.append(str(e))
    images = None
    if shutil.which("pdfimages"):
        try:
            rows = _call(["pdfimages", "-list", pdf])
            images = [int(s) for s in re.findall(r"^\s*(\d+)\s+\d+\s+image\s", rows, re.M)]
        except Exception as e:
            attempts.append(str(e))
    data = []
    for n in range(1, (count or len(texts) or len(list(temp.glob("p-*.png"))))+1):
        fonts = None
        if shutil.which("pdffonts"):
            try:
                rows = _call(["pdffonts", "-f", n, "-l", n, pdf])
                fonts = [s.split()[0] for s in rows.splitlines()[2:] if s.strip()]
            except Exception as e:
                attempts.append(str(e))
        data.append(dict(text=texts[n-1] if n <= len(texts) else None, fonts=fonts,
                         images=images.count(n) if images is not None else None))
    return data


def _preview(pdf, temp, out, slides, report, style=None):
    data = _pdf_data(pdf, temp, report, slides, style)
    if 'fitz' not in report['tools'] or 'raster' in report['tools']:
        report['warnings'].append('PDF glyph position, size and contrast not verified; install PyMuPDF or inspect manually')
    report["pdf_pages"] = len(data) or None
    pages = report["pages"]
    if not data or len(data) != len(pages):
        report["warnings"].append("PDF page count unavailable or different")
    paths = {int(p.stem.split("-")[-1]):p for p in temp.glob("p-*.png")}
    if len(paths) != len(pages):
        report["warnings"].append("PNG count differs from deck; check PyMuPDF or pdftoppm")
    (out/"previews").mkdir(exist_ok=True)
    for n, page in enumerate(pages, 1):
        warn = page["warnings"]
        if n <= len(data):
            metrics = page["pdf"] = data[n-1]
            text = metrics.pop("text", None)
            if not text or not text.strip():
                warn.append("no PDF text extracted")
            else:
                plan = slides[n-1] if n <= len(slides) else {}
                _compare(page, plan, text, "pdf")
                chart = plan.get("chart") or {}
                if chart:
                    labels = [str(chart.get("unit") or "")]
                    if len(chart.get("series", [])) > 1:
                        labels.extend(str(v["name"]) for v in chart["series"])
                    unresolved = [v for v in labels if _clean(v) not in _clean(text)]
                    if unresolved:
                        warn.append("check rendered chart axis/legend: " + ", ".join(unresolved[:6]))
                if "\ufffd" in text or "\x00" in text:
                    warn.append("PDF extraction contains missing glyphs")
            if metrics.get("zero_glyphs"):
                warn.append("PDF uses glyph 0; inspect font coverage and re-render")
            if metrics.get("text_outside"):
                warn.append("PDF text outside canvas")
            if metrics.get("size_pt") and max(abs(a-b) for a,b in zip(metrics["size_pt"], report["size_pt"])) > 1:
                warn.append("PDF page dimensions differ")
            if page.get("media") and (metrics.get("images") or 0) < len(page["media"]):
                warn.append("check missing, vectorized or reused PDF picture")
            if metrics.get("image_bounds_pt"):
                for box in page.get("boxes", []):
                    if box["kind"] != "pic":
                        continue
                    x,y,w,h = box["pt"]
                    if not any(max(abs(a-b) for a,b in zip((x,y,x+w,y+h), rect)) < 2
                               for rect in metrics["image_bounds_pt"]):
                        warn.append("PDF picture bounds differ >2pt; check transform or crop: " + box["name"])
            def family(name):
                return re.sub(r"[\W_]", "", name.lower().split("+")[-1])
            names = [family(s) for s in metrics.get("fonts") or []]
            metrics["font_substitution_candidates"] = [
                f for f in page.get("explicit_fonts", []) if not any(family(f) in s for s in names)]
            theme = report["template_components"].get(page.get("theme"), {}).get("families", {})
            scripts = [("latin", r"[A-Za-z]"), ("Hans", r"[一-鿿]")]
            metrics["theme_fonts_not_seen"] = sorted({role.get(script) for role in theme.values()
                for script, pattern in scripts if role.get(script) and re.search(pattern, text or "")
                and not any(family(role[script]) in s for s in names)})
            if not names:
                warn.append("unverified PDF fonts")
        else:
            warn.append("page absent or unreadable in PDF")
        if n not in paths or paths[n].read_bytes()[:8] != b"\x89PNG\r\n\x1a\n":
            warn.append("PNG preview unavailable")
            continue
        name = "previews/page-%03d.png" % n
        shutil.copyfile(paths[n], out/name)
        report["previews"].append(name)
        page["preview"] = name
        page["preview_sha256"] = _digest((out/name).read_bytes())
        try:
            from PIL import Image
            with Image.open(out/name) as im:
                page["preview_px"] = list(im.size)
                rgb = im.convert("RGB")
                if max(b-a for a,b in rgb.getextrema()) < 8:
                    warn.append("near-uniform PNG")
                sx, sy = im.width/report["size_pt"][0], im.height/report["size_pt"][1]
                for box in page.get("boxes", []):
                    x, y, w, h = box["pt"]
                    area = (max(0, round(x*sx)), max(0, round(y*sy)),
                            min(im.width, round((x+w)*sx)), min(im.height, round((y+h)*sy)))
                    if area[2] <= area[0] or area[3] <= area[1]:
                        continue
                    # Blank image panels can be intentional; a text shape should have visible glyphs.
                    box["rgb_range"] = max(b-a for a,b in rgb.crop(area).getextrema())
                    if box["kind"] == "sp" and box["rgb_range"] < 8:
                        warn.append("near-uniform text region, inspect glyphs: " + box["name"])
                    if box["kind"] == "graphicFrame" and box["rgb_range"] < 8:
                        warn.append("near-uniform exhibit, check rendered chart/table: " + box["name"])
        except ImportError:
            pass
        except Exception as e:
            warn.append("PNG decode failed: " + str(e))


def run(deck, template, slides, out_dir, work_dir, style=None):
    """Return a JSON-serializable audit. 'ok' concerns mechanical checks only."""
    deck, template, out, work = [Path(x).resolve() for x in (deck, template, out_dir, work_dir)]
    result = dict(status="failed", pdf=None, previews=[], pages=[], warnings=[], tools={}, fallbacks=[],
                  limits="Inspect PNGs for clipping, legibility, glyphs, intentional overlaps, figure identity "
                         "and font aliases. PDF resource counts and text extraction alone cannot prove visibility.")
    try:
        out.mkdir(parents=True, exist_ok=True)
        work.mkdir(parents=True, exist_ok=True)
        result["pptx_sha256"] = _digest(deck.read_bytes())
        result["template_sha256"] = _digest(template.read_bytes())
        _inspect(deck, template, slides, result, style)
        result["status"] = "partial"
        office = shutil.which("soffice") or shutil.which("libreoffice")
        if not office:
            result["warnings"].append("install or locate LibreOffice to render; no PDF produced")
            return result
        with tempfile.TemporaryDirectory(prefix="proof-", dir=work) as d:
            temp = Path(d)
            # Isolate profiles and conversion directories. Never validate a stale PDF after a failed run.
            profile = "-env:UserInstallation=" + (temp/"profile").as_uri()
            try:
                result["tools"]["office"] = _call([office, profile, "--headless", "--version"], 12).strip()
            except Exception as e:
                result["tools"]["office"] = Path(office).name
                result["fallbacks"].append(str(e))
            _call([office, profile, "--headless", "--norestore", "--convert-to", "pdf:impress_pdf_Export",
                   "--outdir", temp, deck], 140)
            pdf = temp/(deck.stem + ".pdf")
            if not pdf.exists() or not pdf.read_bytes().startswith(b"%PDF-"):
                raise ValueError("Office returned no valid PDF header")
            shutil.copyfile(pdf, out/pdf.name)
            result["pdf"] = pdf.name
            result["pdf_sha256"] = _digest(pdf.read_bytes())
            _preview(pdf, temp, out, slides, result, style)
        if not result["warnings"] and not any(pg["warnings"] for pg in result["pages"]):
            result["status"] = "ok"
    except Exception as e:
        result["warnings"].append(type(e).__name__ + ": " + str(e))
    return result
