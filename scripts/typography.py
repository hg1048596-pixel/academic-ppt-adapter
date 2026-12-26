"""Bind hard type constraints to actual PDF runs and native chart frames."""
from functools import lru_cache
import re
import shutil
import subprocess
import unicodedata

from case_rules import text_of, number
from visual import _dominant, intersect, normalize, ratio

CHART = r'chart|graph\b|tick label|axis title|axis label|legend|category label|图表|图内|图中|刻度|图例|坐标轴|轴标题'
FLOOR = r'(?:at least|minimum(?: of)?|no smaller than|at or above|not (?:less|smaller) than|>=|≥|至少|最低|不得低于|不低于|不小于|不得小于)\s*(\d+(?:\.\d+)?)\s*(?:pt|points?|磅)'
STRICT = (r'\bno (?:font )?(?:substitutions?|fallbacks?)\b|(?:do not|never|must not)\s+substitute'
          r'|(?:font )?substitutions?\s+(?:are |is )?(?:not (?:allowed|permitted)|forbidden|prohibited)'
          r'|(?:do not|never|must not)\s+(?:use\s+)?(?:replace|substitute)\s+(?:the\s+)?fonts?'
          r'|(?:禁止|不得|不允许|不可|严禁)(?:发生|使用|出现|进行)?(?:字体)?(?:替代|替换|回退)')
CJK = r'[\u3040-\u30ff\u3400-\u9fff\uac00-\ud7af]'


def family(value):
    """Compare full family names, ignoring PDF subsets and ordinary style suffixes."""
    s=re.sub(r'^[A-Z]{6}\+', '', str(value).lstrip('/'))
    s=re.sub(r'[\W_]+','',s.casefold())
    s=re.sub(r'(?:semibold|bold|medium|italic|regular|oblique|mt|ps)+$','',s)
    return {'微软雅黑':'microsoftyahei','黑体':'simhei','宋体':'simsun','楷体':'kaiti','仿宋':'fangsong'}.get(s,s)


@lru_cache(maxsize=1)
def _fonts():
    if shutil.which('fc-list'):
        try:
            names=subprocess.check_output(['fc-list',':','family'],text=True,errors='replace',timeout=4)
            return {family(n) for n in re.split('[,\n]',names) if n.strip()} or None
        except (OSError,subprocess.SubprocessError):
            pass
    return None


def _font_from(text):
    # Accept unambiguous clauses only. Never treat a whole instruction as a font name.
    chinese=re.search(r'(?:使用|采用|保留|字体(?:为|使用)?)\s*[:=]?\s*'
                      r'(微软雅黑|黑体|宋体|楷体|仿宋|思源黑体|思源宋体|苹方)',text)
    if chinese:return chinese[1]
    for m in re.finditer(r'(?i:typeface|font(?: family)?|字体(?:为|使用)?)\s*[:=]?\s*'
                         r'(?:"([^"]{1,60})"|“([^”]{1,60})”|([A-Z][\w-]*(?: [A-Z0-9][\w-]*){0,5}))', text):
        name=next(v for v in m.groups() if v)
        if name.casefold() not in ('pdf','pptx','size','substitution','fallback'):
            return name
    # Restrict free-standing names to instructions about fonts or output to
    # avoid taking a template filename, model or software name as a family.
    plain=re.search(r'(?i:\b(?:use|retain|keep)) +([A-Z][A-Za-z0-9-]*(?: [A-Z][A-Za-z0-9-]*){0,4})'
                    r' +(?i:throughout|only|as (?:the )?(?:font|typeface)|in (?:the )?(?:final |exported )?PDF)\b',text)
    if plain and plain[1].lower() not in ('pdf','pptx','powerpoint','office'):return plain[1]


def _chart_rules(text):
    points=r'(\d+(?:\.\d+)?)\s*(?:pt|points?|磅)'
    for line in re.split(r'[。;；\n]|\.(?!\d)',text):
        if not re.search(CHART,line,re.I) or not re.search(FLOOR,line,re.I):continue
        chunks=[]
        start=0
        for m in re.finditer(r',|\band\b|以及|、|和',line,re.I):
            # Keep "axis, labels and legend at least 14 pt" together.
            if re.search(points,line[start:m.start()],re.I) and re.search(points,line[m.end():],re.I):
                chunks.append(line[start:m.start()].strip())
                start=m.end()
        chunks.append(line[start:].strip())
        for clause in chunks:
            if not re.search(CHART,clause,re.I):continue
            hits=list(re.finditer(FLOOR,clause,re.I))
            if not hits and len(chunks)>1 and not re.search(r'at most|at maximum|最多|不高于|不超过|≤',clause,re.I):
                hits=list(re.finditer(points,clause,re.I))
            pg=re.search(r'(?:slides?|pages?)\s*#?\s*(\d+)(?:\s*[-–]\s*(\d+))?'
                         r'|第\s*(\d+)(?:\s*[-–至]\s*(\d+))?\s*页',clause,re.I)
            pages=None
            if pg:
                lo=int(pg[1] or pg[3])
                pages=range(lo,int(pg[2] or pg[4] or lo)+1)
            for hit in hits:
                if number(hit[1]):yield pages,number(hit[1]),clause


def apply(case,task,style,slides):
    """Set actual authoring properties. Called again from the original case during review."""
    text=unicodedata.normalize('NFKC',text_of(case,task))
    strict=bool(re.search(STRICT,text,re.I))
    fonts={}
    bounds=[]
    for obj in [case]+[case.get(k) for k in ('constraints','requirements','style','presentation','typography')]:
        if not isinstance(obj,dict):continue
        if obj.get('strict_fonts') is True or obj.get('allow_font_substitution') is False:
            strict=True
        for k in ('min_chart_pt','chart_min_pt','min_chart_font_pt','min_axis_pt','min_legend_pt'):
            floor=number(obj.get(k))
            if floor:bounds.append((None,floor,'case.'+k))
        for k in ('font','ea_font','required_font','required_ea_font'):
            font=obj.get(k)
            if isinstance(font,str) and font.strip():
                fonts[k.removeprefix('required_')]=font.strip()
                if k.startswith('required_'):strict=True
    if strict and not fonts:
        name=_font_from(text)
        if name:fonts['ea_font' if re.search(CJK,name) else 'font']=name
    bounds.extend(_chart_rules(text))
    strict=strict or style.get('strict_fonts') is True
    if strict:
        style['strict_fonts']=True
        style.update(fonts)
        inventory=_fonts()
        style['font_preflight']={f:('unknown' if inventory is None else
                'listed' if family(f) in inventory else 'not listed') for f in
                (style.get('font'),style.get('ea_font')) if f}
    for page,s in enumerate(slides,1):
        if not (strict or s.get('chart') or s.get('chart_from')):continue
        local=s.setdefault('style',{})
        if strict:
            local['strict_fonts']=True
            local.update(fonts)
        if not (s.get('chart') or s.get('chart_from')):continue
        for k in ('font','ea_font','chart_pt'):
            if k in style:local.setdefault(k,style[k])
        rules=[dict(min_pt=v,origin=src) for num,v,src in bounds if num is None or page in num]
        floor=max([float(style.get('min_chart_pt',0)),float(local.get('min_chart_pt',0))]
                  +[r['min_pt'] for r in rules])
        if floor:local['min_chart_pt']=floor
        if rules:local['chart_rules']=rules


def labels(root,ns):
    """Visible categories, legend, axis title and tick requirements from saved XML."""
    def shown(axis):
        hide=axis.find('c:delete',ns)
        pos=axis.find('c:tickLblPos',ns)
        return ((hide is None or hide.get('val') not in ('1','true'))
                and (pos is None or pos.get('val')!='none'))
    wanted=dict(category=[],legend=[],axis_title=[])
    series=root.findall('.//c:ser',ns)
    if series and any(shown(ax) for ax in root.findall('.//c:catAx',ns)):
        wanted['category']=[v.text for v in series[0].findall('c:cat//c:v',ns) if v.text]
    if root.find('.//c:legend',ns) is not None:
        wanted['legend']=[v.text for s in series for v in s.findall('c:tx//c:v',ns) if v.text]
    for axis in root.findall('.//c:valAx',ns)+root.findall('.//c:catAx',ns):
        title=axis.find('c:title',ns)
        if title is not None:
            label=''.join(t.text or '' for t in title.findall('.//a:t',ns))
            if label:wanted['axis_title'].append(label)
    wanted['ticks']=any(shown(a) for a in root.findall('.//c:valAx',ns))
    return wanted


def _check_fonts(row,style,theme,spans):
    strict=style.get('strict_fonts') is True
    audit=row['font_audit']=dict(strict=strict,spans=len(spans),mismatched=[],preflight=style.get('font_preflight',{}))
    if not strict:return
    if not spans:
        row['warnings'].append('strict font policy: PDF text unavailable')
    for span in spans:
        script='ea_font' if re.search(CJK,span['text']) else 'font'
        wanted=[style[script]] if style.get(script) else []
        if not wanted:
            codes=('Hans','Hant','Hang','Jpan','ea') if script=='ea_font' else ('latin',)
            wanted=sorted({role[k] for role in theme.values() for k in codes if role.get(k)})
        if family(span['font']) not in {family(name) for name in wanted}:
            audit['mismatched'].append(dict(text=span['text'][:90],actual=span['font'],required=wanted,
                                           bbox=[round(t,2) for t in span['bbox']]))
    bad=audit['mismatched']
    if bad:
        audit['expected']=sorted({f for r in bad for f in r['required']})
        audit['actual']=sorted({r['actual'] for r in bad})
        must=', '.join(audit['expected']) or 'unresolved template family'
        seen=', '.join(audit['actual'])
        row['warnings'].append(f'strict font substitution on page {row["page"]}: expected {must}, got {seen} '
                               f'({len(bad)}/{len(spans)} runs). Verify licensed font availability and re-export.')


def _chart(row,chart,style,spans,pix,size):
    if not chart.get('box'):
        row['warnings'].append('chart frame geometry not verified')
        return
    x,y,w,h=chart['box']
    floor=float(style.get('min_chart_pt',0))
    wanted=chart['expected']
    groups={normalize(t):key for key in ('legend','axis_title','category') for t in wanted[key]}
    samples=chart['labels']=[]
    found=[]
    for span in spans:
        a,b,c,d=span['bbox']
        if not (x<=(a+c)/2<=x+w and y<=(b+d)/2<=y+h):continue
        rect=[a,b,c-a,d-b]
        pt=float(span['size'])
        text=normalize(span['text'])
        found.append(text)
        role=groups.get(text,'tick' if re.search(r'\d',text) else 'other')
        ink=tuple((int(span['color'])>>i)&255 for i in (16,8,0))
        bg=_dominant(pix,rect,size)
        contrast=round(ratio(ink,bg),3) if bg else None
        target=float(style.get('min_contrast',3 if pt>=17.9 else 4.5))
        item=dict(text=span['text'],role='chart-'+role,pt=round(pt,3),min_pt=floor,font=span['font'],
                  box=[round(v,3) for v in rect],contrast=contrast,min_contrast=target)
        if contrast is not None and contrast<target:
            row['warnings'].append(f'chart contrast {contrast:g} below {target:g}: {text}')
        if contrast is None:
            row.setdefault('visual_review',[]).append('chart background is not uniform: '+text)
        if pt+.02<floor:
            row['warnings'].append(f'chart {role}: {text} at {pt:.3f} pt below minimum {floor:g} pt')
        if a<x-3 or b<y-3 or c>x+w+3 or d>y+h+3:
            row['warnings'].append('chart label crosses frame: '+text)
        for prev in samples:
            dx,dy=intersect(rect,prev['box'])
            if min(dx,dy)>2 and dx*dy>.15*min((c-a)*(d-b),prev['box'][2]*prev['box'][3]):
                row['warnings'].append('inspect overlapping chart text: '+prev['text']+' / '+text)
        samples.append(item)
        row['rendered_text'].append(item)
    if not samples:row['warnings'].append('no text measurable inside native chart frame')
    # An external caption with identical words cannot supply missing chart labels.
    for group in ('category','legend','axis_title'):
        absent=[]
        for raw in wanted[group]:
            key=normalize(raw)
            if key in found:continue
            # Permit line breaks or split runs, never a partial match inside one run.
            if not any(''.join(found[i:j])==key for i in range(len(found))
                       for j in range(i+2,min(i+9,len(found)+1))):absent.append(raw)
        if absent:row['warnings'].append(f'chart {group} missing in frame: '+', '.join(absent[:8]))
    if wanted['ticks'] and sum(r['role']=='chart-tick' for r in samples)<2:
        row['warnings'].append('chart numerical tick labels unverified')
    chart.update(min_pt=floor,measured_min_pt=min((r['pt'] for r in samples),default=None),
                 rules=style.get('chart_rules',[]))


def verify(row,slide,spans,pix,size,style,theme):
    merged={**(style or {}),**(slide.get('style') or {})}
    _check_fonts(row,merged,theme,spans)
    for chart in row.get('charts',[]):
        _chart(row,chart,merged,spans,pix,size)
