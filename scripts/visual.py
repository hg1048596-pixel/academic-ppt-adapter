"""Physical layout clearances and optional checks against rendered PDF glyphs.
Coordinates use [left, top, width, height] in pt until converted to PNG pixels.
"""
from collections import Counter
import math
import re
import unicodedata

P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
NS = {'a': A, 'p': P}


def area(box):
    return max(0,box[2])*max(0,box[3])


def intersect(a,b):
    x,y,w,h=a
    l,t,r,s=b
    return min(x+w,l+r)-max(x,l), min(y+h,t+s)-max(y,t)


def collision(a,b,tol=.8):
    return min(intersect(a,b)) > tol


def static_marks(root,size):
    """Reserve visible text, compact images/marks and grouped logos; ignore decorative bands."""
    if root is None:
        return []
    W,H=size
    marks=[]
    for sp in root.findall('./p:cSld/p:spTree/*',NS):
        if sp.find('./*/p:nvPr/p:ph',NS) is not None:
            continue
        nv=sp.find('./*/p:cNvPr',NS)
        if nv is None or nv.get('hidden') in ('1','true'):
            continue
        transform=next((x for query in ('./p:spPr/a:xfrm','./p:grpSpPr/a:xfrm','./p:xfrm')
                        for x in [sp.find(query,NS)] if x is not None),None)
        if transform is None:continue
        off=transform.find('a:off',NS)
        ext=transform.find('a:ext',NS)
        if off is None or ext is None:continue
        x,y,w,h=[int(v)/12700 for v in (off.get('x'),off.get('y'),ext.get('cx'),ext.get('cy'))]
        if transform.get('rot'):
            angle=math.radians(int(transform.get('rot'))/60000)
            co,si=abs(math.cos(angle)),abs(math.sin(angle))
            a,b=w*co+h*si,w*si+h*co
            x,y,w,h=x+(w-a)/2,y+(h-b)/2,a,b
        kind=sp.tag.rsplit('}',1)[-1]
        name=nv.get('name','')
        label=''.join(e.text or '' for e in sp.findall('.//a:t',NS)).strip()
        tagged=re.search(r'logo|seal|brand|wordmark|标识|徽|标志',name,re.I)
        if w<1 or h<1 or (w*h>W*H*.6 and not label):continue
        if label or tagged or (kind in ('pic','grpSp','graphicFrame') and w*h<W*H*.24 and w<W*.85 and h<H*.75):
            marks.append(dict(name=name,text=label[:250],kind=kind,box=[round(v,3) for v in (x,y,w,h)]))
    return marks


def clear_box(box,marks,gap=7,minimum=(22,12)):
    """Keep the largest viable subrectangle inside the requested area."""
    choices=[list(box)]
    for mark in marks:
        u,v,r,t=mark['box']
        next_choices=[]
        for b in choices:
            if not collision(b,mark['box'],.05):
                next_choices.append(b);continue
            x,y,w,h=b
            pieces=([x,y,u-x-gap,h],[u+r+gap,y,x+w-u-r-gap,h],
                    [x,y,w,v-y-gap],[x,v+t+gap,w,y+h-v-t-gap])
            next_choices.extend(c for c in pieces if c[2]>=minimum[0] and c[3]>=minimum[1])
        if not next_choices:return None
        # Bound growth for dense institutional artwork.
        choices=sorted(next_choices,key=area,reverse=True)[:24]
    return choices[0]


def luminance(rgb):
    def linear(v):
        v=v/255.
        return v/12.92 if v<=.04045 else ((v+.055)/1.055)**2.4
    return sum(w*linear(v) for w,v in zip((.2126,.7152,.0722),rgb))


def ratio(fg,bg):
    a,b=sorted((luminance(fg),luminance(bg)))
    return (b+.05)/(a+.05)


def normalize(s):
    return re.sub(r'[\s\u200b\u00ad\ufeff]+','',unicodedata.normalize('NFKC',s)).replace('−','-')


def _dominant(pix,box,size):
    # Sample from the matching PDF pixmap. Reject uncertain photos, gradients and textures.
    x,y,w,h=box
    sx,sy=pix.width/size[0],pix.height/size[1]
    l,t=max(0,round(x*sx)),max(0,round(y*sy))
    r,b=min(pix.width,round((x+w)*sx)),min(pix.height,round((y+h)*sy))
    if l>=r or t>=b:return None
    counts=Counter(pix.pixel(i,j)[:3] for j in range(t,b,max(1,(b-t)//16))
                   for i in range(l,r,max(1,(r-l)//35)))
    rgb,n=counts.most_common(1)[0]
    return rgb if n>=sum(counts.values())*.55 else None


def measured(page,plan,spans,pix,size,style):
    """Associate rendered spans by both text and position. Keep unresolved checks visible."""
    global_style=style or {}
    style={**global_style,**(plan.get('style') or {})}
    for key in ('min_body_pt','min_title_pt','min_table_pt','min_contrast'):
        if key in global_style:style[key]=max(float(global_style[key]),float(style[key]))
    # A template label can overflow its XML rectangle. Reserve both geometry and rendered ink.
    marks=list(page.get('protected',[]))
    expanded=[]
    for mark in marks:
        label=normalize(mark.get('text',''))
        if not label:continue
        extents=mark['rendered_boxes']=[]
        for span in spans:
            text=normalize(span['text'])
            if not text or text not in label:continue
            x,y,r,t=span['bbox']
            rect=[round(v,2) for v in (x,y,r-x,t-y)]
            if not collision(rect,mark['box'],.05):continue
            extents.append(rect)
            expanded.append(dict(name=mark['name'],box=rect))
        if not extents:
            page.setdefault('visual_review',[]).append('template text not linked: '+mark['name'])
    marks.extend(expanded)
    rows=page['rendered_text']=[]
    issues=page['warnings']
    retry={}
    boxes=[b for b in page.get('boxes',[]) if b.get('label')]
    seen=set()
    minimums={'title':style.get('min_title_pt',22),'body':style.get('min_body_pt',16),
              'table':style.get('min_table_pt',13),'source':9,'page':10,'caption':11}
    occupied=[]
    for span in spans:
        txt=normalize(span['text'])
        if not txt:continue
        x,y,r,t=span['bbox']
        rect=[x,y,r-x,t-y]
        candidates=[]
        for b in boxes:
            if txt not in normalize(b['label']):continue
            dx,dy=intersect(rect,b['pt'])
            if min(dx,dy)>0:candidates.append((dx*dy/max(1,area(rect)),b))
        if not candidates:continue
        item=max(candidates,key=lambda p:p[0])[1]
        name=item['name']
        role=name.split('-')[0]
        seen.add(name)
        font=float(span['size'])
        fg=tuple((int(span['color'])>>a)&255 for a in (16,8,0))
        bg=_dominant(pix,rect,size)
        samples=round(ratio(fg,bg),3) if bg is not None else None
        row=dict(role=name,pt=round(font,3),box=[round(v,2) for v in rect],
                 text=span['text'][:140],ink='#%02X%02X%02X'%fg,
                 background='#%02X%02X%02X'%bg if bg else None,contrast=samples)
        rows.append(row)
        if samples is None:
            page.setdefault('visual_review',[]).append(name+': background not uniform')
        lower=float(minimums.get(role,0))
        if font+.15<lower:
            issues.append(f'{name}: rendered {font:.2f} pt, minimum {lower:g} pt')
            if role in ('title','body','table'):
                retry['cover_pt' if role=='title' and plan.get('kind')=='cover' else role+'_pt']=lower
        required=float(style.get('min_contrast',3 if font>=17.9 or role in ('page','source') else 4.5))
        row.update(min_pt=lower,min_contrast=required)
        if samples is not None and samples<required:
            issues.append(f'{name}: local contrast {samples:g} below {required:g}')
            if role in ('title','body','source','page','caption'):
                color=max(((0,0,0),(255,255,255)),key=lambda c:ratio(c,bg))
                if ratio(color,bg)>=required:retry.setdefault('colors',{})[name]='#%02X%02X%02X'%color
        for mark in marks:
            if collision(rect,mark['box'],1):
                issues.append(name+': PDF glyphs intersect template mark '+mark['name'])
                row['intersects_mark']=mark['name']
                safer=clear_box(item['pt'],marks,gap=12)
                if safer and safer!=item['pt']:
                    key='visual' if name=='table' else name
                    retry.setdefault('boxes',{})[key]=safer
        for key,other in occupied:
            if key!=name and collision(rect,other,2):
                issues.append('PDF text overlap: '+name+' / '+key)
        occupied.append((name,rect))
        # Text can wrap beyond a reserved shape even without crossing the slide edge.
        u,v,w,h=item['pt']
        if x<u-3 or y<v-3 or r>u+w+3 or t>v+h+3:
            issues.append(name+': PDF glyphs extend beyond the text box')
            if role in ('title','body') and font>lower+.2:
                key='cover_pt' if role=='title' and plan.get('kind')=='cover' else role+'_pt'
                retry[key]=max(lower,math.floor(font*.92))
    missing=sorted(set(b['name'] for b in boxes)-seen)
    if missing:
        page.setdefault('visual_review',[]).append('rendered span not linked: '+', '.join(missing))
        if any(k in ('title','body','table') for k in missing):
            issues.append('rendered text audit incomplete: '+', '.join(missing))
    if retry:page['retry_style']=retry
    if 'visual_review' in page:page['visual_review']=list(dict.fromkeys(page['visual_review']))
    issues[:]=list(dict.fromkeys(issues))
