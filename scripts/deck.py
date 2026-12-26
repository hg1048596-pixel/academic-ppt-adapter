"""Editable slide compositor. All geometry in public reports uses points. No network or Office dependency."""
from pathlib import Path
from visual import area,clear_box,static_marks,collision
from urllib.parse import unquote
from zipfile import ZipFile, ZipInfo, ZIP_DEFLATED
import io, re, uuid, struct, hashlib, math, posixpath as pos, unicodedata

try:
    from lxml import etree as E
    def parse(data):
        return E.fromstring(data, E.XMLParser(resolve_entities=False, no_network=True))
except ImportError:
    import xml.etree.ElementTree as E
    parse = E.fromstring

R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
NS = dict(p='http://schemas.openxmlformats.org/presentationml/2006/main',
          a='http://schemas.openxmlformats.org/drawingml/2006/main', r=R,
          ct='http://schemas.openxmlformats.org/package/2006/content-types',
          pkg='http://schemas.openxmlformats.org/package/2006/relationships')
for prefix, uri in NS.items():
    E.register_namespace(prefix, uri)
PRES = 'ppt/presentation.xml'
MIME = 'application/vnd.openxmlformats-officedocument.presentationml.'
EMU = 12700

def q(name):
    prefix, tag = name.split(':')
    return '{'+NS[prefix]+'}'+tag

def sub(node, tag, **attrs):
    return E.SubElement(node, q(tag), {k:str(v) for k,v in attrs.items()})

def xml(node):
    data=E.tostring(node, encoding='UTF-8', xml_declaration=True)
    # LibreOffice's OPC scanner requires unprefixed package roots.
    if node.tag in (q('ct:Types'),q('pkg:Relationships')):
        data=re.sub(b'xmlns:(pkg|ct)=',b'xmlns=',data)
        data=re.sub(b'(?<=<)(pkg|ct):|(?<=</)(pkg|ct):',b'',data)
    return data

def relfile(owner):
    return pos.join(pos.dirname(owner),'_rels',pos.basename(owner)+'.rels')

def target(owner, ref):
    return pos.normpath(pos.join(pos.dirname(owner), unquote(ref.split('#')[0]))).lstrip('/')

def link(rel, kind, path):
    used = {r.get('Id') for r in rel}
    n = len(used)+1
    while 'rId'+str(n) in used:
        n += 1
    return sub(rel,'pkg:Relationship',Type=R+'/'+kind,Target=path,Id='rId'+str(n)).get('Id')

def read_parts(path):
    with ZipFile(path) as z:
        return {i.filename:z.read(i) for i in z.infolist() if not i.is_dir()}

def relationships(parts, owner):
    if relfile(owner) not in parts:
        return {}
    return {r.get('Id'):target(owner,r.get('Target')) for r in parse(parts[relfile(owner)])
            if r.get('TargetMode')!='External'}

def bbox(sp):
    xf=sp.find('./p:spPr/a:xfrm',NS)
    if xf is None:
        xf=sp.find('./p:xfrm',NS)
    if xf is None:
        return None
    a,b=xf.find(q('a:off')),xf.find(q('a:ext'))
    if a is None or b is None:
        return None
    return [round(float(i)/EMU,3) for i in (a.get('x'),a.get('y'),b.get('cx'),b.get('cy'))]

def shapes(part):
    phs, marks=[],[]
    for sp in part.findall('./p:cSld/p:spTree/*',NS):
        ph=sp.find('./*/p:nvPr/p:ph',NS)
        box=bbox(sp)
        if ph is not None:
            phs.append({'idx':int(ph.get('idx','0')), 'type':ph.get('type','obj'), 'box':box,
                        'attrs':dict(ph.attrib)})
        elif box:
            nv=sp.find('./*/p:cNvPr',NS)
            marks.append({'box':box,'kind':sp.tag.split('}')[-1],'name':nv.get('name','') if nv is not None else '',
                          'text':''.join(i.text or '' for i in sp.iter(q('a:t')))[:200]})
    return phs,marks

def describe(parts):
    """Follow actual listed master -> layout links. Resolve absent geometry by master placeholder type."""
    pres=parse(parts[PRES])
    size=pres.find(q('p:sldSz'))
    if size is None:
        raise ValueError('Missing p:sldSz in a transitional OOXML template')
    info={'size':[int(size.get(a))/EMU for a in ('cx','cy')],'layouts':[],'masters':[]}
    refs=relationships(parts,PRES)
    for mid in pres.findall('p:sldMasterIdLst/p:sldMasterId',NS):
        master=refs[mid.get(q('r:id'))]
        m=parse(parts[master])
        mph,marks=shapes(m)
        links=relationships(parts,master)
        theme=next((x for x in links.values() if '/theme/' in x),None)
        fonts={}
        if theme in parts:
            th=parse(parts[theme])
            for role in ('majorFont','minorFont'):
                fonts[role]={n.get('script',n.tag.split('}')[-1]):n.get('typeface')
                    for n in th.findall('.//a:'+role+'/*',NS)
                    if n.get('typeface') and n.get('script') in (None,'Hans','Hant','Jpan','Hang')}
        info['masters'].append(dict(path=master,theme=theme,fonts=fonts,marks=marks))
        for lid in m.findall('./p:sldLayoutIdLst/p:sldLayoutId',NS):
            name=links[lid.get(q('r:id'))]
            lay=parse(parts[name])
            holes,static=shapes(lay)
            for ph in holes:
                if not ph['box']:
                    kind=ph['type']
                    typ='title' if kind=='ctrTitle' else 'body' if kind in ('subTitle','obj','pic','tbl','chart','media','dgm','clipArt') else kind
                    ph['box']=next((o['box'] for o in mph if o['type']==typ),None)
                    ph['geometry']='master' if ph['box'] else 'unresolved'
                else:
                    ph['geometry']='layout'
            num=re.search(r'(\d+)\.xml$',name)
            info['layouts'].append(dict(id=int(num.group(1)) if num else len(info['layouts'])+1,
                name=lay.find(q('p:cSld')).get('name',''),type=lay.get('type','cust'),
                path=name,master=master,theme=theme,placeholders=holes,marks=static,
                size=info['size'],protected=static_marks(lay,info['size'])+(
                    static_marks(m,info['size']) if lay.get('showMasterSp') not in ('0','false') else [])))
    if not info['layouts']:
        raise ValueError('No reachable layouts. Supply the original, editable .pptx or .potx')
    return info

def inspect_template(path):
    import branding
    parts=read_parts(path)
    return branding.scan(parts,describe(parts))

def tree(kind):
    root=E.Element(q('p:'+kind))
    sp=sub(sub(root,'p:cSld'),'p:spTree')
    nv=sub(sp,'p:nvGrpSpPr')
    sub(nv,'p:cNvPr',id=1,name='')
    sub(nv,'p:cNvGrpSpPr')
    sub(nv,'p:nvPr')
    sub(sp,'p:grpSpPr')
    if kind!='notesMaster':
        sub(sub(root,'p:clrMapOvr'),'a:masterClrMapping')
    return root,sp

def shape(sp,role,ph=None,kind='sp'):
    o=sub(sp,'p:'+kind)
    key={'sp':'Sp','pic':'Pic','graphicFrame':'GraphicFrame'}[kind]
    nv=sub(o,'p:nv'+key+'Pr')
    sub(nv,'p:cNvPr',id=len(sp)-1,name=role)
    flags=sub(nv,'p:cNv'+key+'Pr')
    if kind=='pic':
        sub(flags,'a:picLocks',noChangeAspect=1)
    if ph is not None:
        sub(sub(nv,'p:nvPr'),'p:ph',**ph['attrs'])
    else:
        sub(nv,'p:nvPr')
        if kind=='sp':
            flags.set('txBox','1')
    return o

def geometry(prop, box, frame=False):
    x,y,w,h=[round(i*EMU) for i in box]
    xf=sub(prop,'p:xfrm' if frame else 'a:xfrm')
    sub(xf,'a:off',x=x,y=y)
    sub(xf,'a:ext',cx=w,cy=h)
    if not frame:
        sub(sub(prop,'a:prstGeom',prst='rect'),'a:avLst')

def value(s):
    return re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]','',str(s))

def run(par,text,pt,style,bold=False,field=False,color=None):
    attrs={}
    if field:
        attrs=dict(id='{'+str(uuid.uuid5(uuid.NAMESPACE_URL,'slidenum/'+str(text))).upper()+'}',type='slidenum')
    r=sub(par,'a:fld' if field else 'a:r',**attrs)
    rp=sub(r,'a:rPr',sz=round(pt*100))
    if bold:
        rp.set('b','1')
    if color:
        if re.fullmatch(r'#?[0-9a-fA-F]{6}',color):
            sub(sub(rp,'a:solidFill'),'a:srgbClr',val=color.lstrip('#').upper())
        elif re.fullmatch(r'(?:tx[12]|bg[12]|accent[1-6]|dk[12]|lt[12]|hlink|folHlink)',color):
            sub(sub(rp,'a:solidFill'),'a:schemeClr',val=color)
        else:
            raise ValueError('Invalid color '+str(color)+'; choose #RRGGBB or a theme color')
    for k,tag in [('font','a:latin'),('ea_font','a:ea')]:
        if style.get(k):
            sub(rp,tag,typeface=style[k])
    sub(r,'a:t').text=value(text)

def width(text):
    return sum(1.0 if unicodedata.east_asian_width(c) in ('W','F') else
               .30 if c in ' .,;:ilI|!' else .78 if c in 'MW@%' else .61 if c.isupper() else .53
               for c in str(text))

def fit(lines,box,want,minimum,gap=0):
    """Conservative line estimate only. Always inspect real rendered text afterwards."""
    minimum=float(minimum)
    pt=max(float(want),minimum)
    while True:
        n=0
        for text in lines:
            # Wrap Latin words together, CJK glyphs individually.
            budget=max(.01,(box[2]-4)/(pt*1.05))
            remaining=budget
            n+=1
            for token in re.findall(r'[a-zA-Z0-9_.,/%+−-]+|.',str(text)):
                length=width(token)
                if length>remaining and remaining<budget:
                    n+=1
                    remaining=budget
                    if token.isspace():
                        continue
                extra=max(0,math.ceil(length/budget)-1)
                n+=extra
                remaining-=length-extra*budget
        height=1.25*pt*n+(len(lines)-1)*gap+2
        if height<=box[3] or pt<=minimum:
            return pt,round(height,2)
        pt=max(minimum,pt-1)

def image(path):
    blob=Path(path).read_bytes()
    if blob.startswith(b'\x89PNG\r\n\x1a\n'):
        if blob[12:16]!=b'IHDR' or b'IEND' not in blob[-16:]:
            raise ValueError('Truncated PNG or invalid PNG header')
        return blob,'png',struct.unpack('>II',blob[16:24])
    if blob[:2]==b'\xff\xd8':
        if b'\xff\xd9' not in blob[2:]:
            raise ValueError('Truncated JPEG')
        i=2
        while i+9<len(blob) and blob[i]==255:
            marker=blob[i+1]
            if marker in (192,193,194,195,197,198,199,201,202,203,205,206,207):
                return blob,'jpeg',struct.unpack('>HH',blob[i+5:i+9])[::-1]
            i+=2+int.from_bytes(blob[i+2:i+4],'big')
    from PIL import Image
    img=Image.open(io.BytesIO(blob))
    buf=io.BytesIO()
    img.convert('RGBA').save(buf,'PNG')
    return buf.getvalue(),'png',img.size

def choose(layouts,s,report,style=None):
    """Respect a requested binding. Otherwise rank usable zones, not template file order."""
    if s.get('layout') is not None:
        selected=next((l for l in layouts if str(l['id'])==str(s['layout'])),None)
        if selected:
            report['selection']={'mode':'explicit','id':selected['id']}
            return selected
        report['warnings'].append('Requested layout missing, selected by placeholder roles')
    if s.get('sample_page') is not None:
        sample=str(s['sample_page'])
        selected=next((l for l in layouts if sample in {str(p) for p in l.get('sample_pages',[])}),None)
        if selected:
            report['selection']={'mode':'sample','id':selected['id'],'sample_page':sample}
            return selected
    cfg={**(style or {}),**(s.get('style') or {})}
    cover=s.get('kind')=='cover'
    panels=len(s.get('figures') or []) or int(bool(s.get('figure')))
    dest=('pic' if s.get('figure') or panels else 'tbl' if s.get('table') else
          'chart' if s.get('chart_from') or s.get('chart') else None)
    body=s.get('body') or []
    lines=([s['subtitle']] if s.get('subtitle') else [])+([body] if isinstance(body,str) else body)
    def rank(l):
        W,H=l.get('size',(720,540))
        prot=l.get('protected',[])
        slots=l['placeholders']
        ts=[p['type'] for p in slots]
        kind=l.get('type','')
        cells=[p for p in slots if p['type'] in ('obj','body','subTitle','chart','tbl','pic') and p['box']]
        head=next((p for p in slots if p['type'] in ('title','ctrTitle')),None)
        headbox=clear_box(head['box'],prot) if head and head['box'] else None
        score=20 if head else -25
        if headbox:
            hpt=cfg.get('cover_pt',36) if cover else cfg.get('title_pt',30)
            actual,height=fit([s.get('title','')],headbox,hpt,cfg.get('min_title_pt',22))
            score-=max(0,float(hpt)-actual)
            score-=min(28,max(0,(height-headbox[3])*.6))
            score-=5*(1-area(headbox)/max(1,area(head['box'])))
        elif head:score-=16
        zones=[clear_box(p['box'],prot) for p in cells]
        zones=[b for b in zones if b]
        if any(p.get('attrs',{}).get('orient')=='vert' for p in slots):score-=28
        if cover:
            score+=30*('ctrTitle' in ts)+25*('subTitle' in ts)+15*(kind=='title')
        elif dest:
            score+=35*(dest in ts)+8*('obj' in ts)
            score+=10*(kind in ('obj','tx','objOnly','chart','tbl'))
            if not any(t in ('obj',dest) for t in ts):score-=30
            if panels>1:
                n=sum(p['type'] in ('pic','obj') for p in cells)
                score+=30*(n==panels)+12*(n>=2)-8*(n==1)
                if kind=='twoObj':score+=5
                if n<2 and 'pic' in ts:score-=35
            elif lines:
                score+=15*(len(cells)==2)+5*(kind=='objTx')
            else:
                score-=8*max(0,len(cells)-1)
            if zones:
                exhibits=[b for p in cells if p['type'] in (dest,'obj')
                          for b in [clear_box(p['box'],prot)] if b] or zones
                largest=max(exhibits,key=area)
                span=sum(area(b) for b in exhibits) if panels>1 else area(largest)
                score+=min(18,23*span/(W*H))
                if s.get('table'):
                    # Reserve cell padding, plus a compact line per row at the table's minimum size.
                    floor=float(cfg.get('min_table_pt',13))
                    need=len(s['table'])*(floor*1.25+11)
                    cols=len(s['table'][0])
                    score-=min(40,max(0,need-largest[3])*.35)
                    score-=min(20,max(0,cols*(floor*3+10)-largest[2])*.15)
        else:
            score+=14*(kind in ('obj','tx'))+8*(len(cells)==1)+10*('obj' in ts or 'body' in ts)
            if s.get('kind')=='conclusion' and re.search(r'conclu|summary|closing|结论|总结',l.get('name',''),re.I):
                score+=24
            if zones:score+=16*max(area(b) for b in zones)/(W*H)
        if lines:
            roles=('subTitle','body','obj') if cover else ('body','obj','subTitle')
            bodies=[b for role in roles for p in cells if p['type']==role
                    for b in [clear_box(p['box'],prot)] if b]
            if not bodies:score-=40
            else:
                zone=bodies[0] if dest or cover else max(bodies,key=area)
                _,height=fit(lines,zone,cfg.get('body_pt',21),cfg.get('min_body_pt',16),cfg.get('gap_pt',10))
                score-=min(40,max(0,(height-zone[3])*.6))
        return round(score,3)
    ranked=sorted(((rank(l),l) for l in layouts),key=lambda x:x[0],reverse=True)
    report['selection']={'mode':'ranked','exhibit':dest,'panels':panels,
                         'candidates':[dict(id=l['id'],score=k) for k,l in ranked[:4]]}
    return ranked[0][1]

def compose(parts,s,i,info,style,notesmaster,maxsource):
    W,H=info['size']
    cfg={**(style or {}),**(s.get('style') or {})}
    for key in ('boxes','colors'):
        cfg[key]={**((style or {}).get(key) or {}), **((s.get('style') or {}).get(key) or {})}
    for key,v in cfg.items():
        if key.endswith('_pt') and (not math.isfinite(float(v)) or float(v)<0 or float(v)>max(W,H)
                                   or (float(v)==0 and key not in ('gap_pt','margin_pt'))):
            raise ValueError('Invalid point size in style.'+key)

    report={'page':i,'boxes':[],'warnings':[]}
    warn=report['warnings'].append
    layout=choose(info['layouts'],s,report,style)
    import branding
    marks=branding.select(info,layout,s,i,report)
    report['sample_marks']=marks
    protected=layout.get('protected',[])+marks
    report['protected']=protected
    report['adjustments']=[]
    for key,default in (('min_body_pt',16),('min_title_pt',22),('min_table_pt',13)):
        if (style or {}).get(key) is not None:
            cfg[key]=max(float(style[key]),float(cfg.get(key,style[key])))
    def reserve(role,b):
        obstacles=list(protected)
        if role in ('body','visual') or role.startswith('caption'):
            obstacles.extend(dict(name=r['role'],box=r['box'],content=True) for r in report['boxes'])
        hits=[m for m in obstacles if collision(b,m['box'],.05)]
        if not hits:return b
        safe=clear_box(b,obstacles)
        if safe:
            report['adjustments'].append(dict(role=role,before=b,after=safe,
                  reason='avoid existing content' if any(m.get('content') for m in hits) else 'avoid template mark',
                  marks=[m['name'] for m in hits]))
            return safe
        warn(role+' has no free area around artwork or existing content')
        return b
    report.update(layout=layout['id'],layout_path=layout['path'],master=layout['master'],theme=layout['theme'])
    sld,sp=tree('sld')
    rel=E.Element(q('pkg:Relationships'))
    link(rel,'slideLayout',pos.relpath(layout['path'],'ppt/slides'))
    link(rel,'notesSlide',f'../notesSlides/notesSlide{i}.xml')
    cover=s.get('kind')=='cover'
    margin=float(cfg.get('margin_pt',W*.05))
    if W-2*margin<72:
        raise ValueError('Margin leaves insufficient space for content')

    def hole(*types):
        return next((h for t in types for h in layout['placeholders'] if h['type']==t),None)
    def region(role,ph,default):
        b=(cfg.get('boxes') or {}).get(role) or (ph and ph['box']) or default
        x,y,w,h=map(float,b)
        if not all(map(math.isfinite,(x,y,w,h))) or min(x,y)<-.1 or w<=0 or h<=0 or x+w>W+.1 or y+h>H+.1:
            warn(role+' invalid or outside canvas, using fallback box')
            return reserve(role,list(default))
        return reserve(role,[x,y,w,h])
    def record(role,box,ph,pt=None,**extra):
        report['boxes'].append(dict(role=role,box=[round(x,3) for x in box],pt=pt,
            idx=ph['idx'] if ph else None,placeholder=ph['type'] if ph else None,**extra))
    def text(role,lines,box,ph=None,want=20,minimum=16,align=None,anchor='ctr',gap=0):
        if not isinstance(lines,list):
            lines=[lines]
        lines=[z for t in lines for z in value(t).split('\n')]
        # Office can round 16 pt to 15.987 pt in a PDF. Protect a raised or fitted floor.
        threshold=float(minimum)
        if role=='body' and (float(want)<threshold or cfg.get('min_body_pt') is not None):
            threshold+=.1
        pt,est=fit(lines,box,want,threshold,gap)
        if est>box[3]+.1:
            warn(f'{role} overflow risk: estimated {est} pt in {box[3]:.1f} pt; edit copy or box')
        if pt>float(want):
            report['adjustments'].append(dict(role=role,before=want,after=pt,reason='minimum point size'))
        if pt<float(want):
            report.setdefault('fit',[]).append({'role':role,'from':want,'to':pt})
        record(role,box,ph,pt,estimated_height=est)
        obj=shape(sp,role,ph)
        prop=sub(obj,'p:spPr')
        # Preserve inherited geometry where no resizing or movement was needed.
        if not ph or ph['box']!=box:
            geometry(prop,box)
        tb=sub(obj,'p:txBody')
        sub(sub(tb,'a:bodyPr',lIns=0,rIns=0,tIns=0,bIns=0,anchor=anchor,wrap='square'),'a:noAutofit')
        sub(tb,'a:lstStyle')
        for j,line in enumerate(lines):
            par=sub(tb,'a:p')
            pp=sub(par,'a:pPr',marL=0,indent=0)
            if align:
                pp.set('algn',align)
            sub(sub(pp,'a:lnSpc'),'a:spcPct',val=100000)
            sub(sub(pp,'a:spcBef'),'a:spcPts',val=round((gap if j else 0)*100))
            sub(sub(pp,'a:spcAft'),'a:spcPts',val=0)
            sub(pp,'a:buNone')
            run(par,line,pt,cfg,bold=role=='title' and ph is None,field=role=='page',
                color=cfg['colors'].get(role,cfg['colors'].get(role.split('-')[0])))
    title=hole('ctrTitle','title') if cover else hole('title','ctrTitle')
    body=hole('subTitle','body','obj') if cover else hole('body','obj','subTitle')
    if not cover and not any(s.get(t) for t in ('figure','figures','chart_from','table')):
        # Two caption placeholders can frame a much larger object placeholder.
        choices=[ph for ph in layout['placeholders'] if ph['type'] in ('obj','body') and ph['box']]
        if choices:
            body=max(choices,key=lambda ph:ph['box'][2]*ph['box'][3])
    titlebox=region('title',title,[margin,H*(.28 if cover else .045),W-2*margin,H*(.22 if cover else .135)])
    if not title:
        warn('No title placeholder; editable title at fallback position')
    head=cfg.get('cover_pt',36) if cover else cfg.get('title_pt',30)
    text('title',s['title'],titlebox,title,head,cfg.get('min_title_pt',22),'ctr' if cover and not title else None)
    source=str(s.get('source') or '').strip()
    page=bool(cfg.get('page_numbers',not cover))
    floor=H*.96
    number=hole('sldNum')
    nb=region('page',number,[W-margin-34,H*.937,34,H*.045])
    if page:
        nb=[nb[0]+max(0,nb[2]-42),nb[1],min(42,nb[2]),nb[3]]
        text('page',str(i),nb,number,11,10,'r')
        if nb[1]>.8*H:
            floor=min(floor,nb[1]-5)
    if source:
        foot=hole('ftr')
        fb=region('source',foot,[margin,H*.93,W-2*margin-48,H*.055])
        if not (cfg.get('boxes') or {}).get('source') and (
                fb[2]<maxsource[layout['id']] or fb[3]<14):
            fb=[margin,H*.93,W-2*margin-48,H*.055]
        if page and fb[1]<nb[1]+nb[3] and nb[1]<fb[1]+fb[3] and fb[0]<nb[0]+nb[2] and nb[0]<fb[0]+fb[2]:
            left=nb[0]-fb[0]-5
            right=fb[0]+fb[2]-nb[0]-nb[2]-5
            if right>left:
                fb[0]=nb[0]+nb[2]+5
            fb[2]=max(16,left,right)
        fb=reserve('source',fb)
        text('source',source,fb,foot,cfg.get('source_pt',10),9,'l')
        if fb[1]>.7*H:
            floor=min(floor,fb[1]-6)
    top=titlebox[1]+titlebox[3]+8
    bodybox=region('content',body,[margin,top,W-2*margin,max(24,floor-top)])
    x,y,w,h=bodybox
    if x<titlebox[0]+titlebox[2] and x+w>titlebox[0] and y<top and y+h>titlebox[1]:
        h-=top-y
        y=top
    h=min(h,floor-y)
    if h<24:
        warn('Insufficient body area, supply style.boxes for custom layout')
        h=max(12,H-y-2)
    lines=s.get('body') or []
    if isinstance(lines,str):
        lines=[lines]
    if s.get('subtitle'):
        lines=[s['subtitle']]+lines
    fig=s.get('figure')
    grid=s.get('figures') or []
    table=s.get('table')
    chart=s.get('chart_from')
    if sum(map(bool,[fig,grid,table,chart]))>1:
        raise ValueError('Choose one of figure, figures, table or chart per slide')
    if grid and (not isinstance(grid,list) or not 2<=len(grid)<=4):
        raise ValueError('Use figures for 2-4 pictures; figure for a single picture')
    def loadpic(spec,label):
        try:
            data=image(spec['path'])
            if min(data[2])<=0:
                raise ValueError('Invalid image dimensions')
            return data
        except Exception as exc:
            warn(f'{label} unavailable: {exc}')
            return None
    if fig:
        single=loadpic(fig,'Figure')
        if single:
            iw,ih=single[2]
        else:
            fig=None
    content=[x,y,w,h]
    visual=content[:]
    visualph=hole('pic' if fig else 'chart' if chart else 'tbl')
    if grid:
        # Use an aligned pair of content placeholders as the grid envelope if available.
        cells=[p for p in layout['placeholders'] if p['type'] in ('obj','pic') and p['box']]
        cells.sort(key=lambda p:(p['box'][0],p['box'][1]))
        separate=False
        if cells and body not in cells and not cfg['boxes'].get('content'):
            u,v,r,t=max((p['box'] for p in cells),key=lambda box:box[2]*box[3])
            separate=(min(u+r,x+w)-max(x,u)<=1 or min(v+t,y+h)-max(y,v)<=1)
            if separate:
                visual=[u,v,r,min(t,floor-v)]
        if len(cells)>1 and body in cells and not cfg['boxes'].get('content'):
            aligned=[p['box'] for p in cells if abs(p['box'][1]-y)<3 and abs(p['box'][3]-h)<10]
            if len(aligned)>1:
                x=min(b[0] for b in aligned)
                w=max(b[0]+b[2] for b in aligned)-x
                visual=[x,y,w,h]
        if lines and not separate:
            need=fit(lines,[x,y,w,h],cfg.get('body_pt',21),cfg.get('min_body_pt',16),cfg.get('gap_pt',10))[1]
            bh=min(h*.33,max(30,need+3))
            content=[x,y,w,bh]
            visual=[x,y+bh+6,w,max(12,h-bh-6)]
        cells=[None if lines and p is body else p for p in cells]
    elif (fig or table or chart) and lines:
        others=[p for p in layout['placeholders'] if p is not body and p['type'] in ('obj','body') and p['box']]
        visualph=visualph or (others[0] if others else None)
        if visualph and visualph['box']:
            u,v,r,t=visualph['box']
            separate=(min(u+r,x+w)-max(x,u)<=1 or min(v+t,y+h)-max(y,v)<=1)
        else:
            separate=False
        if separate:
            visual=visualph['box'][:]
        elif table or (fig and iw/ih>1.8 and len(lines)==1):
            need=fit(lines,[x,y,w,h],cfg.get('body_pt',21),cfg.get('min_body_pt',16),cfg.get('gap_pt',10))[1]
            bh=min(h*.40,max(38,need+4))
            content=[x,y,w,bh]
            visual=[x,y+bh+8,w,max(12,h-bh-8)]
        else:
            content=[x,y,w*.36,h]
            visual=[x+w*.39,y,w*.61,h]
    elif fig or table or chart:
        visualph=visualph or hole('obj')
        if visualph and visualph is not body and visualph['box']:
            visual=visualph['box'][:]
    if lines:
        if not body:
            warn('No body placeholder; editable text at fallback position')
        text('body',lines,region('body',None,content),body,cfg.get('body_pt',21),cfg.get('min_body_pt',16),
             'ctr' if cover else 'l','ctr' if cover or fig or chart else 't',cfg.get('gap_pt',10))
    if fig or grid or table or chart:
        X,Y,A,B=region('visual',None,visual)
        if Y<floor and Y+B>floor:
            B=max(12,floor-Y)
    if fig or chart:
        cap=(fig or chart).get('caption')
        if cap:
            ch=max(22,min(B*.25,42))
            B=max(8,B-ch-5)
            cy=Y+B+5
            if fig:
                cy-=max(0,B-ih*A/iw)/2
            text('caption',cap,region('caption',None,[X,cy,A,ch]),None,cfg.get('caption_pt',13),11,'ctr')
    if chart:
        record('chart-slot',[X,Y,A,B],None)
        slot=shape(sp,'chart-slot')
        geometry(sub(slot,'p:spPr'),[X,Y,A,B])
    def picture(spec,data,box,ph,role):
        blob,ext,(iw,ih)=data
        u,v,r,t=box
        scale=min(r/iw,t/ih)
        ib=[u+(r-iw*scale)/2,v+(t-ih*scale)/2,iw*scale,ih*scale]
        record(role,ib,ph,pixels=[iw,ih],ppi=round(72/scale),sha256=hashlib.sha256(blob).hexdigest())
        if 72/scale<100:
            warn(role+' below 100 ppi: inspect axes and labels at presentation size')
        if min(ib[2:])<48:
            warn(role+' short side below 48 pt: inspect legibility and adjust the layout')
        media='ppt/media/figure-'+hashlib.sha256(blob).hexdigest()[:18]+'.'+ext
        parts[media]=blob
        pic=shape(sp,role,ph,'pic')
        pic.find('./*/p:cNvPr',NS).set('descr',value(spec.get('alt') or spec.get('caption') or s['title']))
        fill=sub(pic,'p:blipFill')
        sub(fill,'a:blip').set(q('r:embed'),link(rel,'image','../media/'+pos.basename(media)))
        sub(sub(fill,'a:stretch'),'a:fillRect')
        geometry(sub(pic,'p:spPr'),ib)
        return ib
    if fig:
        picture(fig,single,[X,Y,A,B],visualph,'figure')
    if grid:
        # For three images maximize the smallest fitted image area across candidate grids.
        loaded=[loadpic(spec,'figure-'+str(j+1)) for j,spec in enumerate(grid)]
        gap=10
        cp=float(cfg.get('caption_pt',13))
        def dimensions(cols):
            rows=math.ceil(len(grid)/cols)
            cw=max(1,(A-gap*(cols-1))/cols)
            ch=max(1,(B-gap*(rows-1))/rows)
            needed=max([0]+[fit([spec['caption']],[0,0,cw,ch],cp,cp)[1]+5
                                  for spec in grid if spec.get('caption')])
            reserved=min(needed,max(18,ch*.30))
            free=max(1,ch-reserved)
            fitareas=[]
            for data in loaded:
                if data:
                    a,b=data[2]
                    fitareas.append(a*b*min(cw/a,free/b)**2)
            return min(fitareas or [0]),cw,ch,reserved,free
        cols=max([2,3] if len(grid)==3 else [2],key=lambda k:dimensions(k)[0])
        _,cw,ch,reserved,free=dimensions(cols)
        report['grid']={'columns':cols,'rows':math.ceil(len(grid)/cols),'gap_pt':gap}
        for j,(spec,data) in enumerate(zip(grid,loaded)):
            if not data:
                continue
            row,col=divmod(j,cols)
            last=min(cols,len(grid)-row*cols)
            u=X+(cols-last)*(cw+gap)/2+col*(cw+gap)
            v=Y+row*(ch+gap)
            suf='-'+str(j+1)
            ph=cells[j] if j<len(cells) else None
            # Keep the labels on one baseline per row without stretching unequal panels.
            rowdata=loaded[row*cols:(row+1)*cols]
            tallest=max(min(free,cw*d[2][1]/d[2][0]) for d in rowdata if d)
            height=min(free,cw*data[2][1]/data[2][0])
            baseline=v+(free+tallest)/2
            box=region('figure'+suf,None,[u,baseline-height,cw,height])
            ib=picture(spec,data,box,ph,'figure'+suf)
            if spec.get('caption'):
                cb=[u,ib[1]+ib[3]+3,cw,max(1,reserved-3)]
                text('caption'+suf,spec['caption'],region('caption'+suf,None,cb),None,cp,11,'ctr')
    if table:
        cols=len(table[0])
        if not cols or any(len(row)!=cols or isinstance(row,str) for row in table):
            raise ValueError('Table needs rectangular rows including a header')
        weights=[min(30,max(5,max(width(row[k]) for row in table))) for k in range(cols)]
        widths=[A*(.35/cols+.65*v/sum(weights)) for v in weights]
        pt=float(cfg.get('table_pt',17))
        limit=float(cfg.get('min_table_pt',13))
        if pt<limit:
            report['adjustments'].append(dict(role='table',before=pt,after=limit,reason='minimum point size'))
            pt=limit
        while True:
            heights=[max(fit([str(c)],[0,0,cw-10,B],pt,pt)[1] for c,cw in zip(row,widths))+9 for row in table]
            if sum(heights)<=B or pt<=limit:
                break
            pt=max(limit,pt-1)
        if sum(heights)>B:
            warn('Table overflow risk. Reduce rows or columns or relocate to a larger content area')
        rh=[v+min(14,max(0,(B-sum(heights))/len(table))) for v in heights]
        area=[X,Y,A,sum(rh)]
        record('table',area,visualph,pt)
        frame=shape(sp,'table',visualph,'graphicFrame')
        geometry(frame,area,True)
        tbl=sub(sub(sub(frame,'a:graphic'),'a:graphicData',uri=NS['a'].replace('/main','/table')),'a:tbl')
        sub(tbl,'a:tblPr',firstRow=1,bandRow=0)
        grid=sub(tbl,'a:tblGrid')
        for cw in widths:
            sub(grid,'a:gridCol',w=round(cw*EMU))
        for j,row in enumerate(table):
            tr=sub(tbl,'a:tr',h=round(rh[j]*EMU))
            for k,c in enumerate(row):
                tc=sub(tr,'a:tc')
                tb=sub(tc,'a:txBody')
                sub(tb,'a:bodyPr')
                sub(tb,'a:lstStyle')
                par=sub(tb,'a:p')
                sub(par,'a:pPr',algn='l' if k==0 else 'ctr')
                run(par,c,pt,cfg,bold=not j,color='tx1' if j else 'bg1')
                prop=sub(tc,'a:tcPr',marL=5*EMU,marR=5*EMU,marT=2*EMU,marB=2*EMU,anchor='ctr')
                sub(sub(prop,'a:solidFill'),'a:schemeClr',val='bg1' if j else 'tx1')
    if marks:branding.place(info,marks,sp,rel)
    slide=f'ppt/slides/slide{i}.xml'
    parts[slide]=xml(sld)
    parts[relfile(slide)]=xml(rel)
    notes,nsp=tree('notes')
    inherited=info.get('notes_roles',{})
    thumb=shape(nsp,'Slide image',inherited.get('sldImg',{'attrs':dict(type='sldImg')}))
    sub(thumb,'p:spPr')
    speaker=shape(nsp,'Speaker notes',inherited.get('body',{'attrs':dict(type='body',idx='1')}))
    sub(speaker,'p:spPr')
    tb=sub(speaker,'p:txBody')
    sub(tb,'a:bodyPr')
    sub(tb,'a:lstStyle')
    speech=value(s.get('notes',''))
    if source and source not in speech:
        speech+='\n\n'+source
    for line in speech.split('\n'):
        run(sub(tb,'a:p'),line,12,{})
    nr=E.Element(q('pkg:Relationships'))
    link(nr,'notesMaster',pos.relpath(notesmaster,'ppt/notesSlides'))
    link(nr,'slide',f'../slides/slide{i}.xml')
    nfile=f'ppt/notesSlides/notesSlide{i}.xml'
    parts[nfile]=xml(notes)
    parts[relfile(nfile)]=xml(nr)
    return report

def notes_master(parts,theme):
    path='ppt/notesMasters/notesMaster1.xml'
    root,sp=tree('notesMaster')
    for role,box,idx in [('sldImg',[42,45,456,270],0),('body',[42,340,456,325],1)]:
        obj=shape(sp,role,{'attrs':{'type':role,'idx':idx}})
        geometry(sub(obj,'p:spPr'),box)
        if role=='body':
            tb=sub(obj,'p:txBody')
            sub(tb,'a:bodyPr')
            sub(tb,'a:lstStyle')
            sub(tb,'a:p')
    colors={k:k for k in ['accent1','accent2','accent3','accent4','accent5','accent6','hlink','folHlink']}
    sub(root,'p:clrMap',bg1='lt1',tx1='dk1',bg2='lt2',tx2='dk2',**colors)
    sub(root,'p:notesStyle')
    parts[path]=xml(root)
    if theme:
        rr=E.Element(q('pkg:Relationships'))
        link(rr,'theme',pos.relpath(theme,pos.dirname(path)))
        parts[relfile(path)]=xml(rr)
    return path

def write_package(parts,types,dest):
    """Keep the OPC transitive closure, not old sample decks, unused media, or cached thumbnails."""
    pending=['']
    keep=set()
    while pending:
        owner=pending.pop()
        if owner in keep:
            continue
        keep.add(owner)
        rp=relfile(owner)
        if rp in parts:
            keep.add(rp)
            pending.extend(k for k in relationships(parts,owner).values() if k in parts)
    for entry in list(types):
        name=unquote(entry.get('PartName','')).lstrip('/')
        if name and name not in keep:
            types.remove(entry)
    parts['[Content_Types].xml']=xml(types)
    keep.add('[Content_Types].xml')
    dest=Path(dest)
    dest.parent.mkdir(parents=True,exist_ok=True)
    with ZipFile(dest,'w',ZIP_DEFLATED) as z:
        for name in sorted(keep):
            if name in parts:
                z.writestr(ZipInfo(name),parts[name],compress_type=ZIP_DEFLATED)

def build(template, slides, dest, style=None):
    """Write a fresh slide list backed by the template's actual master/layout graph."""
    if not slides:
        raise ValueError('Plan has no slides')
    if Path(template).resolve()==Path(dest).resolve():
        raise ValueError('Refusing to overwrite source template')
    parts=read_parts(template)
    if 'ppt/vbaProject.bin' in parts:
        raise ValueError('Use a macro-free PPTX or POTX template')
    import branding
    raw={}
    info=branding.scan(parts,describe(parts),raw)
    info['_sample_raw']=raw
    pres=parse(parts[PRES])
    rel=parse(parts[relfile(PRES)])
    types=parse(parts['[Content_Types].xml'])
    for name in list(parts):
        if name.startswith(('ppt/slides/','ppt/notesSlides/')):
            del parts[name]
    for node in list(pres):
        if node.tag in (q('p:sldIdLst'),q('p:custShowLst')):
            pres.remove(node)
        if node.tag==q('p:extLst'):
            for entry in list(node):
                if any(str(n.tag).endswith('}sectionLst') for n in entry):
                    node.remove(entry)
    for r in list(rel):
        if r.get('Type','').split('/')[-1] in ('slide','commentAuthors','person'):
            rel.remove(r)
    for e in list(types):
        name=e.get('PartName','')
        if name.startswith(('/ppt/slides/','/ppt/notesSlides/')):
            types.remove(e)
        if name=='/'+PRES:
            e.set('ContentType',MIME+'presentation.main+xml')
    def add_type(path,kind):
        if not any(t.get('PartName')=='/'+path for t in types):
            sub(types,'ct:Override',PartName='/'+path,ContentType=MIME+kind+'+xml')
    for ext in ('png','jpeg'):
        if not any(e.get('Extension','').lower()==ext for e in types):
            sub(types,'ct:Default',Extension=ext,ContentType='image/'+ext)
    nm=pres.find('./p:notesMasterIdLst/p:notesMasterId',NS)
    if nm is None:
        path=notes_master(parts,info['masters'][0]['theme'])
        nml=pres.find(q('p:notesMasterIdLst'))
        if nml is None:
            nml=E.Element(q('p:notesMasterIdLst'))
            pres.insert(1,nml)
        sub(nml,'p:notesMasterId').set(q('r:id'),link(rel,'notesMaster',pos.relpath(path,'ppt')))
        add_type(path,'notesMaster')
    else:
        path=relationships(parts,PRES)[nm.get(q('r:id'))]
        if path not in parts:
            raise ValueError('Broken template notes master relationship')
    info['notes_roles']={ph['type']:ph for ph in shapes(parse(parts[path]))[0]}
    lst=E.Element(q('p:sldIdLst'))
    pres.insert(list(pres).index(pres.find(q('p:sldSz'))),lst)
    pres.set('firstSlideNum','1')
    reports=[]
    # A long citation widens the source rail for the whole layout, not only one slide.
    maxsource={}
    for s in slides:
        key=choose(info['layouts'],s,{'warnings':[]},style)['id']
        pt=float((s.get('style') or {}).get('source_pt',(style or {}).get('source_pt',10)))
        maxsource[key]=max(maxsource.get(key,0),width(s.get('source',''))*pt*1.05+4)
    for i,s in enumerate(slides,1):
        rep=compose(parts,s,i,info,style,path,maxsource)
        reports.append(rep)
        add_type(f'ppt/slides/slide{i}.xml','slide')
        add_type(f'ppt/notesSlides/notesSlide{i}.xml','notesSlide')
        rid=link(rel,'slide',f'slides/slide{i}.xml')
        sub(lst,'p:sldId',id=255+i).set(q('r:id'),rid)
    parts[PRES]=xml(pres)
    parts[relfile(PRES)]=xml(rel)
    pkg=parse(parts['_rels/.rels'])
    for r in list(pkg):
        if r.get('Type','').endswith(('/thumbnail','/core-properties','/extended-properties','/custom-properties')):
            pkg.remove(r)
    parts['_rels/.rels']=xml(pkg)
    write_package(parts,types,dest)
    return reports
