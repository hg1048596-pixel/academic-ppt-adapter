"""Copy self-contained native charts or create a chart and XLSX from verified series."""
import io, posixpath as pos, hashlib, math
from zipfile import ZipFile, ZipInfo, ZIP_DEFLATED
from deck import NS, E, q, sub, xml, parse, relfile, target, link, read_parts, relationships, write_package, PRES, shape
NS['c']='http://schemas.openxmlformats.org/drawingml/2006/chart'
NS['x']='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
for n in ('c','x'): E.register_namespace(n,NS[n])
CHART='application/vnd.openxmlformats-officedocument.drawingml.chart+xml'
BOOK='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
TAG='[Content_Types].xml'

def override(types,part,mime):
    if not mime: raise ValueError('missing content type: '+part)
    sub(types,'ct:Override',PartName='/'+part,ContentType=mime)

def book(rows):
    buf=io.BytesIO()
    with ZipFile(buf,'w',ZIP_DEFLATED) as z:
        def put(name,content):z.writestr(ZipInfo(name),content,compress_type=ZIP_DEFLATED)
        ct=E.Element(q('ct:Types'))
        sub(ct,'ct:Default',Extension='rels',ContentType='application/vnd.openxmlformats-package.relationships+xml')
        override(ct,'xl/workbook.xml',BOOK+'.main+xml')
        override(ct,'xl/worksheets/sheet1.xml',BOOK+'.worksheet+xml')
        put(TAG,xml(ct))
        for owner,kind,path in [('','officeDocument','xl/workbook.xml'),('xl/workbook.xml','worksheet','worksheets/sheet1.xml')]:
            rr=E.Element(q('pkg:Relationships'))
            link(rr,kind,path)
            put(relfile(owner),xml(rr))
        wb=E.Element(q('x:workbook'))
        sub(sub(wb,'x:sheets'),'x:sheet',name='Data',sheetId=1).set(q('r:id'),'rId1')
        put('xl/workbook.xml',xml(wb))
        ws=E.Element(q('x:worksheet'))
        sub(sub(ws,'x:cols'),'x:col',min=1,max=len(rows[0]),width=24,customWidth=1)
        data=sub(ws,'x:sheetData')
        for i,values in enumerate(rows,1):
            row=sub(data,'x:row',r=i)
            for j,v in enumerate(values):
                if v is None:continue
                cell=sub(row,'x:c',r=chr(65+j)+str(i))
                if isinstance(v,str):
                    cell.set('t','inlineStr')
                    sub(sub(cell,'x:is'),'x:t').text=v
                else:sub(cell,'x:v').text=str(v)
        put('xl/worksheets/sheet1.xml',xml(ws))
    return buf.getvalue()

def cache(parent,role,kind,formula,values):
    ref=sub(sub(parent,'c:'+role),'c:'+kind+'Ref')
    sub(ref,'c:f').text='Data!'+formula
    c=sub(ref,'c:'+kind+'Cache')
    if kind=='num':sub(c,'c:formatCode').text='General'
    sub(c,'c:ptCount',val=len(values))
    for j,v in enumerate(values):
        if v is not None:sub(sub(c,'c:pt',idx=j),'c:v').text=str(v)

def _font(node,style):
    pt=float(style.get('chart_pt',14))
    lower=float(style.get('min_chart_pt',0))
    # Leave room for Office/PDF unit conversions when enforcing a hard floor.
    node.set('sz',str(round(100*max(pt,lower+.1))))
    for key,tag in (('font','a:latin'),('ea_font','a:ea')):
        if style.get(key):
            sub(node,tag,typeface=style[key])

def _label_style(node,style):
    tx=sub(node,'c:txPr')
    sub(tx,'a:bodyPr')
    sub(tx,'a:lstStyle')
    p=sub(tx,'a:p')
    _font(sub(sub(p,'a:pPr'),'a:defRPr'),style)

def create(parts,types,idx,c,source,style=None):
    style=style or {}
    kind=c.get('type','column')
    if kind not in ('line','column','bar'):raise ValueError('chart type needs line, column or bar')
    cats=list(map(str,c['categories']))
    series=c['series']
    if not (cats and 1<=len(series)<=25):raise ValueError('empty categories or expected 1-25 series')
    names=[str(s['name']) for s in series]
    if len(set(names))!=len(names):raise ValueError('duplicate series headers')
    unit=str(c.get('unit','')).strip()
    for s in series:
        vals=s['values']
        if len(vals)!=len(cats) or not any(v is not None for v in vals):raise ValueError('length or missing data: '+s['name'])
        if not all(v is None or (type(v) in (int,float) and math.isfinite(v)) for v in vals):raise ValueError('values need finite numbers or null')
    rows=[[str(c.get('category','Category'))]+names]+[[v]+[s['values'][k] for s in series] for k,v in enumerate(cats)]
    root=E.Element(q('c:chartSpace'))
    ch=sub(root,'c:chart')
    sub(ch,'c:autoTitleDeleted',val=1)
    plot=sub(ch,'c:plotArea')
    sub(plot,'c:layout')
    line=kind=='line'
    horiz=kind=='bar'
    plotkind=sub(plot,'c:lineChart' if line else 'c:barChart')
    if not line:sub(plotkind,'c:barDir',val='bar' if horiz else 'col')
    sub(plotkind,'c:grouping',val='standard' if line else 'clustered')
    sub(plotkind,'c:varyColors',val=0)
    for k,s in enumerate(series):
        ser=sub(plotkind,'c:ser')
        sub(ser,'c:idx',val=k)
        sub(ser,'c:order',val=k)
        col=chr(66+k)
        cache(ser,'tx','str',f'${col}$1',[names[k]])
        if line:
            sub(sub(ser,'c:marker'),'c:symbol',val='circle')
        cache(ser,'cat','str',f'$A$2:$A${len(cats)+1}',cats)
        cache(ser,'val','num',f'${col}$2:${col}${len(cats)+1}',s['values'])
        if line:sub(ser,'c:smooth',val=0)
    for v in (101,102):sub(plotkind,'c:axId',val=v)
    for cat in (True,False):
        ax=sub(plot,'c:catAx' if cat else 'c:valAx')
        sub(ax,'c:axId',val=101 if cat else 102)
        sub(sub(ax,'c:scaling'),'c:orientation',val='minMax')
        sub(ax,'c:delete',val=0)
        sub(ax,'c:axPos',val='l' if cat==horiz else 'b')
        if not cat:
            sub(ax,'c:majorGridlines')
            if unit:
                title=sub(ax,'c:title')
                rich=sub(sub(title,'c:tx'),'c:rich')
                sub(rich,'a:bodyPr')
                sub(rich,'a:lstStyle')
                run=sub(sub(rich,'a:p'),'a:r')
                _font(sub(run,'a:rPr'),style)
                sub(run,'a:t').text=unit
                sub(title,'c:overlay',val=0)
        sub(ax,'c:tickLblPos',val='nextTo')
        _label_style(ax,style)
        sub(ax,'c:crossAx',val=102 if cat else 101)
        sub(ax,'c:crosses',val='autoZero')
        if not cat:sub(ax,'c:crossBetween',val='between')
    if len(series)>1:
        legend=sub(ch,'c:legend')
        sub(legend,'c:legendPos',val='b')
        sub(legend,'c:overlay',val=0)
        _label_style(legend,style)
    sub(ch,'c:plotVisOnly',val=1)
    sub(ch,'c:dispBlanksAs',val='gap')
    path=f'ppt/charts/series-{idx}.xml'
    targetbook=f'ppt/embeddings/series-{idx}.xlsx'
    rr=E.Element(q('pkg:Relationships'))
    _label_style(root,style)
    ext=sub(root,'c:externalData')
    ext.set(q('r:id'),link(rr,'package','../embeddings/'+pos.basename(targetbook)))
    sub(ext,'c:autoUpdate',val=0)
    parts[path]=xml(root)
    parts[relfile(path)]=xml(rr)
    parts[targetbook]=book(rows+[[],['Source',source],['Unit',unit]])
    override(types,path,CHART)
    override(types,targetbook,BOOK)
    return path

def transfer(parts,types,idx,c):
    donor=read_parts(c['file'])
    listing=parse(donor[PRES]).findall('p:sldIdLst/p:sldId',NS)
    n,k=int(c['slide']),int(c.get('index',1))
    if min(n,k)<1:raise ValueError('one-based chart selection')
    slide=relationships(donor,PRES)[listing[n-1].get(q('r:id'))]
    element=parse(donor[slide]).findall('.//c:chart',NS)[k-1]
    chart=relationships(donor,slide)[element.get(q('r:id'))]
    ct=parse(donor[TAG])
    defaults={e.get('Extension'):e.get('ContentType') for e in ct}
    specific={e.get('PartName'):e.get('ContentType') for e in ct}
    seen={}
    def graft(old):
        if old in seen:return seen[old]
        name=pos.basename(old)
        if not name.lower().endswith(('.xlsx','.xml','.png','.jpeg','.jpg','.svg','.emf','.wmf')):raise ValueError('unsupported chart dependency '+name)
        new=f'ppt/charts/import-{idx}-{len(seen)}-'+name
        if old.endswith('.xlsx'):
            new=new.replace('ppt/charts/','ppt/embeddings/')
            with ZipFile(io.BytesIO(donor[old])) as z:
                if any('externalLinks/' in p or 'vbaProject' in p for p in z.namelist()):raise ValueError('inspect linked or macro-enabled data separately')
        seen[old]=new
        parts[new]=donor[old]
        override(types,new,specific.get('/'+old,defaults.get(name.rsplit('.',1)[-1])))
        if relfile(old) in donor:
            rr=parse(donor[relfile(old)])
            for r in rr:
                if r.get('TargetMode')=='External':raise ValueError('external chart relationship, provide verified data')
                child=graft(target(old,r.get('Target')))
                r.set('Target',pos.relpath(child,pos.dirname(new)))
            parts[relfile(new)]=xml(rr)
        return new
    return graft(chart)

def install(path,slides):
    parts=read_parts(path)
    ct=parse(parts[TAG])
    records=[]
    for i,s in enumerate(slides,1):
        if not s.get('chart_from'):continue
        rep=dict(page=i,warnings=[])
        records.append(rep)
        try:
            ref=f'ppt/slides/slide{i}.xml'
            slide=parse(parts[ref])
            tree=slide.find('p:cSld/p:spTree',NS)
            slot=next(el for el in tree.findall('p:sp',NS) if el.find('p:nvSpPr/p:cNvPr',NS).get('name')=='chart-slot')
            xf=slot.find('p:spPr/a:xfrm',NS)
            name=create(parts,ct,i,s['chart'],s.get('source',''),s.get('style')) if s.get('chart') else transfer(parts,ct,i,s['chart_from'])
            rr=parse(parts[relfile(ref)])
            rid=link(rr,'chart',pos.relpath(name,'ppt/slides'))
            frame=shape(tree,'Editable chart',kind='graphicFrame')
            frame.find('p:nvGraphicFramePr/p:cNvPr',NS).set('id',slot.find('p:nvSpPr/p:cNvPr',NS).get('id'))
            xf.tag=q('p:xfrm')
            frame.append(xf)
            gd=sub(sub(frame,'a:graphic'),'a:graphicData',uri=NS['c'])
            sub(gd,'c:chart').set(q('r:id'),rid)
            tree.remove(slot)
            parts[ref]=xml(slide)
            parts[relfile(ref)]=xml(rr)
            root=parse(parts[name])
            rep.update(part=name,sha256=hashlib.sha256(parts[name]).hexdigest(),cache=[])
            for ser in root.findall('.//c:ser',NS):
                vals={}
                for key in ('tx','cat','val','xVal','yVal'):
                    field=ser.find('c:'+key,NS)
                    if field is not None:vals[key]={v.get('idx'):v.findtext('c:v',namespaces=NS) for v in field.findall('.//c:pt',NS)}
                rep['cache'].append(vals)
            if not rep['cache']:rep['warnings'].append('chart cache unavailable')
            if s.get('chart'):
                model=s['chart']
                if not model.get('unit'):rep['warnings'].append('verify chart unit')
                for j,series in enumerate(model['series']):
                    actual=rep['cache'][j]
                    for key,items in [('tx',[series['name']]),('cat',model['categories']),('val',series['values'])]:
                        if actual[key]!={str(k):str(v) for k,v in enumerate(items) if v is not None}:rep['warnings'].append('chart cache mismatch: '+key)
        except Exception as exc:rep['warnings'].append('chart not verified: '+repr(exc))
    write_package(parts,ct,path)
    return records
