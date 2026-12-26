"""Create small contact sheets of the supplied sample slides, with roster numbers."""
import argparse, tempfile, json, hashlib, shutil, sys
from pathlib import Path
sys.dont_write_bytecode=True
import proof
from zipfile import ZipFile
from xml.etree import ElementTree as ET

def render(template,work):
    template=Path(template).resolve()
    with ZipFile(template) as z:
        if any(k.lower().endswith('vbaproject.bin') for k in z.namelist()):raise ValueError('Only macro-free presentations')
        ids=ET.fromstring(z.read(proof.PRES)).findall('./p:sldIdLst/p:sldId',proof.NS)
        if not ids:return dict(sheets=[],note='No sample pages. Use layouts.json.')
        refs=proof._rels(z,proof.PRES)
        visible=[i for i,x in enumerate(ids,1) if ET.fromstring(z.read(refs[x.get(proof.RID)][1])).get('show') not in ('false','0')]
    from PIL import Image,ImageDraw
    fitz=proof._fitz()
    office=shutil.which('soffice') or shutil.which('libreoffice')
    if not office:raise RuntimeError('LibreOffice unavailable')
    dest=Path(work).resolve()/'atlas'/hashlib.sha256(template.read_bytes()).hexdigest()[:16]
    dest.mkdir(exist_ok=True,parents=True)
    sheets=[]
    with tempfile.TemporaryDirectory(dir=dest) as td:
        tmp=Path(td)
        shutil.copyfile(template,tmp/'input.pptx')
        proof._call([office,'-env:UserInstallation='+(tmp/'profile').as_uri(),'--headless','--norestore','--convert-to','pdf:impress_pdf_Export','--outdir',tmp,tmp/'input.pptx'],120)
        with fitz.open(str(tmp/'input.pdf')) as pdf:
            if len(pdf)==len(ids):visible=list(range(1,len(ids)+1))
            if len(pdf)!=len(visible):raise ValueError('Rendered slide count does not match template roster')
            for i in range(0,len(pdf),12):
                page_ids=visible[i:i+12]
                sheet=Image.new('RGB',(1080,((len(page_ids)+2)//3)*282),'#eeeeee')
                label=ImageDraw.Draw(sheet)
                for j,n in enumerate(page_ids):
                    pg=pdf[i+j];s=min(348/pg.rect.width,254/pg.rect.height)
                    pix=pg.get_pixmap(matrix=fitz.Matrix(s,s),colorspace=fitz.csRGB,alpha=False)
                    x,y=j%3*360,j//3*282
                    label.text((x+6,y+3),'Slide '+str(n),fill='#161b26')
                    sheet.paste(Image.frombytes('RGB',(pix.width,pix.height),pix.samples),(x+6,y+21))
                file=dest/('sheet-%03d.jpg'%(i//12+1));sheet.save(file,quality=90)
                sheets.append(dict(path=str(file),slides=page_ids))
    return dict(sheets=sheets,omitted=[n for n in range(1,len(ids)+1) if n not in visible])

if __name__=='__main__':
    c=argparse.ArgumentParser(description=__doc__);c.add_argument('template');c.add_argument('--work',default='/app/work')
    a=c.parse_args()
    try:print(json.dumps(render(a.template,a.work),ensure_ascii=False))
    except Exception as ex:print(json.dumps({'warning':str(ex),'fallback':'Inspect the original file and layouts.json.'}));sys.exit(2)
