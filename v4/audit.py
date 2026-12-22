"""Reopen the actual files. No dependency on the generator or its scores."""
import sys, json, re, math, hashlib, argparse, unicodedata, shutil, subprocess
from pathlib import Path
from itertools import combinations
from zipfile import ZipFile
from lxml import etree as ET
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER as P
from pptx.opc.constants import RELATIONSHIP_TYPE as RT

def sha(b): return hashlib.sha256(b).hexdigest()
def norm(t): return ''.join(unicodedata.normalize('NFKC',t).translate(dict.fromkeys(map(ord,'·•‧∙\xad'))).split())
def box(o):
    x,y,w,h=((v or 0)/12700 for v in (o.left,o.top,o.width,o.height))
    a=math.radians(o.rotation or 0)
    dx,dy=abs(math.cos(a)),abs(math.sin(a))
    W,H=w*dx+h*dy,w*dy+h*dx
    return (x+(w-W)/2,y+(h-H)/2,W,H)
def overlap(a,b):
    x,y,w,h=a
    u,v,c,d=b
    return min(x+w,u+c)-max(x,u)>1 and min(y+h,v+d)-max(y,v)>1
def inside(a,b,t=1):
    x,y,w,h=a
    u,v,c,d=b
    return min(c,d)>0 and u>=x-t and v>=y-t and u+c<=x+w+t and v+d<=y+h+t

def visible(o):
    if hasattr(o,'image') or o.has_text_frame and o.text.strip() or o.shape_type==6: return True
    el=o._element
    for name,ref in (('p:spPr','fillRef'),('p:spPr/a:ln','lnRef')):
        if el.xpath(f'./{name}/a:noFill'): continue
        fills=el.xpath(f'./{name}/*[self::a:solidFill or self::a:gradFill or self::a:pattFill or self::a:blipFill]')
        if fills:
            if any(not f.xpath('./*/a:alpha[@val="0"]') for f in fills): return True
        elif el.xpath(f'./p:style/a:{ref}[@idx!="0"]'): return True
    return False

def zone(deck,layout):
    w,h=deck.slide_width.pt,deck.slide_height.pt
    pad=min(w,h)*.035
    l,t,r,b=pad,pad,w-pad,h-pad
    obstacles=[]
    for layer in (layout.slide_master,layout):
        hidden=layer is not layout and layout._element.get('showMasterSp') in ('0','false')
        for o in layer.shapes:
            if o.is_placeholder:
                if o.placeholder_format.type not in (P.DATE,P.FOOTER,P.SLIDE_NUMBER,P.HEADER): continue
            elif hidden or not visible(o): continue
            x,y,a,c=rect=box(o)
            if o.is_placeholder and not 0<a*c<w*h*.16: continue
            if a>=w*.96 and c>=h*.96: continue  # full-bleed backdrop
            if min(a,c)<2:
                rect=(x-1,y-1,max(3,a),max(3,c))
            if not overlap(rect,(0,0,w,h)): continue
            obstacles.append(rect)
            if y+c<=.16*h: t=max(t,y+c+pad*.18)
            elif y>=.84*h: b=min(b,y-pad*.18)
            elif x+a<=.12*w: l=max(l,x+a+pad*.18)
            elif x>=.88*w: r=min(r,x-pad*.18)
    return tuple(round(z,2) for z in (l,t,r-l,b-t)),list(dict.fromkeys(obstacles))

def pdf_pages(path):
    try:
        import pdfplumber
        with pdfplumber.open(path) as pdf:
            for p in pdf.pages:
                chars=[(c['text'],(c['x0']+c['x1'])/2,(c['top']+c['bottom'])/2,c['fontname']) for c in p.chars if c['text'].strip()]
                yield p.width,p.height,chars,len(p.images)
        return
    except ImportError: pass
    if not shutil.which('pdftotext'): return
    raw=subprocess.run(['pdftotext','-bbox',str(path),'-'],check=True,capture_output=True,timeout=60).stdout
    root=ET.fromstring(raw,ET.XMLParser(resolve_entities=False,no_network=True))
    for page in root.findall('.//{*}page'):
        words=[(o.text or '',(float(o.get('xMin'))+float(o.get('xMax')))/2,
                (float(o.get('yMin'))+float(o.get('yMax')))/2,'') for o in page.findall('.//{*}word')]
        yield float(page.get('width')),float(page.get('height')),words,None

def read_region(chars,rect,sx,sy):
    # PDF paint order may separate scripts/fonts, or interleave adjacent columns.
    points=[(x*sx,y*sy,t) for t,x,y,_ in chars if inside(rect,(x*sx,y*sy,.01,.01),2)]
    rows=[]
    for x,y,t in sorted(points,key=lambda v:v[1]):
        if not rows or y-rows[-1][0]>6:
            rows.append((y,[]))
        rows[-1][1].append((x,t))
    return [norm(''.join(t for _,_,t in points)),norm(''.join(t for _,line in rows for _,t in sorted(line)))]

def audit(template,deck,pdf=None,ledger=None,pngs=None):
    src,d=Presentation(template),Presentation(deck)
    metrics=dict(pages=len(d.slides),master_parts=0,matched_parts=0,images=0,tables=0,charts=0,
                 overlaps=0,overflow=0,format=0,empty=0,slots=0,render_pages=0)
    issues=[]
    def flag(code,detail='',obj=None,warn=False):
        item=dict(page=i,code=code,object=obj,detail=str(detail)[:200],level='WARN' if warn else 'FAIL')
        if item not in issues:
            issues.append(item)
            if code in metrics: metrics[code]+=1
    i=0
    if not d.slides: flag('empty_deck')
    if (d.slide_width,d.slide_height)!=(src.slide_width,src.slide_height): flag('canvas_changed')
    with ZipFile(template) as a,ZipFile(deck) as b:
        for name in a.namelist():
            if not re.match(r'ppt/(slideMasters/slideMaster|slideLayouts/slideLayout|theme/theme)\d+\.xml$',name):continue
            metrics['master_parts']+=1
            if name in b.namelist() and a.read(name)==b.read(name): metrics['matched_parts']+=1
            else: flag('template_xml',name)
    layouts={str(l.part.partname):(m.part.partname,m.part.part_related_by(RT.THEME).partname)
             for m in src.slide_masters for l in m.slide_layouts}
    rendered=list(pdf_pages(pdf)) if pdf else []
    if not rendered: flag('no_pdf_geometry','install pdfplumber or pdftotext' if pdf else 'no PDF',warn=True)
    elif len(rendered)!=len(d.slides): flag('render_count')
    if pngs is not None and len(pngs)!=len(d.slides): flag('preview_count')
    if ledger and ledger.get('template_sha256')!=sha(Path(template).read_bytes()):flag('template_hash')
    if ledger and len(ledger['pages'])!=len(d.slides): flag('ledger_count')
    if ledger and ledger.get('hashes'):
        for f in [deck,pdf,*(pngs or [])]:
            if f and Path(f).name in ledger['hashes'] and sha(Path(f).read_bytes())!=ledger['hashes'][Path(f).name]:
                flag('file_hash',Path(f).name)
    fonts=set()
    for i,s in enumerate(d.slides,1):
        l=s.slide_layout
        m=l.slide_master
        if layouts.get(str(l.part.partname))!=(m.part.partname,m.part.part_related_by(RT.THEME).partname):flag('binding')
        area,res=zone(d,l)
        q=ledger['pages'][i-1] if ledger and i<=len(ledger['pages']) else {}
        if ledger:
            if q.get('layout_part')!=str(l.part.partname):flag('wrong_layout')
            if not q.get('sources') or not all(q['sources'].values()) or not q.get('claim'):flag('evidence')
            for issue in q.get('flags',[]): flag('plan',issue)
        nf=s.notes_slide.notes_text_frame if s.has_notes_slide else None
        if nf is None or not nf.text.strip():flag('notes_missing')
        elif q and q.get('notes')!=nf.text:flag('notes_changed')
        for key,value in q.get('furniture',{}).items():
            typ=P.FOOTER if key=='footer' else P.SLIDE_NUMBER
            if not any(p.placeholder_format.type==typ and p.text==value for p in s.placeholders):
                flag('footer_changed',key)
        expected={r['id']:r for r in q.get('objects',[])}
        objects={o.shape_id:o for o in s.shapes}
        if not objects:flag('empty_page')
        if set(expected)-objects.keys():flag('object_loss',sorted(set(expected)-objects.keys()))
        bounds={}
        pictures=0
        regions=[]
        if pngs and i<=len(pngs):
            with Image.open(pngs[i-1]) as im:
                if abs(im.width/im.height-d.slide_width/d.slide_height)>.01:flag('png_ratio')
                lo,hi=im.convert('L').getextrema()
                if hi-lo<10:flag('blank_render')
        for oid,o in objects.items():
            r=expected.get(oid,{})
            rect=box(o)
            if r.get('idx') is not None and (not o.is_placeholder or o.placeholder_format.idx!=r['idx']):
                flag('slot_changed',obj=oid)
            if o.is_placeholder:
                if o.placeholder_format.type in (P.FOOTER,P.SLIDE_NUMBER,P.DATE,P.HEADER):
                    if not inside((0,0,d.slide_width.pt,d.slide_height.pt),rect): flag('overflow','footer geometry',oid)
                    continue
                metrics['slots']+=1
                ph=l.placeholders.get(o.placeholder_format.idx)
                if ph is None or ph.placeholder_format.type!=o.placeholder_format.type:flag('slot_type',obj=oid)
                if o.has_text_frame and not o.text.strip():flag('empty',obj=oid)
            if not (o.has_table or o.has_chart or hasattr(o,'image') or o.has_text_frame and o.text.strip()):continue
            bounds[oid]=rect
            if not inside(area,rect) or any(overlap(rect,v) for v in res):flag('overflow','outside safe area',oid)
            if r and any(abs(u-v)>1 for u,v in zip(rect,r['box'])):flag('geometry_changed',obj=oid)
            if hasattr(o,'image'):
                pictures+=1
                metrics['images']+=1
                iw,ih=o.image.size
                if any(abs(c)>.0001 for c in (o.crop_left,o.crop_right,o.crop_top,o.crop_bottom)) or abs(o.width/o.height/(iw/ih)-1)>.002:flag('aspect',obj=oid)
                if r and sha(o.image.blob)!=r.get('sha256'):flag('image_hash',obj=oid)
            elif o.has_chart:
                metrics['charts']+=1
                if r and sha(o.chart.part.blob)!=r.get('sha256'):flag('chart_changed',obj=oid)
                if 'data_sha256' in r and sorted(sha(v.target_part.blob) for v in o.chart.part.rels.values() if not v.is_external)!=r.get('data_sha256'):flag('workbook_changed',obj=oid)
                regions.append(rect)
            else:
                regions.append(rect)
                if o.has_table:
                    metrics['tables']+=1
                    data=[[c.text for c in row.cells] for row in o.table.rows]
                    if r and data!=r.get('rows'):flag('table_changed',obj=oid)
                elif r and o.text!=r.get('text'):flag('text_changed',obj=oid)
                role=r.get('kind') or ('table' if o.has_table else 'title' if s.shapes.title is not None and oid==s.shapes.title.shape_id else 'body')
                floor={'title':20,'table':11,'caption':11}.get(role,14)
                selected=ledger.get('themes',[])[q['master']]['fonts'] if ledger and q and ledger.get('themes') else None
                for run in o._element.xpath('.//a:r'):
                    rp=run.find('{*}rPr')
                    if rp is None or any(rp.find('{*}'+x) is None for x in ('ea','latin','cs')):
                        flag('format','font mapping not explicit',oid,warn=True)
                    elif selected:
                        faces=[rp.find('{*}'+tag).get('typeface') for tag in ('latin','ea','cs')]
                        if faces!=selected['major' if role=='title' else 'minor']:flag('format','font differs from template',oid)
                        if rp.find('{*}solidFill/{*}srgbClr') is not None:flag('format','unlinked RGB override',oid)
                    if rp is not None and rp.get('sz') and int(rp.get('sz'))<100*floor*(.74 if rp.get('baseline') else 1):flag('format','font below floor',oid)
                if re.search(r'\$[^$]+\$', ''.join(t.text or '' for t in o._element.xpath('.//a:t'))):flag('raw_math','raw math',oid)
        for a,b in combinations(bounds,2):
            if overlap(bounds[a],bounds[b]):flag('overlaps',f'{a}/{b}')
        if i<=len(rendered):
            w,h,chars,imgs=rendered[i-1]
            metrics['render_pages']+=1
            if abs(w/h-d.slide_width/d.slide_height)>.003:flag('pdf_ratio')
            if imgs is not None and imgs<pictures:flag('pdf_images')
            painted=norm(''.join(t for t,*_ in chars))
            for oid,rect in bounds.items():
                obj=objects[oid]
                if obj.has_text_frame:
                    tests=[(obj.text,rect)]
                elif obj.has_table:
                    tests=[]
                    y=rect[1]
                    for row in obj.table.rows:
                        x=rect[0]
                        for c,col in zip(row.cells,obj.table.columns):
                            if not c.is_spanned and not c.is_merge_origin:
                                tests.append((c.text,(x,y,col.width.pt,row.height.pt)))
                            x+=col.width.pt
                        y+=row.height.pt
                else: continue
                for value,r in tests:
                    strings=read_region(chars,r,d.slide_width.pt/w,d.slide_height.pt/h)
                    raw=norm(value)
                    if raw and not any(raw in t or (oid in q.get('uppercase',[]) and raw.upper() in t) for t in strings):
                        if raw in painted and any(t and raw.startswith(t) for t in strings):
                            flag('overflow','rendered text extends beyond its box',oid)
                        else: flag('pdf_text','verify rendered content: '+raw[:42],oid)
            outside=[]
            for t,x,y,font in chars:
                if font:fonts.add(font.split('+')[-1])
                pos=(x*d.slide_width.pt/w,y*d.slide_height.pt/h,.01,.01)
                if not any(inside(r,pos,2) for r in regions+res):outside.append(t)
            if outside:flag('overflow','PDF outside text regions: '+''.join(outside)[:60])
    level='FAIL' if any(x['level']=='FAIL' for x in issues) else 'WARN' if issues else 'PASS'
    return dict(status=level,metrics=metrics,issues=issues,pdf_fonts=sorted(fonts))

def main():
    p=argparse.ArgumentParser()
    for name in ['template','deck']:p.add_argument(name,type=Path)
    for name in ['pdf','ledger','out']:p.add_argument('--'+name,type=Path)
    a=p.parse_args()
    try:
        state=json.loads(a.ledger.read_text('utf-8-sig')) if a.ledger else None
        pngs=[a.ledger.parent/Path(n).name for n in state['pngs']] if state and state.get('pngs') else None
        result=audit(a.template,a.deck,a.pdf,state,pngs)
        if a.out:
            if a.out.suffix.lower()!='.json' or a.ledger and a.out.resolve()==a.ledger.resolve():raise ValueError('use a separate JSON report')
            a.out.write_text(json.dumps(result,indent=2,ensure_ascii=False),'utf8')
        print(json.dumps(result,ensure_ascii=True))
        return int(result['status']=='FAIL')
    except Exception as e:
        print(json.dumps(dict(status='FAIL',error=str(e)[:300])))
        return 2
if __name__=='__main__':sys.exit(main())

