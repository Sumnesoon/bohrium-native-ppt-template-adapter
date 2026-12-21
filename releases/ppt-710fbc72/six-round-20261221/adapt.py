"""Native template composition. Coordinates in points; indices are local to each master."""
import argparse, hashlib, json, math, re, shutil, subprocess, tempfile, unicodedata
from io import BytesIO
from pathlib import Path
from itertools import combinations
from functools import lru_cache
from lxml import etree as ET
from PIL import Image, ImageDraw
import pptx
from native import chart_frame, chart_label_candidates, digest_part, emit_run, signature, table_signature, text_plan
from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER as P
from pptx.enum.text import PP_ALIGN, MSO_AUTO_SIZE, MSO_ANCHOR
from pptx.oxml.xmlchemy import OxmlElement
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.util import Pt

def sha(data):
    return hashlib.sha256(data).hexdigest()

def read(path):
    return json.loads(path.read_text(encoding='utf-8-sig'))

def save(path, value):
    with tempfile.NamedTemporaryFile(dir=path.parent, delete=False) as f:
        f.write(json.dumps(value, ensure_ascii=False, indent=2, allow_nan=False).encode())
    Path(f.name).replace(path)

def source(root, name):
    p = (root / name).resolve()
    if not p.is_relative_to(root) or not p.is_file():
        raise ValueError(f'unavailable input: {name}')
    return p

def box(obj):
    return tuple(round((x or 0)/12700, 2) for x in (obj.left,obj.top,obj.width,obj.height))

def emu(rect):
    return tuple(Pt(v) for v in rect)

def overlap(a,b):
    x,y,w,h=a
    X,Y,W,H=b
    return min(x+w,X+W)-max(x,X)>1 and min(y+h,Y+H)-max(y,Y)>1

def contains(a,b):
    x,y,w,h=a
    X,Y,W,H=b
    return X>=x-1 and Y>=y-1 and W>0 and H>0 and X+W<=x+w+1 and Y+H<=y+h+1

def trim(a,b):
    x,y,w,h=a
    X,Y,W,H=b
    return (max(x,X),max(y,Y),min(x+w,X+W)-max(x,X),min(y+h,Y+H)-max(y,Y))

def canvas(deck):
    return (0,0,deck.slide_width.pt,deck.slide_height.pt)

def zone(deck, layout):
    _,_,w,h=canvas(deck)
    m=min(w,h)*.035
    area=(m,m,w-2*m,h-2*m)
    reserved=[]
    for layer in (layout.slide_master,layout):
        for obj in layer.shapes:
            if obj.is_placeholder and obj.placeholder_format.type not in (P.DATE,P.FOOTER,P.SLIDE_NUMBER,P.HEADER):
                continue
            x,y,a,b=r=box(obj)
            if a*b<=0 or a*b>w*h*.14 or not overlap(r,canvas(deck)):
                continue
            if not obj.is_placeholder and not (hasattr(obj,'image') or obj.has_text_frame and obj.text.strip()):
                continue
            reserved.append(r)
            if y+b<=h*.16:
                area=trim(area,(0,y+b+3,w,h))
            elif y>=h*.84:
                area=trim(area,(0,0,w,y-3))
            elif x+a<=w*.12:
                area=trim(area,(x+a+3,0,w,h))
            elif x>=w*.88:
                area=trim(area,(0,0,x-3,h))
    return tuple(round(i,2) for i in area),list(dict.fromkeys(reserved))

def theme(master):
    tree=ET.fromstring(master.part.part_related_by(RT.THEME).blob)
    colors={}
    for node in tree.find('.//{*}clrScheme'):
        if len(node):
            colors[ET.QName(node).localname]=node[0].get('lastClr',node[0].get('val'))
    fonts={}
    for role in ('major','minor'):
        f=tree.find('.//{*}'+role+'Font')
        latin=f.find('{*}latin').get('typeface') or ('+mj-lt' if role=='major' else '+mn-lt')
        ea=f.find('{*}ea').get('typeface') or next((n.get('typeface') for n in f if n.get('script')=='Hans'),None)
        fonts[role]=[latin,ea or ('+mj-ea' if role=='major' else '+mn-ea'),f.find('{*}cs').get('typeface') or latin]
    return dict(fonts=fonts,colors=colors)

def clear(deck):
    ids=deck.slides._sldIdLst
    for item in list(ids):
        deck.part.drop_rel(item.rId)
        ids.remove(item)

def live(slide):
    return {s.placeholder_format.idx:s for s in slide.placeholders if min(box(s)[2:])>0}

def kind(s):
    if s.has_table: return 'table'
    if s.has_chart: return 'chart'
    if hasattr(s,'image'): return 'picture'
    if s.has_text_frame and s.text.strip(): return 'text'
    if s.is_placeholder or s.shape_type==17: return 'empty'
    return 'other'

def cells(obj):
    return [[c.text for c in row.cells] for row in obj.table.rows]

def inspect(d,start=None):
    clear(d)
    _,_,w,h=canvas(d)
    g=math.gcd(round(w),round(h))
    ratio=next((f'{a}:{b}' for a,b in [(16,9),(4,3),(16,10)] if abs(w/h-a/b)<.003),f'{round(w)//g}:{round(h)//g}')
    result=dict(points=[w,h],ratio=ratio,masters=[])
    for i,m in enumerate(d.slide_masters):
        item=dict(master=i,**theme(m),layouts=[])
        result['masters'].append(item)
        for j,l in enumerate(m.slide_layouts):
            s=d.slides.add_slide(l)
            area,res=zone(d,l)
            item['layouts'].append(dict(layout=j,name=l.name,safe=area,reserved=res,
                vertical=bool(l._element.xpath('.//a:bodyPr[@vert and @vert!="horz"]')),
                slots={k:[v.placeholder_format.type.name,*box(v)] for k,v in live(s).items()}))
    clear(d)
    if start:
        result['starting']=[[dict(id=o.shape_id,kind=kind(o),box=box(o),
             content=o.text if kind(o)=='text' else cells(o) if o.has_table else None)
             for o in s.shapes if kind(o)!='empty'] for s in Presentation(start).slides]
    return result

def choose(layouts,row,index):
    """Rank instantiated geometry, with no dependence on layout names or ordering."""
    visual=bool(row.get('figures') or row.get('figure') or row.get('table') or row.get('media'))
    body=row.get('body','')
    body=' '.join(v.get('text','') if isinstance(v,dict) else str(v) for v in body) if isinstance(body,list) else str(body)
    cover=index==0 and not visual and units(body)<105
    def score(layout):
        title=body=picture=subtitle=second=0
        _,_,w,h=layout['safe']
        for typ,*r in layout['slots'].values():
            x,y,a,b=trim(layout['safe'],r)
            if min(a,b)<30 or any(overlap((x,y,a,b),z) for z in layout['reserved']): continue
            size=a*b/(w*h)
            if typ in ('TITLE','CENTER_TITLE'):
                title=max(title,a/w*min(1,b/65))
            elif typ in ('BODY','OBJECT','SUBTITLE'):
                body,second=sorted([body,second,size],reverse=True)[:2]
                if typ=='SUBTITLE': subtitle=1
            elif typ in ('PICTURE','CHART','TABLE'): picture=max(picture,size)
        direction=-1 if layout['vertical']!=bool(row.get('vertical')) else 0
        split=2.4*max(second,picture) if visual and row.get('body') else 0
        return direction+title+2*max(body,picture if visual else 0)+(1.15 if cover else -1)*subtitle+split
    return max(range(len(layouts)),key=lambda j:score(layouts[j]))

def xml(parent,tag,**attrs):
    e=OxmlElement('a:'+tag)
    for k,v in attrs.items(): e.set(k,str(v))
    parent.append(e)
    return e

def units(text):
    return sum(1 if unicodedata.east_asian_width(c) in 'WF' else .31 if c in ' .il,:' else .64 if c.isupper() else .52 for c in text)

def write_text(tf,value,rect,fonts,role,flags,align=None,literal=False):
    seq=value if isinstance(value,list) else str(value).split('\n')
    if not seq: raise ValueError('empty text plan')
    lines=[p if isinstance(p,dict) else {'text':str(p)} for p in seq]
    title=role=='title'
    high,low={'title':(32,20),'body':(21,14),'caption':(15,11),'cell':(19,11)}[role]
    w,h=rect[2]-10,rect[3]-4
    def height(pt):
        total=0
        for p in lines:
            space=max(1,w-(p.get('level',0)+1)*pt if 'level' in p else w)
            total+=sum(max(1,math.ceil(units(t)*pt*1.06/space)) for t in p['text'].splitlines() or [''])*pt*1.23
        return total+max(0,len(lines)-1)*4
    size=next((n for n in range(high,low-1,-1) if height(n)<=h),low)
    if height(size)>h+1: flags.append('overflow estimate: '+str(lines[0]['text'])[:36])
    tf.clear()
    tf.word_wrap=True
    tf.auto_size=MSO_AUTO_SIZE.NONE
    tf.margin_left=tf.margin_right=Pt(4)
    tf.margin_top=tf.margin_bottom=Pt(1)
    centered=role!='body' or (len(lines)<=5 and h>2*height(size))
    tf.vertical_anchor=MSO_ANCHOR.MIDDLE if centered else MSO_ANCHOR.TOP
    for i,line in enumerate(lines):
        p=tf.add_paragraph() if i else tf.paragraphs[0]
        p.space_before=Pt(4 if i else 0)
        p.space_after=Pt(0)
        p.line_spacing=1.0
        if align is not None: p.alignment=align
        elif '_align' in line: p.alignment=line['_align']
        p.level=line.get('level',0)
        pp=p._p.get_or_add_pPr()
        bullet='level' in line
        pp.set('marL',str(Pt((p.level+1)*size if bullet else 0)))
        pp.set('indent',str(-Pt(.8*size) if bullet else 0))
        if bullet: xml(pp,'buChar',char=line.get('_bullet','•'))
        else: xml(pp,'buNone')
        if '_native' in line:
            for entry in line['_native']:
                emit_run(p,entry,size,fonts,title)
            continue
        for token in [line['text']] if literal else re.split(r'(\*\*.*?\*\*|[\^_]\{[^{}]+\})',line['text']):
            if not token: continue
            run=p.add_run()
            bold=not literal and token.startswith('**') and token.endswith('**')
            shift=not literal and token[:2] in ('^{','_{') and token.endswith('}')
            run.text=token[2:-2] if bold else token[2:-1] if shift else token
            run.font.size=Pt(size*.78 if shift else size*.82 if title and i else size)
            if bold or title or line.get('bold'): run.font.bold=True
            rp=run._r.get_or_add_rPr()
            # Theme references follow master color remapping, even on inverse templates.
            if title or role in ('caption','cell') or bold or line.get('bold'):
                accent=title or bold or line.get('bold') or role=='caption'
                xml(xml(rp,'solidFill'),'schemeClr',val='tx2' if accent else 'tx1')
            if shift: rp.set('baseline','30000' if token[0]=='^' else '-25000')
            for tag,font in zip(('latin','ea','cs'),fonts): xml(rp,tag,typeface=font)
    return size

def make_table(s,rect,rows,fonts,flags,placeholder=None):
    if not rows or not rows[0] or any(len(r)!=len(rows[0]) for r in rows):
        raise ValueError('non-rectangular table')
    n,m=len(rows),len(rows[0])
    x,y,w,h=rect
    h=min(h,n*52)
    geom=emu((x,y+(rect[3]-h)/2,w,h))
    if placeholder is not None:
        obj=placeholder.insert_table(n,m)
        obj.left,obj.top,obj.width,obj.height=geom
    else:
        obj=s.shapes.add_table(n,m,*geom)
    table=obj.table
    table.first_row=table.horz_banding=False
    weights=[max(5,max(units(str(v)) for v in col))**.7 for col in zip(*rows)]
    for j,weight in enumerate(weights): table.columns[j].width=Pt(w*weight/sum(weights))
    numeric=[n>1 and all(re.match(r'^[<>=±+\-−\d.]',str(v)) for v in col[1:]) for col in zip(*rows)]
    for i,row in enumerate(rows):
        for j,value in enumerate(row):
            c=table.cell(i,j)
            c.margin_top=c.margin_bottom=Pt(1)
            c.margin_left=c.margin_right=Pt(4)
            t=str(value)
            write_text(c.text_frame,[{'text':t,'bold':not i}],(0,0,table.columns[j].width.pt,h/n),fonts,'cell',flags,PP_ALIGN.RIGHT if numeric[j] else PP_ALIGN.LEFT,literal=True)
            tc=c._tc.get_or_add_tcPr()
            for side,width in [('L',0),('R',0),('T',1.6 if not i else 0),('B',1.6 if i==n-1 else .8 if not i else 0)]:
                line=xml(tc,'ln'+side,w=Pt(width))
                if width: xml(xml(line,'solidFill'),'schemeClr',val='accent1')
                else: xml(line,'noFill')
            xml(tc,'noFill')
    return obj

def table_regions(obj):
    x,y,_,_=box(obj)
    table=obj.table
    xs=[x]
    ys=[y]
    for col in table.columns: xs.append(xs[-1]+col.width.pt)
    for row in table.rows: ys.append(ys[-1]+row.height.pt)
    return [
        dict(at=[i+1,j+1], text=c.text, box=(xs[j],ys[i],
                xs[j+c.span_width]-xs[j],ys[i+c.span_height]-ys[i]))
        for i,row in enumerate(table.rows) for j,c in enumerate(row.cells)
        if not c.is_spanned
    ]

def grid(area,n):
    x,y,w,h=area
    cols=min(range(1,n+1),key=lambda k: abs(math.log(w/k/(h/math.ceil(n/k))/1.4))+.2*(k*math.ceil(n/k)-n))
    rows=math.ceil(n/cols)
    a,b=(w+10)/cols,(h+10)/rows
    for i in range(n):
        yield (x+i%cols*a,y+i//cols*b,a-10,b-10)


def migrate(slide,row,tag,flags):
    texts=[]
    media=[]
    title=slide.shapes.title
    pins=row.get('migration_slots',{})
    if not isinstance(pins,dict) or not all(str(k).isdigit() and type(v) is int for k,v in pins.items()):
        flags.append('invalid migration_slots')
        pins={}
    used=set()
    for obj in slide.shapes:
        marker=str(obj.shape_id)
        try:
            k=kind(obj)
            if k=='empty': continue
            pin={'slot':pins[marker]} if marker in pins else {}
            if k=='text':
                rich=text_plan(obj.text_frame,slide.part,flags,marker)
                if obj.shape_type==1: flags.append(f'{marker}: verify original non-textbox shape styling')
                if title is not None and title.shape_id==obj.shape_id:
                    if pin: flags.append(f'{marker}: migration_slots only binds non-text evidence')
                    row['title']=rich
                else:
                    if pin: flags.append(f'{marker}: migration_slots only binds non-text evidence')
                    texts.extend(rich)
            elif k=='table':
                table=obj.table
                if len(table.rows)*len(table.columns)>144:
                    raise ValueError('native table exceeds 144-cell migration limit')
                entries=[]
                merges=[]
                for i,r in enumerate(table.rows):
                    line=[]
                    for j,c in enumerate(r.cells):
                        if c.is_merge_origin:
                            merges.append([i,j,i+c.span_height-1,j+c.span_width-1])
                        line.append(text_plan(c.text_frame,slide.part,flags,f'{marker}:{i},{j}'))
                    entries.append(line)
                media.append(dict(rows=cells(obj), rich_cells=entries, merges=merges, source=tag,
                    source_id=obj.shape_id,**pin))
            elif k=='picture':
                if any([obj.rotation,obj.crop_left,obj.crop_right,obj.crop_top,obj.crop_bottom]):
                    flags.append(f'{marker}: original framing changed to full uncropped source')
                media.append(dict(blob=obj.image.blob,source=tag,source_id=obj.shape_id,**pin))
            elif k=='chart':
                if abs(float(obj.rotation))>0.1:
                    flags.append(f'{marker}: rotated chart reframed')
                media.append(dict(_chart=obj,source=tag,source_id=obj.shape_id,**pin))
            else: flags.append(f'{marker}: unsupported {k}, retain original')
            if pin: used.add(marker)
        except Exception as e: flags.append(f'{marker}: {e}')
    for missing in set(pins)-used:
        flags.append(f'migration object {missing} not available for binding')
    if texts: row['body']=texts
    row['media']=media
    nf=slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
    row['notes']=nf.text if nf is not None and nf.text else row.get('notes','')
    row['sources']=list(dict.fromkeys(row.get('sources',[])+[tag]))

def preserve_table(table_obj,item,fonts,flags):
    """Rebuild cell topology and readable formatting without importing a foreign table style."""
    table=table_obj.table
    for a,b,c,d in item['merges']:
        table.cell(a,b).merge(table.cell(c,d))
    for i,row in enumerate(item['rich_cells']):
        for j,plan in enumerate(row):
            cell=table.cell(i,j)
            cw=sum(table.columns[x].width.pt for x in range(j,j+cell.span_width))
            ch=sum(table.rows[y].height.pt for y in range(i,i+cell.span_height))
            if cell.is_spanned:
                if any(r['text'].strip() for r in plan):
                    flags.append(f'merged continuation at {i},{j} contained invisible source text')
            write_text(cell.text_frame,plan,(0,0,cw,ch),fonts,'cell',flags,literal=True)


EVIDENCE_LABEL=re.compile(r"(?:\b(fig(?:ure)?|table|tbl)\.?\s*|([图表])\s*)([A-Z]?\d{1,4})([a-z]?)(?![A-Za-z0-9])",re.I)
def evidence_labels(text):
    text=unicodedata.normalize('NFKC',text)
    return {(('figure' if (a and a.lower().startswith('fig')) or b=='图' else 'table'),
             n.lower(),p.lower()) for a,b,n,p in EVIDENCE_LABEL.findall(text)}

@lru_cache(maxsize=32)
def evidence_text(path,page,stamp):
    # Read only the named page/slide; stamp protects direct CLI-library reuse.
    ext=path.suffix.lower()
    if ext=='.pdf' and shutil.which('pdftotext'):
        return subprocess.run(['pdftotext','-f',str(page),'-l',str(page),'-enc','UTF-8',str(path),'-'],
            capture_output=True,timeout=15,check=True).stdout.decode('utf-8','replace')
    if ext=='.pptx':
        slide=Presentation(path).slides[page-1]
        return '\n'.join(s.text if s.has_text_frame else '\n'.join(v for row in cells(s) for v in row)
                     for s in slide.shapes if s.has_text_frame or s.has_table)
    if ext in ('.txt','.md','.csv','.tsv') and path.stat().st_size<=4_000_000:
        return path.read_text(encoding='utf-8-sig')
    raise ValueError('evidence label or excerpt not independently extractable')

def evidence_anchor(root, anchor):
    """Verify locality, location, and an optional exact excerpt; not scientific review."""
    if isinstance(anchor, str):
        match = re.fullmatch(r"(.+?\.(?:pdf|txt|md|csv|tsv|pptx))\s+(.+)", anchor, re.I)
        if not match:
            return False, 'use file plus an exact page/section/figure locator'
        anchor = dict(file=match[1], locator=match[2])
    if not isinstance(anchor, dict) or not all(isinstance(anchor.get(k), str) and anchor[k].strip()
                                                for k in ('file', 'locator')):
        return False, 'missing evidence file or locator'
    try:
        p = source(root, anchor['file'])
        locator = anchor['locator']
        ext = p.suffix.lower()
        page = anchor.get('page')
        if ext in ('.pdf', '.pptx'):
            pages={int(v) for v in re.findall(r'(?:\bp(?:age)?\.?\s*|\bslide\s*|第\s*)(\d+)(?:\s*页)?', locator, re.I)}
            if len(pages)>1 or (page is not None and pages and page not in pages):
                return False, 'locator page conflicts with the machine-readable evidence page'
            if page is None and pages:
                page=next(iter(pages))
        if ext in ('.pdf','.pptx') and (type(page) is not int or page < 1):
            return False, 'give a 1-based physical evidence page'
        if ext == '.pdf':
            info=shutil.which('pdfinfo')
            if not info:
                return False, 'cannot independently inspect evidence PDF'
            x=subprocess.run([info,str(p)], capture_output=True, text=True, timeout=10, check=True)
            n=re.search(r'^Pages:\s+(\d+)',x.stdout,re.M)
            if not n or page>int(n[1]):
                return False, 'evidence PDF page is out of range'
        elif ext == '.pptx' and page > len(Presentation(p).slides):
            return False, 'evidence PPTX slide is out of range'
        excerpt=anchor.get('excerpt')
        want=evidence_labels(locator)
        if excerpt is not None or want:
            body=evidence_text(p,page,p.stat().st_mtime_ns)
            found=evidence_labels(body)
            for ty,n,panel in sorted(want):
                if not any(k==ty and v==n and (not panel or suffix==panel) for k,v,suffix in found):
                    return False, f'evidence label {ty} {n}{panel} not found on the named page/section'
            if excerpt is not None:
                if not isinstance(excerpt,str) or not excerpt.strip():
                    return False, 'empty or invalid excerpt'
                if ' '.join(excerpt.split()) not in ' '.join(body.split()):
                    return False, 'excerpt missing from named evidence location'
        label=anchor['file']+' '+locator
        return True, label
    except (ValueError, OSError, subprocess.SubprocessError) as e:
        return False, str(e)

def compose(deck,slide,row,q,refs,fonts):
    area,res=zone(deck,slide.slide_layout)
    q.update(safe=area,reserved=res,changes=[],objects=[])
    flags=q['flags']
    slots=live(slide)
    x,y,w,h=area
    titles=[k for k,v in slots.items() if v.placeholder_format.type in (P.TITLE,P.CENTER_TITLE)]
    bodies=[k for k,v in slots.items() if k not in titles and v.has_text_frame and v.placeholder_format.type in (P.OBJECT,P.BODY,P.SUBTITLE)]
    bodies.sort(key=lambda k:-slots[k].width*slots[k].height)
    text={int(k):v for k,v in row.get('slots',{}).items()}
    t=titles[0] if titles else -1
    b=bodies[0] if bodies else -2
    if row.get('title'): text[t]=row['title']
    if row.get('body'):
        if q['auto_layout'] and len(bodies)>1 and (row.get('figures') or row.get('media') or row.get('figure') or row.get('table')):
            b=bodies[1]
        text[b]=row['body']
    media=row.get('media',[])+row.get('figures',[])
    if row.get('figure'): media.append(row['figure'])
    if row.get('table'): media.append(row['table'])
    if row.get('figure_required') and not any('rows' not in a and '_chart' not in a for a in media): flags.append('missing required figure')
    tags=list(dict.fromkeys(row.get('sources',[])+[a.get('source') for a in media]))
    if not tags or not all(refs.get(k) for k in tags): flags.append('unresolved evidence')
    title_claim=text.get(t)
    if isinstance(title_claim,list): title_claim=' '.join(v['text'] if isinstance(v,dict) else str(v) for v in title_claim)
    q.update(sources={k:refs.get(k) for k in tags if k},claim=row.get('claim') or title_claim,seconds=row.get('seconds'))
    if not q['claim']: flags.append('missing claim')
    if not row.get('sources'): flags.append('missing slide evidence')
    notes=row.get('notes','')
    if not notes: flags.append('missing notes')
    if not q.get('original'):
        notes+='\n'+'\n'.join(f'{k}: {refs[k]}' for k in tags if k in refs)
    nf=slide.notes_slide.notes_text_frame
    if nf is not None: nf.text=notes
    q['notes']=notes
    rects={}
    for k in text:
        if k in titles+bodies:
            rects[k]=trim(area,box(slots[k]))
        elif k==t or k==b:
            rects[k]=(x,y,w,h*.18) if k==t else (x,y+h*.21,w,h*.79)
            q['changes'].append(f'fallback editable text box {k}')
        else: flags.append(f'no text slot {k}')
    # Bind requested media IDs before looking for an automatic free bay.
    # Slot numbers are indices on this slide, not shape IDs or layout indices.
    placements=[]
    occupied=list(rects.values())
    pinned=set()
    def wanted_kind(item):
        return P.CHART if '_chart' in item else P.TABLE if 'rows' in item else P.PICTURE
    def usable(k,items):
        if k not in slots or k in pinned or k in text or k in titles: return None
        slot=slots[k]
        kind=slot.placeholder_format.type
        if kind not in (P.OBJECT,P.BODY) and (len(items)!=1 or kind!=wanted_kind(items[0])):
            return None
        rect=trim(area,box(slot))
        if min(rect[2:])<=45 or any(overlap(rect,a) for a in occupied+res): return None
        return rect
    def native(k,item):
        obj=slots[k]
        method='insert_table' if 'rows' in item else 'insert_picture'
        return obj if obj.placeholder_format.type==wanted_kind(item) and ('_chart' in item or hasattr(obj,method)) else None
    def register(k,items):
        region=usable(k,items)
        if region is None: return False
        pinned.add(k)
        occupied.append(region)
        if len(items)==1: placements.append((items[0],region,native(k,items[0]),k))
        else: placements.extend((item,r,None,k) for item,r in zip(items,grid(region,len(items))))
        return True
    flexible=[]
    container=row.get('media_slot')
    for item in media:
        if 'slot' not in item: flexible.append(item); continue
        k=item['slot']
        if type(k) is not int or not register(k,[item]):
            flags.append(f'requested media slot {k!r} unavailable/incompatible; retained only as fallback')
            flexible.append(item)
        elif native(k,item) is None:
            q['changes'].append(f'media positioned in generic slot {k}; no specialized placeholder')
    if flexible and container is not None:
        if type(container) is int and register(container,flexible): flexible=[]
        else: flags.append(f'requested media bay {container!r} unavailable/incompatible')
    elif container is not None and media:
        flags.append('media_slot is redundant with per-item slot pins')
    if flexible and container is None:
        # Keep each image/table/chart in an independent, aspect-suitable native
        # bay before trying a shared generic bay. Resolve deterministic ties by
        # larger usable area, input order, and then idx.
        def aspect(item):
            try:
                if '_chart' in item:
                    _,_,iw,ih=box(item['_chart'])
                elif 'rows' in item:
                    return 1.5*max(1,len(item['rows'][0]))/max(1,len(item['rows']))
                else:
                    data=BytesIO(item['blob']) if 'blob' in item else source(q['_root'],item['file'])
                    with Image.open(data) as im: iw,ih=im.size
                return iw/ih
            except (OSError,TypeError,ValueError,ZeroDivisionError,IndexError):
                return 1.
        choices=[]
        for index,item in enumerate(flexible):
            a=aspect(item)
            for k in slots:
                if native(k,item) is None: continue
                rect=usable(k,[item])
                if rect is None: continue
                _,_,w,h=rect
                if item.get('caption'): h-=28 if units(item['caption'])*15<w-10 else 46
                if h<=45: continue
                stretch=abs(math.log(w/h/a))
                choices.append((stretch,-w*h,index,k))
        used=set()
        for _,_,i,k in sorted(choices):
            if i not in used and register(k,[flexible[i]]): used.add(i)
        flexible=[item for i,item in enumerate(flexible) if i not in used]
    if flexible:
        free=sorted(slots,key=lambda k:(
            not (len(flexible)==1 and slots[k].placeholder_format.type==wanted_kind(flexible[0])),
            -slots[k].width*slots[k].height))
        if any(register(k,flexible) for k in free):
            flexible=[]
    # No unoccupied bay: carve one editable region from body, or use free canvas.
    if flexible:
        k=next((i for i in rects if i!=t),None)
        if k is not None:
            X,Y,W,H=rects[k]
            if W>1.45*H and W>360:
                rects[k]=(X,Y,.37*W-5,H)
                bay=(X+.37*W+5,Y,.63*W-5,H)
            else:
                band=min(H*.42,max(64,H*.26))
                rects[k]=(X,Y+H-band,W,band)
                bay=(X,Y,W,H-band-6)
            q['changes'].append(f'split slot {k} for evidence')
        else:
            top=rects.get(t,(x,y,w,0))
            bay=max([(x,y,w,top[1]-y-6),(x,top[1]+top[3]+6,w,y+h-top[1]-top[3]-6)],key=lambda a:a[3])
            q['changes'].append('media in remaining safe area')
        placements.extend((item,r,None,None) for item,r in zip(flexible,grid(bay,len(flexible))))
    if not media and t in rects and len(rects)==2:
        other=next(k for k in rects if k!=t)
        a,c=rects[t],rects[other]
        if a[1]>y+.65*h and c[1]>=a[1]+a[3]-1:
            dy=(a[1]+c[1]+c[3]-2*y-h)/2
            for k in (t,other):
                X,Y,W,H=rects[k]
                rects[k]=(X,Y-dy,W,H)
            q['changes'].append('centered text pair in unused picture space')
    def place(rect,content,role,obj=None):
        if min(rect[2:])<=0: raise ValueError(f'invalid {role} region')
        if obj is None: obj=slide.shapes.add_textbox(*emu(rect))
        elif rect!=box(obj): obj.left,obj.top,obj.width,obj.height=emu(rect)
        pt=write_text(obj.text_frame,content,rect,fonts['major' if role=='title' else 'minor'],role,flags,
                      PP_ALIGN.CENTER if role=='caption' else None,literal=bool(q.get('original')))
        if obj.is_placeholder:
            if obj.placeholder_format.type==P.SUBTITLE:
                obj.text_frame.vertical_anchor=MSO_ANCHOR.TOP
                for p in obj.text_frame.paragraphs:
                    for r in p.runs:
                        rp=r._r.get_or_add_rPr()
                        if not rp.xpath('./a:solidFill'):
                            fill=OxmlElement('a:solidFill')
                            xml(fill,'schemeClr',val='tx1')
                            rp.insert(0,fill)
            ph=slide.slide_layout.placeholders.get(obj.placeholder_format.idx)
            if ph is not None and ph._element.xpath('.//a:bodyPr[@vert and @vert!="horz"]') and not row.get('vertical'):
                obj.text_frame._txBody.bodyPr.set('vert','horz')
                q['changes'].append(f'horizontal reading order for {obj.shape_id}')
            if ph is not None and ph._element.xpath('.//a:defRPr[@cap="all"]'):
                q.setdefault('uppercase',[]).append(obj.shape_id)
        rec=dict(id=obj.shape_id,kind=role,pt=pt,text=obj.text,box=box(obj),
                                 idx=obj.placeholder_format.idx if obj.is_placeholder else None)
        if q.get('original'): rec['rich_signature']=signature(obj.text_frame)
        q['objects'].append(rec)
    for k,r in rects.items():
        place(r,text[k],'title' if k in titles or k==t else 'body',slots.get(k))
    for item,r,placeholder,slot_id in placements:
        try:
            X,Y,W,H=r
            caption=item.get('caption')
            if caption:
                band=24 if units(caption)*15<W-10 else 42
                H-=band+4
            if min(W,H)<45: raise ValueError('media region too small')
            if '_chart' in item:
                src=item['_chart']
                orig=box(src)
                if min(orig[2:])<=0: raise ValueError('invalid chart frame')
                ratio=orig[2]/orig[3]
                cw,ch=min(W,H*ratio),min(H,W/ratio)
                if min(cw,ch)<45: raise ValueError('native chart would be unreadably small')
                obj,content_sig,_=chart_frame(src,slide,emu((X+(W-cw)/2,Y+(H-ch)/2,cw,ch)),placeholder)
                rec=dict(kind='chart',chart_signature=content_sig,pdf_candidates=chart_label_candidates(src))
            elif 'rows' in item:
                obj=make_table(slide,(X,Y,W,H),item['rows'],fonts['minor'],
                               [] if 'rich_cells' in item else flags,placeholder)
                if 'rich_cells' in item:
                    preserve_table(obj,item,fonts['minor'],flags)
                rec=dict(kind='table',rows=cells(obj),pdf_cells=table_regions(obj))
                if 'rich_cells' in item:
                    rec['table_signature']=table_signature(obj.table)
            else:
                blob=item['blob'] if 'blob' in item else source(q['_root'],item['file']).read_bytes()
                with Image.open(BytesIO(blob)) as im:
                    iw,ih=im.size
                    im.verify()
                scale=min(W/iw,H/ih)
                a,b=iw*scale,ih*scale
                geom=emu((X+(W-a)/2,Y+(H-b)/2,a,b))
                if placeholder is not None:
                    obj=placeholder.insert_picture(BytesIO(blob))
                    obj.left,obj.top,obj.width,obj.height=geom
                    obj.crop_top=obj.crop_bottom=obj.crop_left=obj.crop_right=0
                else:
                    obj=slide.shapes.add_picture(BytesIO(blob),*geom)
                rec=dict(kind='picture',sha256=sha(blob),aspect=iw/ih)
            q['objects'].append(dict(id=obj.shape_id,box=box(obj),source=item.get('source'),
                                     media_slot=slot_id,native_idx=slot_id if placeholder is not None else None,
                                     source_id=item.get('source_id'),**rec))
            if caption:
                place((X,box(obj)[1]+box(obj)[3]+4,W,band),caption,'caption')
        except Exception as e:
            if item.get('source_id') is not None: flags.append(f"source {item['source_id']}: {e}")
            else: flags.append(f'media: {e}')
    if not q['objects']: flags.append('empty slide')
    if q.get('original'):
        requested={o['source_id'] for o in media if 'source_id' in o}
        actual={o['source_id'] for o in q['objects'] if o.get('source_id') is not None}
        q['source_media_coverage']={'expected':sorted(requested),'preserved':sorted(actual),'missing':sorted(requested-actual)}
        if requested-actual: flags.append('one or more original native evidence objects were not preserved')
    for kind_name,field in [('picture','figure_count'),('table','table_count'),('chart','chart_count')]:
        actual=sum(o['kind']==kind_name for o in q['objects'])
        if field in row and row[field]!=actual:
            flags.append(f"{field}: expected {row[field]}, got {actual}")

def template_fingerprints(layout,cache):
    """Read the specific saved layout/master/theme and locally attached artwork."""
    master=layout.slide_master
    def digest(part):
        name=str(part.partname)
        if name not in cache:
            xml=ET.fromstring(part.blob,parser=ET.XMLParser(resolve_entities=False,no_network=True))
            digest=hashlib.sha256(ET.tostring(xml,method='c14n',exclusive=True,with_comments=False))
            for rid,r in sorted(part.rels.items()):
                if r.reltype not in (RT.IMAGE,getattr(RT,'THEME_OVERRIDE',None)):
                    continue
                dep=r.target_ref.encode('utf-8') if r.is_external else r.target_part.blob
                digest.update((rid+'\0'+r.reltype+'\0'+sha(dep)).encode())
            cache[name]=digest.hexdigest()
        return cache[name]
    parts=dict(layout=layout.part,master=master.part,theme=master.part.part_related_by(RT.THEME))
    return {layer:digest(part) for layer,part in parts.items()}

def audit(deck,pages):
    if len(deck.slides)!=len(pages): raise ValueError('page count mismatch')
    proof_cache={}
    for s,q in zip(deck.slides,pages):
        issues=q['flags']
        if s.slide_layout.part.partname!=q['layout_part'] or s.slide_layout.slide_master.part.partname!=q['master_part']:
            issues.append('template relationship changed')
        if 'template_proof' in q:
            actual=template_fingerprints(s.slide_layout,proof_cache)
            for layer,digest in q['template_proof'].items():
                if actual.get(layer)!=digest: issues.append(f'template {layer} fingerprint changed')
        nf=s.notes_slide.notes_text_frame if s.has_notes_slide else None
        if nf is None or nf.text!=q.get('notes'): issues.append('notes mismatch')
        objs={o.shape_id:o for o in s.shapes}
        for o in objs.values():
            if o.is_placeholder and kind(o)=='empty': issues.append(f'empty slot {o.shape_id}')
            if not contains(q.get('safe',canvas(deck)),box(o)) or any(overlap(box(o),r) for r in q.get('reserved',[])):
                issues.append(f'outside safe area {o.shape_id}')
            if not o.has_chart and any(r.find('{*}rPr/{*}ea') is None for r in o._element.xpath('.//a:r')):
                issues.append(f'unset EA font {o.shape_id}')
            if any(re.search(r'\$[^$]+\$',t.text or '') for t in o._element.xpath('.//a:t')):
                issues.append(f'raw math {o.shape_id}')
        for a,b in combinations(objs.values(),2):
            if overlap(box(a),box(b)): issues.append(f'overlap {a.shape_id}/{b.shape_id}')
        for r in q.get('objects',[]):
            o=objs.get(r['id'])
            if o is None or list(box(o))!=list(r['box']): issues.append(f"geometry changed {r['id']}")
            elif r.get('native_idx') is not None and (not o.is_placeholder or
                    o.placeholder_format.idx!=r['native_idx'] or
                    s.slide_layout.placeholders.get(r['native_idx']) is None):
                issues.append(f"media placeholder relationship changed {r['id']}")
            elif r['kind']=='picture':
                if (sha(o.image.blob)!=r['sha256'] or abs(o.width/o.height/r['aspect']-1)>.001 or
                        any((o.crop_top,o.crop_right,o.crop_bottom,o.crop_left))):
                    issues.append('image mismatch')
            elif r['kind']=='chart':
                if not o.has_chart or digest_part(o.chart.part,RT.CHART)!=r['chart_signature']:
                    issues.append(f"edited/flattened chart or backing workbook mismatch {r['id']}")
            elif r['kind']=='table':
                if not o.has_table or cells(o)!=r['rows'] or (
                    'table_signature' in r and table_signature(o.table)!=r['table_signature']):
                    issues.append('table cells/topology/hyperlinks mismatch')
            elif o.text!=r['text'] or (r['idx'] is not None and (not o.is_placeholder or o.placeholder_format.idx!=r['idx'])) or (
                    'rich_signature' in r and signature(o.text_frame)!=r['rich_signature']):
                issues.append('text/slot/style/hyperlink mismatch')


def validate(spec,v,key='result'):
    """Small offline schema subset. Never dereference remote schemas."""
    if isinstance(spec,list): spec={'required':spec}
    if isinstance(spec,str): spec={'const':spec} if spec.lower().endswith(('.pptx','.pdf','.png')) else {'type':spec}
    if type(spec) is bool: return [] if spec else [key+': forbidden by contract']
    if not isinstance(spec,dict): return [key+': invalid contract']
    supported={'type','enum','const','properties','required','additionalProperties',
               'minProperties','maxProperties','items','minItems','maxItems','uniqueItems',
               'minimum','maximum','exclusiveMinimum','exclusiveMaximum','multipleOf',
               'minLength','maxLength','pattern'}
    annotations={'title','description','default','examples','example','filename','format',
                 '$schema','$id','$comment','$defs','definitions','readOnly','writeOnly','deprecated'}
    errors=[]
    extra=sorted(set(spec)-supported-annotations)
    if extra: errors.append(key+': unsupported schema keywords: '+', '.join(extra))
    types={'string':(str,), 'path':(str,), 'boolean':(bool,), 'number':(int,float),
           'integer':(int,), 'array':(list,), 'object':(dict,), 'null':(type(None),)}
    typ=spec.get('type')
    options=typ if isinstance(typ,list) else [typ]
    if v is None and 'null' not in options and typ is not None: return errors+[key+': missing']
    if typ and not any(isinstance(t,str) and type(v) in types.get(t,()) for t in options):
        return errors+[key+': expected '+str(typ)]
    def same(a,b):
        if type(a) is bool or type(b) is bool: return type(a) is type(b) and a==b
        if isinstance(a,list) and isinstance(b,list):
            return len(a)==len(b) and all(same(x,y) for x,y in zip(a,b))
        if isinstance(a,dict) and isinstance(b,dict):
            return a.keys()==b.keys() and all(same(a[k],b[k]) for k in a)
        return a==b
    if ('enum' in spec and not any(same(v,t) for t in spec['enum']) or
            'const' in spec and not same(v,spec['const'])): errors.append(key+': unexpected value')
    if isinstance(v,dict):
        props=spec.get('properties',{})
        required=spec.get('required',[] if typ=='object' else list(props))
        if not isinstance(props,dict) or not isinstance(required,list):
            return errors+[key+': invalid property declarations']
        for k in required:
            if k not in v: errors.append(key+'.'+k+': missing')
        if not spec.get('minProperties',0)<=len(v)<=spec.get('maxProperties',math.inf):
            errors.append(key+': property count')
        additional=spec.get('additionalProperties',True)
        for k,val in v.items():
            if k in props: errors+=validate(props[k],val,key+'.'+k)
            elif additional is False: errors.append(key+'.'+k+': extra field')
            elif additional is not True: errors+=validate(additional,val,key+'.'+k)
    if isinstance(v,list):
        if not spec.get('minItems',0)<=len(v)<=spec.get('maxItems',math.inf): errors.append(key+': array length')
        if spec.get('uniqueItems') and any(same(a,b) for a,b in combinations(v,2)):
            errors.append(key+': duplicate array item')
        if 'items' in spec:
            for i,t in enumerate(v): errors+=validate(spec['items'],t,f'{key}[{i}]')
    if type(v) in (int,float):
        if (not math.isfinite(v) or v<spec.get('minimum',-math.inf) or v>spec.get('maximum',math.inf) or
                v<=spec.get('exclusiveMinimum',-math.inf) or v>=spec.get('exclusiveMaximum',math.inf)):
            errors.append(key+': numeric range')
        if 'multipleOf' in spec:
            from decimal import Decimal, InvalidOperation
            try:
                divisor=Decimal(str(spec['multipleOf']))
                if not divisor>0 or Decimal(str(v))%divisor: errors.append(key+': multipleOf constraint')
            except InvalidOperation: errors.append(key+': invalid multipleOf constraint')
    if isinstance(v,str) and (not spec.get('minLength',0)<=len(v)<=spec.get('maxLength',math.inf) or
            not re.search(spec.get('pattern',''),v)): errors.append(key+': string constraint')
    return errors


def audit_pdf_words(markup,planned):
    """Check each native object's text in its retained physical PDF box."""
    doc=ET.fromstring(markup.encode(),parser=ET.XMLParser(resolve_entities=False,no_network=True))
    pages=doc.findall('.//{*}page')
    if len(pages)!=len(planned): raise ValueError('PDF text page count differs')
    def normalized(t):
        # Keep the sign, decimal/grouping marks, units and symbol; only normalize
        # equivalent typographic minuses, compatibility glyphs and layout spacing.
        t=unicodedata.normalize('NFKC',t).translate(str.maketrans({'−':'-','‐':'-','‑':'-'}))
        return ''.join(c for c in t if not c.isspace() and c not in '\u2022\u00ad\u200b')
    def in_region(words, box):
        x,y,w,h=box
        return [word for r,word in words if word and contains((x-2,y-2,w+4,h+4),r)]
    def whole_word_span(tokens, expected):
        # Charts contain more glyphs than their label; match a complete span of
        # PDF words rather than a substring of a joined page/box string.
        if not expected: return False
        for i in range(len(tokens)):
            span=''
            for part in tokens[i:]:
                span+=part
                if span==expected: return True
                if not expected.startswith(span): break
        return False
    for page,q in zip(pages,planned):
        words=[]
        for n in page.findall('.//{*}word'):
            x,y,X,Y=(float(n.attrib[k]) for k in ('xMin','yMin','xMax','yMax'))
            if not all(map(math.isfinite,(x,y,X,Y))) or X<x or Y<y: raise ValueError('invalid PDF word box')
            words.append(((x,y,X-x,Y-y),normalized(''.join(n.itertext()))))
        checked=0
        for o in q['objects']:
            if o['kind']=='picture': continue
            if o['kind']=='table' and 'pdf_cells' in o:
                checked+=1
                for cell in o['pdf_cells']:
                    expected=normalized(cell['text'])
                    if not expected: continue
                    local=''.join(in_region(words,cell['box']))
                    if expected != local:
                        q['flags'].append(f"verify PDF table {o['id']} cell {cell['at']} inside its own box")
                continue
            if o['kind']=='chart':
                local=in_region(words,o['box'])
                title,cats,names=o['pdf_candidates']
                candidates=title or cats+names
                if not candidates or not any(whole_word_span(local,normalized(t)) for t in candidates):
                    q['flags'].append(f"verify rendered chart labels {o['id']} in its native box")
                else: checked+=1
                continue
            expected=[normalized(t) for row in o['rows'] for t in row] if o['kind']=='table' else [normalized(o.get('text',''))]
            expected=[t for t in expected if t]
            if not expected: continue
            local=in_region(words,o['box'])
            checked+=1
            if o['kind']=='table':
                match=all(whole_word_span(local,t) for t in expected)
            else:
                observed=''.join(local)
                match=expected[0]==observed or (o['id'] in q.get('uppercase',[]) and expected[0].upper()==observed)
            if not match:
                q['flags'].append(f"verify PDF {o['kind']} {o['id']} inside its box")
        q['pdf_text_objects_checked']=checked
    return 'bbox'
    
def audit_pdf_images(markup,planned):
    """Check one exported raster invocation in the physical bay of every picture."""
    doc=ET.fromstring(markup.encode(),parser=ET.XMLParser(resolve_entities=False,no_network=True))
    pages=doc.findall('./page')
    if len(pages)!=len(planned): raise ValueError('PDF image page count differs')
    for page,q in zip(pages,planned):
        available=[tuple(float(n.attrib[k]) for k in ('left','top','width','height'))
                   for n in page.findall('./image')]
        q['pdf_image_objects_checked']=0
        for o in q['objects']:
            if o['kind']!='picture': continue
            q['pdf_image_objects_checked']+=1
            hit=next((i for i,r in enumerate(available)
                      if all(abs(a-b)<=2 for a,b in zip(r,o['box']))),None)
            if hit is None: q['flags'].append(f"verify PDF picture {o['id']} inside its box")
            else: available.pop(hit)
    return 'bbox'


def font_evidence(lines):
    """Use actual Poppler embedded font names, not a system match prediction."""
    def plain(n): return re.sub(r'^[A-Z]{6}\+','',n)
    embedded=[]
    for line in lines:
        m=re.match(r'^\s*(\S+)\s+.*?\s+(yes|no)\s+(yes|no)\s+(yes|no)\s+\d+\s+\d+\s*$',line,re.I)
        if m and m[2].lower()=='yes': embedded.append(plain(m[1]))
    return sorted(set(embedded),key=str.casefold)

def font_matches(wanted,observed):
    def norm(v): return re.sub(r'[\s_-]+','',v).casefold()
    n=norm(wanted)
    return any(n in (norm(f),norm(re.sub(r'[-_](?:bold(?:italic|oblique)?|semibold|regular|italic|oblique|medium|light)$','',f,flags=re.I)))
               for f in observed)

def render(dest,state):
    lo=shutil.which('soffice') or shutil.which('libreoffice')
    pp=shutil.which('pdftoppm')
    if not lo or not pp: raise RuntimeError('missing LibreOffice or pdftoppm')
    def run(args):
        return subprocess.run(args,check=True,capture_output=True,timeout=100).stdout.decode('utf-8','replace')
    state['renderer']=run([lo,'--version']).strip()
    state['rasterizer']='pdftoppm at 110 dpi'
    folder=dest.parent
    run([lo,'-env:UserInstallation='+(folder/'profile').as_uri(),'--headless','--norestore',
         '--convert-to','pdf','--outdir',str(folder),str(dest)])
    pdf=dest.with_suffix('.pdf')
    if not pdf.is_file() or pdf.read_bytes()[:5]!=b'%PDF-': raise ValueError('PDF export failed')
    run([pp,'-png','-r','110',str(pdf),str(folder/'slide')])
    images=sorted(folder.glob('slide-*.png'),key=lambda p:int(p.stem.split('-')[-1]))
    if len(images)!=len(state['pages']): raise ValueError('page count differs in PDF')
    for p,q in zip(images,state['pages']):
        with Image.open(p) as im:
            if abs(im.width/im.height-state['ratio'])>.01: q['flags'].append('render aspect mismatch')
            lo_px,hi_px=im.convert('L').getextrema()
            if hi_px-lo_px<10: q['flags'].append('near blank render')
        q['preview']=p.name
    required=state.get('work_order',{}).get('required_pdf_fonts') or []
    table=shutil.which('pdffonts')
    state['pdf_embedded_fonts']=[]
    if table:
        try:
            state['pdf_fonts']=run([table,str(pdf)]).splitlines()[2:]
            state['pdf_embedded_fonts']=font_evidence(state['pdf_fonts'])
        except subprocess.SubprocessError as e:
            state['pdf_font_inspection_note']='unable to read PDF font table: '+type(e).__name__
    if required:
        missing=[f for f in required if not font_matches(f,state['pdf_embedded_fonts'])]
        state['pdf_font_unverified']=missing
        for f in missing: state['exceptions'].append(f'required PDF font not verified as embedded: {f}')
    extractor=shutil.which('pdftotext')
    state['pdf_text_check']='unavailable'
    if extractor:
        try:
            state['pdf_text_check']=audit_pdf_words(run([extractor,'-bbox-layout','-enc','UTF-8',str(pdf),'-']),state['pages'])
        except (ET.XMLSyntaxError,KeyError,TypeError,ValueError,subprocess.SubprocessError) as e:
            state['pdf_inspection_note']=str(e)
    if state['pdf_text_check']=='unavailable':
        for q in state['pages']: q['flags'].append('PDF text locations not independently verified')
    if any(o['kind']=='picture' for q in state['pages'] for o in q['objects']):
        state['pdf_image_check']='unavailable'
        reader=shutil.which('pdftohtml')
        if reader:
            try:
                # Restrict Poppler's image extracts to this never-published fresh renderer directory.
                markup=subprocess.run([reader,'-xml','-stdout','-zoom','1','-enc','UTF-8',pdf.name],
                    cwd=folder,check=True,capture_output=True,timeout=50).stdout.decode('utf-8')
                state['pdf_image_check']=audit_pdf_images(markup,state['pages'])
            except (ET.XMLSyntaxError,KeyError,TypeError,ValueError,subprocess.SubprocessError) as e:
                state['pdf_image_inspection_note']=str(e)
        if state['pdf_image_check']=='unavailable':
            for q in state['pages']:
                if any(o['kind']=='picture' for o in q['objects']):
                    q['flags'].append('PDF picture locations not independently verified')
    return [pdf,*images]

def sheet(images,path):
    # One numbered overview from the actual export. Full PNGs remain the inspection source.
    cols=min(3,math.ceil(math.sqrt(len(images))))
    w,h=480,360
    with Image.open(images[0]) as im: h=min(h,round(w*im.height/im.width))
    board=Image.new('RGB',(cols*w,math.ceil(len(images)/cols)*(h+22)),'#e8ebef')
    draw=ImageDraw.Draw(board)
    for i,p in enumerate(images):
        x,y=i%cols*w,i//cols*(h+22)
        draw.text((x+6,y+4),str(i+1),fill='#303030')
        with Image.open(p) as im:
            im.thumbnail((w-4,h))
            board.paste(im,(x+2,y+20))
    board.save(path,format='PNG',compress_level=2)

def time_and_scope(case,plan,errors):
    """Honor only explicit case/work-order constraints, never infer from prose."""
    nested=case.get('work_order',{})
    scopes=[case,*([nested] if isinstance(nested,dict) else [])]
    fields={'slide_count':('slide_count',),'audience':('audience',),
            'duration':('duration_seconds','duration'),
            'required_pdf_fonts':('required_pdf_fonts',)}
    out={}
    for name,aliases in fields.items():
        vals=[(label,scope[label]) for scope in scopes for label in aliases if label in scope]
        if vals and any(type(v)!=type(vals[0][1]) or v!=vals[0][1] for _,v in vals[1:]):
            errors.append(f'conflicting official {name} constraints')
        owner=vals[0][1] if vals else plan.get(name)
        if vals and name in plan and plan[name]!=owner:
            errors.append(f'plan conflicts with official {name}')
        out[name]=owner
        if name=='slide_count' and (type(owner) is not int or owner<1):
            errors.append('invalid slide_count')
        if name=='audience' and owner is not None and (not isinstance(owner,str) or not owner.strip()):
            errors.append('invalid audience')
        if name=='required_pdf_fonts' and owner is not None and (
            not isinstance(owner,list) or len(owner)>24 or not all(isinstance(f,str) and f.strip() for f in owner)):
            errors.append('invalid required_pdf_fonts')
            out[name]=[]
        if name=='duration' and owner is not None and (
            type(owner) not in (int,float) or not math.isfinite(owner) or owner<=0):
            errors.append('invalid duration in seconds')
    return out

def build(case,plan,root,out,no_render,overview=None):
    if root==out or root.is_relative_to(out): raise ValueError('separate input and output directories')
    out.mkdir(exist_ok=True,parents=True)
    status=out/'result.json'
    errors=[]
    c=case.get('output_contract',{})
    if isinstance(c,dict) and not set(c)&{'properties','required','type'}: c={'properties':c}
    if isinstance(c,list): c={'required':c}
    if not isinstance(c,dict): errors.append('invalid output_contract'); c={}
    if not isinstance(c.get('properties',{}),dict) or not isinstance(c.get('required',[]),list) or not all(isinstance(k,str) for k in c.get('required',[])):
        errors.append('malformed output_contract'); c={}
    props=c.get('properties',{})
    keys=sorted(set(c.get('required',props))|set(props))
    aliases=dict(deck='pptx',preview='pdf',evidence_map='pages')
    aliases.update(plan.get('bindings',{}))
    state=dict(pages=[],exceptions=errors,pptx=None,pdf=None,pngs=[],uncertainty=plan.get('uncertainty',[]),
               changes=plan.get('changes',[]),python_pptx=pptx.__version__,hashes={})
    def report(done=False):
        result=dict(plan.get('result_fields',{}))
        for key in keys:
            field=aliases.get(key,key)
            if field in state: result[key]=state[field]
            elif key in c.get('required',[] if c.get('type')=='object' else props): result.setdefault(key,None)
        result.update(case_id=case.get('case_id'),status='complete' if done and not errors else 'partial')
        if c.get('additionalProperties') is not False or 'adapt_audit' in props: result['adapt_audit']=state
        if done:
            try: errors.extend(validate(c,result))
            except (AttributeError,KeyError,TypeError,ValueError,OverflowError,RecursionError,re.error) as e: errors.append('invalid schema: '+str(e))
            if errors: result['status']='partial'
        save(out/'audit.json',state)
        save(status,result)
        return result['status']
    def name(ext):
        f=plan.get('files',{}).get(ext)
        for k,v in props.items():
            if aliases.get(k,k)==ext:
                if isinstance(v,dict): f=v.get('const') or v.get('filename') or f
                elif isinstance(v,str) and v.lower().endswith('.'+ext): f=f or v
        f=f or 'presentation.'+ext
        if Path(f).name!=f or not f.lower().endswith('.'+ext) or any(a in f for a in '/\\:'):
            raise ValueError('expected a local filename for '+ext)
        return f
    previous=out/'audit.json'
    prior={}
    if previous.exists() or status.exists() or previous.is_symlink() or status.is_symlink():
        try:
            if previous.is_symlink() or status.is_symlink(): raise ValueError('manifest must not be a symlink')
            manifest=read(previous)
            result=read(status)
            if result.get('case_id')!=case.get('case_id') or not isinstance(manifest.get('hashes'),dict):
                raise ValueError('manifest belongs to another case or is invalid')
            prior=manifest['hashes']
        except (OSError,ValueError,AttributeError) as e:
            return dict(status='partial',alerts=['use a fresh output directory: '+str(e)],slides=0)
    def owned(p):
        return (p.name in prior and p.is_file() and not p.is_symlink() and
                sha(p.read_bytes())==prior[p.name])
    report()
    try:
        if not str(case.get('case_id') or '').strip(): raise ValueError('missing case_id')
        rows=plan.get('slides')
        work_order=time_and_scope(case,plan,errors)
        count=work_order['slide_count']
        if type(count) is not int or count<1:
            raise ValueError('slide count mismatch')
        if rows is None and plan.get('starting'): rows=[{} for _ in range(count)]
        if not rows or len(rows)!=count: raise ValueError('slide count mismatch')
        refs={}
        for tag, anchor in dict(plan.get('source_map',{})).items():
            ok, label=evidence_anchor(root,anchor)
            if ok: refs[tag]=label
            else: errors.append(f'evidence {tag}: {label}')
        for src in [plan['template'],plan.get('starting')]:
            if src and source(root,src).is_relative_to(out): raise ValueError('input in output directory')
        if plan.get('mode','generate') not in ('generate','adapt'): raise ValueError('unknown mode')
        seconds=[r.get('seconds') for r in rows]
        duration=work_order['duration']
        if duration is not None:
            if any(type(x) not in (int,float) or not math.isfinite(x) or x<=0 for x in seconds):
                errors.append('timing incomplete: each slide needs positive finite seconds')
            elif type(duration) in (int,float) and not math.isclose(sum(seconds),duration,rel_tol=1e-9,abs_tol=.05):
                errors.append('timing mismatch against authoritative duration')
        state['case_sha256']=sha(json.dumps(case,sort_keys=True).encode())
        state['plan_sha256']=sha(json.dumps(plan,sort_keys=True).encode())
        target=source(root,plan['template'])
        state.update(template=target.name,template_sha256=sha(target.read_bytes()),
                     audience=work_order['audience'],duration=work_order['duration'],
                     work_order=work_order)
        d=Presentation(target)
        clear(d)
        state.update(ratio=d.slide_width/d.slide_height,themes=[theme(m) for m in d.slide_masters])
        old=None
        if plan.get('starting') or plan.get('mode')=='adapt':
            start=source(root,plan['starting'])
            state.update(starting=start.name,starting_sha256=sha(start.read_bytes()))
            old=Presentation(start)
            if len(old.slides)!=count: raise ValueError('preserve starting page order and count')
        catalog=inspect(d)['masters'] if any(r.get('layout','auto')=='auto' for r in rows) else None
        proof_cache={}
        for i,entry in enumerate(rows):
            row=dict(entry)
            m,j=row.get('master',0),row.get('layout','auto')
            flags=[]
            if old:
                tag=f'original-{i+1}'
                refs[tag]=f'{start.name} slide {i+1}'
                if set(row)&{'slots','title','body','figure','figures','table','media'}:
                    flags.append('unexpected replacement in migration')
                migrate(old.slides[i],row,tag,flags)
            automatic=j=='auto'
            if automatic:
                media_pins=row.get('media',[])+row.get('figures',[])
                media_pins.extend(row[k] for k in ('figure','table') if k in row)
                if row.get('slots') or 'media_slot' in row or any('slot' in o for o in media_pins):
                    flags.append('explicit slots need explicit layout')
                j=choose(catalog[m]['layouts'],row,i)
            if min(m,j)<0: raise ValueError('negative layout index')
            master=d.slide_masters[m]
            layout=master.slide_layouts[j]
            s=d.slides.add_slide(layout)
            q=dict(page=i+1,master=m,layout=j,name=layout.name,layout_part=str(layout.part.partname),
                   master_part=str(master.part.partname),flags=flags,objects=[],_root=root,auto_layout=automatic,
                   template_proof=template_fingerprints(layout,proof_cache))
            if old: q['original']=i+1
            state['pages'].append(q)
            try:
                compose(d,s,row,q,refs,state['themes'][m]['fonts'])
            except Exception as e: q['flags'].append(f'composition: {e}')
            finally:
                del q['_root']
                for o in list(s.placeholders):
                    if kind(o)=='empty':
                        o._element.getparent().remove(o._element)
        with tempfile.TemporaryDirectory(dir=out) as td:
            dest=Path(td)/name('pptx')
            d.save(dest)
            audit(Presentation(dest),state['pages'])
            def publish(p,n):
                dest=out/n
                if (dest.exists() or dest.is_symlink()) and not owned(dest):
                    raise ValueError(f'output collision with unmanaged artifact: {n}')
                digest=sha(p.read_bytes())
                p.replace(dest)
                state['hashes'][n]=digest
            publish(dest,dest.name)
            state['pptx']=dest.name
            report()
            if no_render: raise ValueError('structural only')
            shutil.copyfile(out/dest.name,dest)
            pdf,*images=render(dest,state)
            if overview:
                if overview.suffix.lower()!='.png' or any(overview.resolve().is_relative_to(p) for p in (root,out)):
                    raise ValueError('use a separate workspace PNG for --sheet')
                sheet(images,overview)
            pdfname=name('pdf')
            publish(pdf,pdfname)
            state['pdf']=pdfname
            for p in images:
                publish(p,p.name)
                state['pngs'].append(p.name)
    except Exception as e: errors.append(str(e) or type(e).__name__)
    for q in state['pages']:
        errors.extend(f"p{q['page']}: {x}" for x in q['flags'])
    # An aborted export must not leave a convincing but stale PDF/PNG under the
    # current case. Only retire byte-identical files from this case's own journal.
    if prior:
        for oldname,digest in prior.items():
            p=out/oldname
            if (oldname not in state['hashes'] and Path(oldname).name==oldname and
                (re.fullmatch(r'slide-\d+\.png',oldname) or p.suffix.lower() in ('.pdf','.pptx')) and
                owned(p)):
                p.unlink()
                state.setdefault('retired_artifacts',[]).append(oldname)
    return dict(status=report(True),alerts=errors,slides=len(state['pages']))

if __name__=='__main__':
    parser=argparse.ArgumentParser()
    subs=parser.add_subparsers(dest='cmd',required=True)
    a=subs.add_parser('inspect')
    a.add_argument('template',type=Path)
    a.add_argument('--starting',type=Path)
    b=subs.add_parser('build')
    for k in ['case','plan','input','output']: b.add_argument(k,type=Path)
    b.add_argument('--no-render',action='store_true')
    b.add_argument('--sheet',type=Path)
    opt=parser.parse_args()
    if opt.cmd=='inspect': data=inspect(Presentation(opt.template),opt.starting)
    else: data=build(read(opt.case),read(opt.plan),opt.input.resolve(),opt.output.resolve(),opt.no_render,opt.sheet)
    print(json.dumps(data,ensure_ascii=False,separators=(',',':')))

