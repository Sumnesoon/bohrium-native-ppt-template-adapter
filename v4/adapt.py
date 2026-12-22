"""Native template composition. Coordinates in points; indices are local to each master."""
import argparse, hashlib, json, math, re, shutil, subprocess, tempfile
from io import BytesIO
from pathlib import Path
from itertools import combinations
from lxml import etree as ET
from PIL import Image, ImageDraw
import pptx, sys
from audit import zone, audit as verify
import flow
from pptx import Presentation
from pptx.shapes.placeholder import PicturePlaceholder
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

def live(slide,changes=None):
    result={}
    for p in slide.placeholders:
        k=p.placeholder_format.idx
        if min(box(p)[2:])<=0:
            typ=p.placeholder_format.type
            if typ in (P.OBJECT,P.SUBTITLE,P.PICTURE): typ=P.BODY
            if typ==P.CENTER_TITLE: typ=P.TITLE
            donor=next((m for m in slide.slide_layout.slide_master.placeholders
                        if m.placeholder_format.type==typ and min(box(m)[2:])>0),None)
            if donor is None: continue
            p.left,p.top,p.width,p.height=donor.left,donor.top,donor.width,donor.height
            if changes is not None: changes.append(f'restored invalid slot {k} from master')
        result[k]=p
    return result

def furniture(deck,slide,plan,q):
    for typ,key,value in [(P.FOOTER,'footer',plan.get('footer')),
                          (P.SLIDE_NUMBER,'page_numbers',str(q['page']) if plan.get('page_numbers') else None)]:
        if not value:continue
        ph=next((p for p in slide.slide_layout.placeholders if p.placeholder_format.type==typ),None)
        if ph is None or min(box(ph)[2:])<=0:
            q['flags'].append(f'{key}: no native placeholder')
            continue
        slide.shapes.clone_placeholder(ph)
        o=slide.placeholders[ph.placeholder_format.idx]
        if any(not contains(canvas(deck),box(v)) for v in slide.slide_layout.placeholders
               if v.placeholder_format.type in (P.DATE,P.FOOTER,P.SLIDE_NUMBER)):
            ph=next((v for v in slide.slide_layout.slide_master.placeholders if v.placeholder_format.type==typ),ph)
        o.left,o.top,o.width,o.height=ph.left,ph.top,ph.width,ph.height
        o.text=str(value)
        if typ==P.SLIDE_NUMBER:
            field=ph._element.xpath('.//a:fld[@type="slidenum"]')
            if field:
                from copy import deepcopy
                el=deepcopy(field[0])
                for t in el.iter():
                    if t.tag.endswith('}t'): t.text=str(value)
                para=o.text_frame.paragraphs[0]._p
                para.replace(para.xpath('./a:r')[0],el)
        q.setdefault('furniture',{})[key]=str(value)

def kind(s):
    if s.has_table: return 'table'
    if s.has_chart: return 'chart'
    if hasattr(s,'image'): return 'picture'
    if s.has_text_frame and s.text.strip(): return 'text'
    if s.is_placeholder or s.shape_type==17: return 'empty'
    return 'other'

def cells(obj):
    return [[c.text for c in row.cells] for row in obj.table.rows]

def background(layout):
    for layer in (layout,layout.slide_master):
        bg=layer._element.xpath('./p:cSld/p:bg')
        if bg: return dict(part=str(layer.part.partname),sha256=sha(ET.tostring(bg[0])))
    return None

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
            item['layouts'].append(dict(layout=j,name=l.name,background=background(l),safe=area,reserved=res,
                furniture={v.placeholder_format.type.name:box(v) for v in l.placeholders if v.placeholder_format.type in (P.HEADER,P.DATE,P.FOOTER,P.SLIDE_NUMBER)},
                vertical=bool(l._element.xpath('.//a:bodyPr[@vert and @vert!="horz"]')),
                slots={k:[v.placeholder_format.type.name,*box(v)] for k,v in live(s).items()}))
    clear(d)
    if start:
        result['starting']=[[dict(id=o.shape_id,kind=kind(o),box=box(o),
             content=o.text if kind(o)=='text' else cells(o) if o.has_table else None)
             for o in s.shapes if kind(o)!='empty'] for s in Presentation(start).slides]
    return result

def assets(row):
    return [*row.get('media',[]),*row.get('figures',[]),*(row[k] for k in ('figure','table') if row.get(k))]

def media_type(item):
    return P.TABLE if 'rows' in item else P.CHART if 'chart' in item else P.PICTURE

def media_slots(media,available,wanted=None):
    """Assign distinct safe slots, preferring specific types before generic objects."""
    used=[]
    result=[]
    for i,item in enumerate(media):
        typ=media_type(item).name
        pin=item.get('slot',wanted if not i else None)
        pool=[(k,t,r) for k,t,r in available if t in (typ,'OBJECT') and min(r[2:])>70
              and not any(overlap(r,a) for a in used)]
        if not pool:
            result.append(None)
            continue
        k,_,r=min(pool,key=lambda v:(v[0]!=pin,v[1]!=typ,-v[2][2]*v[2][3],v[2][1],v[2][0]))
        result.append((k,r))
        used.append(r)
    if len(media)>1 and not any('slot' in item for item in media) and wanted is None:
        # Match source sequence to reading order, independent of idx and slot area.
        if all(media_type(item)==P.PICTURE for item in media) and all(result):
            band=min(r[3] for _,r in result)/2
            top=min(r[1] for _,r in result)
            result.sort(key=lambda v:(round((v[1][1]-top)/band),v[1][0]))
    return result

def columns(seq,slots,minimum):
    """Maximize the weaker column, then balance heights without orphaning children."""
    cuts=[i for i,p in enumerate(seq) if i and (not isinstance(p,dict) or not p.get('level'))]
    if not cuts or minimum>=22: return None
    pairs=[]
    for (k,a),(j,b) in combinations(sorted(slots,key=lambda v:v[1][0]),2):
        if a[0]+a[2]>b[0]+1 or abs(a[1]-b[1])>min(a[3],b[3])*.22: continue
        pairs.append((k,a,j,b))
    if not pairs: return None
    for pt in range(22,max(13,minimum),-1):
        heights={}
        def prefix(w):
            if w not in heights:
                total=[0]
                for p in seq: total.append(total[-1]+flow.height([p],w,pt)+4)
                heights[w]=total
            return heights[w]
        fits=[]
        for k,a,j,b in pairs:
            left,right=prefix(a[2]),prefix(b[2])
            for cut in cuts:
                u,v=left[cut]/a[3],(right[-1]-right[cut])/b[3]
                if max(u,v)<=1: fits.append((max(u,v),abs(u-v),k,j,cut,pt))
        if fits: return min(fits)[2:]
    return None

def choose(catalog,row,index,master=None):
    """Compare actual single and paired regions across eligible masters."""
    media=assets(row)
    seq=flow.lines(row.get('body') or [])
    volume=sum(units(p['text'] if isinstance(p,dict) else str(p)) for p in seq)
    long=not media and (len(seq)>=6 or len(seq)>1 and volume>=120)
    cover=not index and not media and not long and volume<105 and len(seq)<=3
    ranks=[]
    for m,data in enumerate(catalog):
        if master is not None and master!=m: continue
        for l in data['layouts']:
            area=l['safe']
            _,_,w,h=area
            title=body=picture=subtitle=bonus=0
            free=[]
            bodies=[]
            for k,(typ,*raw) in l['slots'].items():
                r=trim(area,raw)
                x,y,a,b=r
                if min(a,b)<30 or any(overlap(r,z) for z in l['reserved']): continue
                size=a*b/(w*h)
                if typ in ('TITLE','CENTER_TITLE'):
                    title=max(title,a/w*min(1,b/65))
                elif typ in ('BODY','OBJECT','SUBTITLE'):
                    body=max(body,size)
                    if typ=='SUBTITLE': subtitle=1
                    else: bodies.append((k,r))
                elif typ=='PICTURE': picture=max(picture,size)
                free.append((k,typ,r))
            direction=-1 if l['vertical']!=bool(row.get('vertical')) else 0
            if media:
                matched=[p for p in media_slots(media,free) if p]
                if len(media)==1 and matched:
                    bonus=3 if l['slots'][matched[0][0]][0]==media_type(media[0]).name else .65
                elif len(media)>1 and matched:
                    bonus=3*len(matched)/len(media)+2*min(r[2]*r[3] for _,r in matched)/(w*h)
                if seq:
                    space=max((r[2]*r[3] for _,r in bodies if not any(overlap(r,v) for _,v in matched)),default=0)
                    bonus+=2.4*space/(w*h)
            score=bonus+direction+title+2*max(body,picture if media else 0)+(1.15 if cover else -1)*subtitle
            size=0
            if long and bodies:
                r=max((v for _,v in bodies),key=lambda v:v[2]*v[3])
                size=next((pt for pt in range(22,13,-1) if flow.height(seq,r[2],pt)<=r[3]-4),0)
                score+=size/10
            ranks.append((score,m,l['layout'],bodies,size))
    winner=max(ranks,key=lambda v:v[0])
    best_single=winner[4]
    if long and best_single<22:
        options=[]
        for score,m,j,bodies,_ in ranks:
            pair=columns(seq,bodies,best_single)
            if pair:
                second=min(a*b for k,(_,_,a,b) in bodies if k in pair[:2])
                options.append((pair[3],second,score,m,j,pair))
        if options:
            _,_,_,m,j,split=max(options)
            return m,j,split
    return winner[1],winner[2],None

def xml(parent,tag,**attrs):
    e=OxmlElement('a:'+tag)
    for k,v in attrs.items(): e.set(k,str(v))
    parent.append(e)
    return e

units=flow.units

def write_text(tf,value,rect,fonts,role,flags,align=None,literal=False,repair=False,limit=None):
    seq=value if isinstance(value,list) else str(value).split('\n')
    if not seq: raise ValueError('empty text plan')
    lines=[p if isinstance(p,dict) else {'text':str(p)} for p in seq]
    title=role=='title'
    high,low={'title':(32,20),'body':(22,14),'caption':(15,11),'cell':(19,11)}[role]
    if limit: high=min(high,limit)
    h=rect[3]-4
    if repair: high=max(low,high-3); h*=.93
    def height(pt): return flow.height(lines,rect[2],pt)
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
        p.level=line.get('level',0)
        pp=p._p.get_or_add_pPr()
        bullet='level' in line
        pp.set('marL',str(Pt((p.level+1)*size if bullet else 0)))
        pp.set('indent',str(-Pt(.8*size) if bullet else 0))
        if bullet: xml(pp,'buChar',char='•')
        else: xml(pp,'buNone')
        for token in [line['text']] if literal else re.split(r'(\*\*.*?\*\*|[\^_]\{[^{}]+\})',line['text']):
            if not token: continue
            run=p.add_run()
            bold=not literal and token.startswith('**') and token.endswith('**')
            shift=not literal and token[:2] in ('^{','_{') and token.endswith('}')
            run.text=token[2:-2] if bold else token[2:-1] if shift else token
            run.font.size=Pt(size*.78 if shift else max(low,size*.82) if title and i else size)
            if bold or title or line.get('bold'): run.font.bold=True
            rp=run._r.get_or_add_rPr()
            # Theme references follow master color remapping, even on inverse templates.
            if title or role in ('caption','cell') or bold or line.get('bold'):
                accent=title or bold or line.get('bold') or role=='caption'
                xml(xml(rp,'solidFill'),'schemeClr',val='tx2' if accent else 'tx1')
            if shift: rp.set('baseline','30000' if token[0]=='^' else '-25000')
            for tag,font in zip(('latin','ea','cs'),fonts): xml(rp,tag,typeface=font)
    return size

def make_table(s,rect,rows,fonts,flags,repair=False,slot=None):
    if not rows or not rows[0] or any(len(r)!=len(rows[0]) for r in rows):
        raise ValueError('non-rectangular table')
    n,m=len(rows),len(rows[0])
    x,y,w,h=rect
    h=min(h,n*52)
    geom=emu((x,y+(rect[3]-h)/2,w,h))
    if hasattr(slot,'insert_table'):
        obj=slot.insert_table(n,m)
        obj.left,obj.top,obj.width,obj.height=geom
        for r in obj.table.rows: r.height=Pt(h/n)
    else: obj=s.shapes.add_table(n,m,*geom)
    table=obj.table
    table.first_row=table.horz_banding=False
    weights=[max(4,max(units(str(v)) for v in col))**.8 for col in zip(*rows)]
    if min(w*weight/sum(weights) for weight in weights)<24: flags.append('overflow estimate: narrow table columns')
    for j,weight in enumerate(weights): table.columns[j].width=Pt(w*weight/sum(weights))
    numeric=[n>1 and all(re.match(r'^[<>=±+\-−\d.]',str(v)) for v in col[1:]) for col in zip(*rows)]
    for i,row in enumerate(rows):
        for j,value in enumerate(row):
            c=table.cell(i,j)
            c.margin_top=c.margin_bottom=Pt(1)
            c.margin_left=c.margin_right=Pt(4)
            t=str(value)
            write_text(c.text_frame,[{'text':t,'bold':not i}],(0,0,table.columns[j].width.pt,h/n),fonts,'cell',flags,PP_ALIGN.RIGHT if numeric[j] else PP_ALIGN.LEFT,literal=True,repair=repair)
            tc=c._tc.get_or_add_tcPr()
            for side,width in [('L',0),('R',0),('T',1.6 if not i else 0),('B',1.6 if i==n-1 else .8 if not i else 0)]:
                line=xml(tc,'ln'+side,w=Pt(width))
                if width: xml(xml(line,'solidFill'),'schemeClr',val='accent1')
                else: xml(line,'noFill')
            xml(tc,'noFill')
    return obj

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
    for obj in slide.shapes:
        try:
            k=kind(obj)
            if k=='empty': continue
            if obj._element.xpath('.//a:hlinkClick|.//a:hlinkMouseOver|.//a:fld'):
                flags.append(f'{obj.shape_id}: link/field flattened')
            if k=='text':
                if obj.shape_type==1: flags.append(f'{obj.shape_id}: verify original shape styling')
                if title is not None and title.shape_id==obj.shape_id: row['title']=obj.text
                else:
                    for p in obj.text_frame.paragraphs:
                        if p.level or p._p.xpath('./a:pPr/a:buChar'):
                            texts.append(dict(text=p.text,level=p.level))
                        else: texts.append(p.text)
            elif k=='chart':
                media.append(dict(chart=obj,source=tag))
            elif k=='table':
                if any(c.is_merge_origin for c in obj.table.iter_cells()): flags.append('merged table needs review')
                media.append(dict(rows=cells(obj),source=tag))
            elif k=='picture':
                if any([obj.rotation,obj.crop_left,obj.crop_right,obj.crop_top,obj.crop_bottom]):
                    flags.append(f'{obj.shape_id}: original framing changed')
                media.append(dict(blob=obj.image.blob,source=tag,id=obj.name,file=obj.image.filename))
            else: flags.append(f'{obj.shape_id}: unsupported {k}, retain original')
        except Exception as e: flags.append(f'{obj.shape_id}: {e}')
    if texts: row['body']=texts
    row['media']=media
    nf=slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
    row['notes']=nf.text if nf is not None and nf.text else row.get('notes','')
    row['sources']=list(dict.fromkeys(row.get('sources',[])+[tag]))

def compose(deck,slide,row,q,refs,fonts):
    area,res=zone(deck,slide.slide_layout)
    q.update(safe=area,reserved=res,changes=[],objects=[])
    flags=q['flags']
    slots=live(slide,q['changes'])
    x,y,w,h=area
    titles=[k for k,v in slots.items() if v.placeholder_format.type in (P.TITLE,P.CENTER_TITLE)]
    bodies=[k for k,v in slots.items() if k not in titles and v.has_text_frame and v.placeholder_format.type in (P.OBJECT,P.BODY,P.SUBTITLE)]
    bodies.sort(key=lambda k:-slots[k].width*slots[k].height)
    text={int(k):v for k,v in row.get('slots',{}).items()}
    t=titles[0] if titles else -1
    b=bodies[0] if bodies else -2
    if row.get('title'):
        if t in text:flags.append('conflicting title and explicit slot')
        text[t]=row['title']
    media=assets(row)
    pair=q.get('columns')
    if pair:
        left,right,cut,_=pair
        seq=flow.lines(row['body'])
        text[left],text[right]=seq[:cut],seq[cut:]
    elif row.get('body'):
        if q['auto_layout'] and len(bodies)>1 and media:
            b=next((k for k in bodies if slots[k].placeholder_format.type==P.BODY and slots[k].height.pt>70),bodies[-1])
        if b in text: flags.append('conflicting body and explicit slot')
        text[b]=row['body']
    tags=list(dict.fromkeys(row.get('sources',[])+[a.get('source') for a in media]))
    if not tags or not all(refs.get(k) for k in tags): flags.append('unresolved evidence')
    q.update(sources={k:refs.get(k) for k in tags if k},claim=row.get('claim') or text.get(t),seconds=row.get('seconds'))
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
    # Prefer distinct native slots before partitioning the remaining space.
    assigned=[]
    if media:
        wanted=row.get('media_slot',media[0].get('slot'))
        free=[k for k,v in slots.items() if k not in text and k not in titles
              and v.placeholder_format.type in (P.OBJECT,P.BODY,P.PICTURE,P.TABLE,P.CHART)]
        available=[(k,slots[k].placeholder_format.type.name,trim(area,box(slots[k]))) for k in free]
        available=[v for v in available if not any(overlap(v[2],a) for a in [*rects.values(),*res])]
        assigned=media_slots(media,available,wanted)
        native=all(assigned)
        bay=assigned[0][1] if native else max((r for _,_,r in available if min(r[2:])>70),
                                               key=lambda r:r[2]*r[3],default=None)
        if not bay:
            k=wanted if wanted in rects and wanted not in titles else next((i for i in rects if i!=t),None)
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
    if not media and t in rects and len(rects)==2:
        other=next(k for k in rects if k!=t)
        a,c=rects[t],rects[other]
        if a[1]>y+.65*h and c[1]>=a[1]+a[3]-1:
            dy=(a[1]+c[1]+c[3]-2*y-h)/2
            for k in (t,other):
                X,Y,W,H=rects[k]
                rects[k]=(X,Y-dy,W,H)
            q['changes'].append('centered text pair in unused picture space')
    repair=q['repair']
    if repair:
        rects,bay=flow.reflow(area,res,text,t,media)
        q['changes'].append('reflow inside protected template area')
    def place(rect,content,role,obj=None):
        if min(rect[2:])<=0: raise ValueError(f'invalid {role} region')
        if obj is None: obj=slide.shapes.add_textbox(*emu(rect))
        elif rect!=box(obj): obj.left,obj.top,obj.width,obj.height=emu(rect)
        pt=write_text(obj.text_frame,content,rect,fonts['major' if role=='title' else 'minor'],role,flags,
                      PP_ALIGN.CENTER if role=='caption' else None,literal=bool(q.get('original')),repair=repair,
                      limit=pair[3] if pair and role=='body' else None)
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
        q['objects'].append(dict(id=obj.shape_id,kind=role,pt=pt,text=obj.text,box=box(obj),
                                 idx=obj.placeholder_format.idx if obj.is_placeholder else None))
    for k,r in rects.items():
        place(r,text[k],'title' if k in titles or k==t else 'body',slots.get(k))
    regions=[]
    if media:
        regions=[r for _,r in assigned] if native and not repair else grid(bay,len(media))
    for item,match,r in zip(media,assigned,regions):
        slot=slots[match[0]] if match else None
        try:
            X,Y,W,H=r
            caption=item.get('caption')
            if caption:
                band=24 if units(caption)*15<W-10 else 42
                H-=band+4
            if min(W,H)<45: raise ValueError('media region too small')
            if 'chart' in item:
                obj=flow.chart(slide,item['chart'],(X,Y,W,H))
                rec=dict(kind='chart',sha256=sha(obj.chart.part.blob),
                         data_sha256=sorted(sha(v.target_part.blob) for v in item['chart'].chart.part.rels.values()))
            elif 'rows' in item:
                obj=make_table(slide,(X,Y,W,H),item['rows'],fonts['minor'],flags,repair,slot)
                rec=dict(kind='table',rows=cells(obj))
            else:
                blob=item['blob'] if 'blob' in item else source(q['_root'],item['file']).read_bytes()
                with Image.open(BytesIO(blob)) as im:
                    iw,ih=im.size
                    im.verify()
                scale=min(W/iw,H/ih)
                a,b=iw*scale,ih*scale
                geom=emu((X+(W-a)/2,Y+(H-b)/2,a,b))
                if slot is not None:
                    # The picture API also transfers a generic content placeholder's original p:ph.
                    ph=slot if hasattr(slot,'insert_picture') else PicturePlaceholder(slot._element,slot._parent)
                    obj=ph.insert_picture(BytesIO(blob))
                    obj.crop_left=obj.crop_right=obj.crop_top=obj.crop_bottom=0
                    obj.left,obj.top,obj.width,obj.height=geom
                else: obj=slide.shapes.add_picture(BytesIO(blob),*geom)
                rec=dict(kind='picture',sha256=sha(blob),aspect=iw/ih,
                         identifiers=[str(item[k]) for k in ('file','id','figure_id','source','label') if item.get(k)])
            if slot is not None and not obj.is_placeholder:
                # Generic OBJECT has no insert_* API. Reuse python-pptx's native ph transfer.
                slot._replace_placeholder_with(obj._element)
            q['objects'].append(dict(id=obj.shape_id,box=box(obj),source=item.get('source'),
                                     idx=obj.placeholder_format.idx if obj.is_placeholder else None,**rec))
            if caption:
                place((X,box(obj)[1]+box(obj)[3]+4,W,band),caption,'caption')
        except Exception as e:
            reason=re.sub(r'<_io.BytesIO object at 0x[0-9A-Fa-f]+>',str(item.get('file','embedded image')),str(e))
            flags.append(f'media: {reason}')
    if not q['objects']: flags.append('empty slide')
    required=row.get('required_figures',1 if row.get('figure_required') else 0)
    if required:
        q['required_figures']=required
        check_figures(required,[q],flags)
    for kind_name,field in [('picture','figure_count'),('table','table_count'),('chart','chart_count')]:
        actual=sum(o['kind']==kind_name for o in q['objects'])
        if field in row and row[field]!=actual:
            flags.append(f"{field}: expected {row[field]}, got {actual}")

def check_figures(required,pages,errors):
    photos=[(p['logical_page'],o['identifiers']) for p in pages for o in p['objects'] if o['kind']=='picture']
    if type(required) is int and required>=0:
        if len(photos)<required: errors.append(f'missing required figures: need {required}, got {len(photos)}')
        return
    for spec in required if isinstance(required,list) else [required]:
        fields=spec if isinstance(spec,dict) else {'id':spec}
        key=next((fields[k] for k in ('id','figure_id','file','source','label') if fields.get(k)),None)
        page=fields.get('page',fields.get('slide'))
        match=next((p for p in photos if str(key) in p[1] and (page is None or p[0]==page)),None)
        if match: photos.remove(match)
        else: errors.append(f'missing required figure: {spec}')

def validate(spec,v,key='result'):
    """Small offline schema subset. Never dereference remote schemas."""
    if isinstance(spec,list): spec={'required':spec}
    if isinstance(spec,str): spec={'const':spec} if spec.lower().endswith(('.pptx','.pdf','.png')) else {'type':spec}
    if not isinstance(spec,dict): return [key+': invalid contract']
    types={'string':(str,), 'path':(str,), 'boolean':(bool,), 'number':(int,float),
           'integer':(int,), 'array':(list,), 'object':(dict,), 'null':(type(None),)}
    typ=spec.get('type')
    options=typ if isinstance(typ,list) else [typ]
    errors=[]
    if v is None and 'null' not in options: return [key+': missing']
    if typ and not any(isinstance(t,str) and type(v) in types.get(t,()) for t in options):
        return [key+': expected '+str(typ)]
    if 'enum' in spec and v not in spec['enum'] or 'const' in spec and v!=spec['const']:
        errors.append(key+': unexpected value')
    if set(spec)&{'$ref','oneOf','anyOf','allOf','not','if','patternProperties'}:
        errors.append(key+': schema requires independent validation')
    if isinstance(v,dict):
        props=spec.get('properties',{})
        required=spec.get('required',[] if typ=='object' else list(props))
        for k in required:
            if k not in v: errors.append(key+'.'+k+': missing')
        for k,val in v.items():
            if k in props: errors+=validate(props[k],val,key+'.'+k)
            elif key=='result' and k in ('case_id','status'): continue
            elif spec.get('additionalProperties') is False: errors.append(key+'.'+k+': extra field')
    if isinstance(v,list):
        if len(v)<spec.get('minItems',0) or len(v)>spec.get('maxItems',math.inf): errors.append(key+': array length')
        if 'items' in spec:
            for i,t in enumerate(v): errors+=validate(spec['items'],t,f'{key}[{i}]')
    if type(v) in (int,float) and (v<spec.get('minimum',-math.inf) or v>spec.get('maximum',math.inf)):
        errors.append(key+': numeric range')
    if isinstance(v,str) and (len(v)<spec.get('minLength',0) or not re.search(spec.get('pattern',''),v)):
        errors.append(key+': string constraint')
    return errors

def render(dest,state):
    # A restricted Windows converter can have different access from the CLI.
    # Render in its writable temp root, then return only this run's files.
    with tempfile.TemporaryDirectory() as td:
        local=Path(td).resolve()/dest.name
        shutil.copyfile(dest,local)
        return [Path(shutil.copyfile(p,dest.parent/p.name)) for p in convert(local,state)]

def convert(dest,state):
    lo=shutil.which('soffice') or shutil.which('libreoffice')
    pp=shutil.which('pdftoppm')
    if not lo or not pp: raise RuntimeError('missing LibreOffice or pdftoppm')
    def run(args):
        return subprocess.run(args,check=True,capture_output=True,timeout=100).stdout.decode('utf-8','replace')
    state['renderer']=run([lo,'--headless','--version']).strip()
    state['rasterizer']='pdftoppm at 110 dpi'
    folder=dest.parent
    run([lo,'-env:UserInstallation='+(folder/'profile').as_uri(),'--headless','--norestore',
         '--convert-to','pdf','--outdir',str(folder),str(dest)])
    pdf=dest.with_suffix('.pdf')
    if not pdf.is_file() or pdf.read_bytes()[:5]!=b'%PDF-': raise ValueError('PDF export failed')
    for old in folder.glob('slide-*.png'):
        if re.fullmatch(r'slide-\d+\.png',old.name) and old.is_file() and not old.is_symlink(): old.unlink()
    run([pp,'-png','-r','110',str(pdf),str(folder/'slide')])
    images=sorted(folder.glob('slide-*.png'),key=lambda p:int(p.stem.split('-')[-1]))
    if len(images)!=len(state['pages']): raise ValueError('page count differs in PDF')
    for p,q in zip(images,state['pages']):
        with Image.open(p) as im:
            if abs(im.width/im.height-state['ratio'])>.01: q['flags'].append('render aspect mismatch')
            lo_px,hi_px=im.convert('L').getextrema()
            if hi_px-lo_px<10: q['flags'].append('near blank render')
        q['preview']=p.name
    if shutil.which('pdffonts'): state['pdf_fonts']=run(['pdffonts',str(pdf)]).splitlines()[2:]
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

def attempt(case,plan,root,out,no_render,overview,repairs):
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
    def effective(key,default=None):
        return case[key] if case.get(key) is not None else plan.get(key,default)
    starting=effective('starting')
    duration=effective('duration')
    state.update(duration=duration,audience=effective('audience'),required_figures=effective('required_figures',[]))
    def report(done=False):
        result=dict(plan.get('result_fields',{}))
        for key in keys:
            field=aliases.get(key,key)
            if field in state: result[key]=state[field]
            elif key in c.get('required',[] if c.get('type')=='object' else props): result.setdefault(key,None)
        result.update(case_id=case.get('case_id'),status='complete' if done and not errors else 'partial')
        if c.get('additionalProperties') is not False or 'adapt_audit' in props: result['adapt_audit']=state
        if c.get('additionalProperties') is not False:
            if 'alerts' not in keys: result['alerts']=errors
            if 'slides' not in keys: result['slides']=len(state['pages'])
        if done:
            try: errors.extend(validate(c,result))
            except (KeyError,TypeError,ValueError,re.error) as e: errors.append('invalid schema: '+str(e))
            if errors: result['status']='partial'
        save(out/'audit.json',state)
        save(status,result)
        return result['status']
    def name(ext):
        f=plan.get('files',{}).get(ext)
        for k,v in props.items():
            if aliases.get(k,k)==ext:
                if isinstance(v,dict): f=f or v.get('const') or v.get('filename')
                elif isinstance(v,str) and v.lower().endswith('.'+ext): f=f or v
        f=f or 'presentation.'+ext
        if Path(f).name!=f or not f.lower().endswith('.'+ext) or any(a in f for a in '/\\:'):
            raise ValueError('expected a local filename for '+ext)
        return f
    previous=out/'audit.json'
    prior={}
    if previous.is_file():
        try: prior=read(previous).get('hashes',{})
        except (OSError,ValueError,AttributeError): pass
    report()
    try:
        if case.get('case_id') is None or not str(case.get('case_id')).strip(): raise ValueError('missing case_id')
        rows=plan.get('slides')
        count=effective('slide_count')
        flexible=plan.get('paginate') is True
        if flexible:
            if any(v.get(k) is not None for v in (case,plan) for k in ('duration','starting','slide_count')) or plan.get('mode')=='adapt': raise ValueError('pagination conflicts with fixed count, timing or migration')
            count=len(rows)
        if type(count)!=int or count<1 or plan.get('slide_count',count)!=count:
            raise ValueError('slide count mismatch')
        if rows is None and starting: rows=[{} for _ in range(count)]
        if not isinstance(rows,list) or not rows or len(rows)!=count: raise ValueError('slide count mismatch')
        refs=dict(plan.get('source_map',{}))
        state['source_hashes']={str(p):sha(source(root,p).read_bytes()) for p in plan.get('materials',[])}
        for src in [plan['template'],starting]:
            if src and source(root,src).is_relative_to(out): raise ValueError('input in output directory')
        if plan.get('mode','generate') not in ('generate','adapt'): raise ValueError('unknown mode')
        if duration is not None and all('seconds' in r for r in rows) and sum(r['seconds'] for r in rows)!=duration:
            errors.append('planned duration mismatch')
        state['case_sha256']=sha(json.dumps(case,sort_keys=True).encode())
        state['plan_sha256']=sha(json.dumps(plan,sort_keys=True).encode())
        target=source(root,plan['template'])
        state.update(template=target.name,template_sha256=sha(target.read_bytes()))
        d=Presentation(target)
        clear(d)
        state.update(ratio=d.slide_width/d.slide_height,themes=[theme(m) for m in d.slide_masters])
        if flexible: rows=flow.paginate(rows,canvas(d))
        state['physical_count']=len(rows)
        old=None
        if starting or plan.get('mode')=='adapt':
            start=source(root,starting)
            state.update(starting=start.name,starting_sha256=sha(start.read_bytes()))
            old=Presentation(start)
            if len(old.slides)!=count: raise ValueError('preserve starting page order and count')
        catalog=inspect(d)['masters'] if any(r.get('layout','auto')=='auto' for r in rows) else None
        for i,entry in enumerate(rows):
            row=dict(entry)
            m,j=row.get('master',plan.get('master')),row.get('layout','auto')
            if m is None:
                if j!='auto' and len(d.slide_masters)>1: raise ValueError('explicit layout requires master on multi-master templates')
                m=0
            if type(m)!=int or not 0<=m<len(d.slide_masters): raise ValueError(f'page {i+1}: invalid master {m}')
            if j!='auto' and (type(j)!=int or not 0<=j<len(d.slide_masters[m].slide_layouts)):
                raise ValueError(f'page {i+1}: invalid layout {j}')
            flags=[]
            if old:
                tag=f'original-{i+1}'
                refs[tag]=f'{start.name} slide {i+1}'
                if set(row)&{'slots','title','body','figure','figures','table','media'}:
                    flags.append('unexpected replacement in migration')
                migrate(old.slides[i],row,tag,flags)
            automatic=j=='auto'
            pair=None
            if automatic:
                if row.get('slots') or 'media_slot' in row: flags.append('explicit slots need explicit layout')
                m,j,pair=choose(catalog,row,i,row.get('master',plan.get('master')))
            master=d.slide_masters[m]
            layout=master.slide_layouts[j]
            s=d.slides.add_slide(layout)
            q=dict(page=i+1,logical_page=row.get("logical_page",i+1),repair=i+1 in repairs,master=m,layout=j,name=layout.name,layout_part=str(layout.part.partname),
                   master_part=str(master.part.partname),flags=flags,objects=[],_root=root,auto_layout=automatic)
            if pair: q['columns']=pair
            if old: q['original']=i+1
            state['pages'].append(q)
            try:
                compose(d,s,row,q,refs,state['themes'][m]['fonts'])
                furniture(d,s,plan,q)
            except Exception as e: q['flags'].append(f'composition: {e}')
            finally:
                del q['_root']
                for o in list(s.placeholders):
                    if o.has_table or o.has_chart or hasattr(o,'image'): continue
                    if not o.has_text_frame or not o.text.strip():
                        o._element.getparent().remove(o._element)
        check_figures(state['required_figures'],state['pages'],errors)
        with tempfile.TemporaryDirectory(dir=out) as td:
            dest=Path(td)/name('pptx')
            d.save(dest)
            Presentation(dest)
            def publish(p,n):
                state['hashes'][n]=sha(p.read_bytes())
                p.replace(out/n)
            publish(dest,dest.name)
            state['pptx']=dest.name
            report()
            if no_render: raise ValueError('structural only')
            shutil.copyfile(out/dest.name,dest)
            pdf,*images=render(dest,state)
            if overview: sheet(images,overview)
            pdfname=name('pdf')
            publish(pdf,pdfname)
            state['pdf']=pdfname
            for p in images:
                publish(p,p.name)
                state['pngs'].append(p.name)
    except Exception as e: errors.append(str(e) or type(e).__name__)
    if state['pptx']:
        try:
            check=verify(target,out/state['pptx'],out/state['pdf'] if state['pdf'] else None,
                         state,[out/n for n in state['pngs']] if state['pngs'] else None)
        except Exception as e:
            check=dict(status='FAIL',issues=[dict(page=0,code='inspection',detail=str(e),level='FAIL')])
        state['inspection']=check
        state['pdf_text_check']=bool(check.get('metrics',{}).get('render_pages'))
        if check.get('pdf_fonts'): state['pdf_fonts']=check['pdf_fonts']
        for v in check['issues']:
            if v['level']=='FAIL' and v['code']!='plan':
                errors.append(f"p{v['page']}: {v['code']} {v['detail']}")
    for q in state['pages']:
        errors.extend(f"p{q['page']}: {x}" for x in q['flags'])
    if state['pdf'] and isinstance(prior,dict):
        for oldname,digest in prior.items():
            p=out/oldname
            if (oldname not in state['hashes'] and Path(oldname).name==oldname and
                (re.fullmatch(r'slide-\d+\.png',oldname) or p.suffix.lower() in ('.pdf','.pptx')) and
                p.is_file() and not p.is_symlink() and sha(p.read_bytes())==digest):
                p.unlink()
    return dict(status=report(True),alerts=errors,slides=len(state['pages'])),state


def build(case,plan,root,out,no_render=False,overview=None):
    history=[]
    repairs=set()
    if root==out or root.is_relative_to(out) or out.is_relative_to(root):
        raise ValueError('use disjoint input and output directories')
    if overview and ((overview.suffix or overview.name).lower()!='.png' or any(overview.resolve().is_relative_to(p) for p in (root,out))):
        raise ValueError('sheet must be a separate workspace PNG')
    if overview: overview.parent.mkdir(parents=True,exist_ok=True)
    for n in range(2):
        result,state=attempt(case,plan,root,out,no_render,overview,repairs)
        check=state.get('inspection',dict(status='FAIL',issues=[]))
        history.append(dict(round=n+1,checked=check['status'],alerts=list(result['alerts']),reflow=sorted(repairs)))
        pending={v['page'] for v in check['issues'] if v['level']=='FAIL' and v['page'] and
                 (v['code'] in ('overflow','overlaps','format','pdf_images','pdf_text') or
                  v['code']=='plan' and any(a in v['detail'] for a in ('overflow','region','verify PDF','overlap')))}
        if not pending or n:break
        repairs=pending
    check.update(history=history,unresolved=result['alerts'])
    if result['alerts']:check['status']='FAIL'
    save(out/'inspection.json',check)
    result.update(inspection=check['status'],rounds=len(history))
    return result

class CLI(argparse.ArgumentParser):
    def error(self,message): raise ValueError(message)

def main():
    parser=CLI()
    subs=parser.add_subparsers(dest='cmd',required=True)
    a=subs.add_parser('inspect')
    a.add_argument('template',type=Path)
    a.add_argument('--starting',type=Path)
    b=subs.add_parser('build')
    for k in ['case','plan','input','output']: b.add_argument(k,type=Path)
    b.add_argument('--no-render',action='store_true')
    b.add_argument('--sheet',type=Path)
    try:
        opt=parser.parse_args()
        if opt.cmd=='inspect': data=inspect(Presentation(opt.template),opt.starting)
        else:
            data=build(read(opt.case),read(opt.plan),opt.input.resolve(),opt.output.resolve(),opt.no_render,opt.sheet)
        print(json.dumps(data,ensure_ascii=True,separators=(',',':')))
        return int(data.get('status')=='partial')
    except Exception as e:
        print(json.dumps(dict(status='error',error=str(e)[:400])))
        return 2

if __name__=='__main__':sys.exit(main())

