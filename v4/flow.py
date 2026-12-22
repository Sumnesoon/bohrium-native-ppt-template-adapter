"""Content-preserving layout decisions and native OOXML chart transfer."""
import re, math, unicodedata
from copy import deepcopy
from pptx.opc.package import Part
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.parts.chart import ChartPart
from pptx.util import Pt

def units(text):
    return sum(1 if unicodedata.east_asian_width(c) in 'WF' else .32 if c in ' .il,:' else .68 if c.isupper() else .54 for c in text)

def lines(value):
    if isinstance(value,list): return value
    return str(value).split('\n')

def height(value,width,size):
    total=0
    seq=lines(value)
    for p in seq:
        data=p if isinstance(p,dict) else {'text':str(p)}
        available=max(.5,(width-10)/size-(data.get('level',0)+1 if 'level' in data else 0))
        for text in data['text'].splitlines() or ['']:
            used=0
            total+=1
            for word in re.findall(r'[a-zA-Z0-9.,%+/-]+|.',text.replace('**','')):
                length=units(word)*1.04
                if used and used+length>available:
                    total+=1
                    used=0
                if length>available:
                    extra=math.ceil(length/available)-1
                    total+=extra
                    length-=extra*available
                used+=length
    return total*size*1.24+max(0,len(seq)-1)*4

def split(seq):
    weights=[max(10,units(str(a.get('text','') if isinstance(a,dict) else a))) for a in seq]
    half=sum(weights)/2
    return min(range(1,len(seq)),key=lambda j:abs(sum(weights[:j])-half)+
               (half if isinstance(seq[j],dict) and seq[j].get('level',0)>0 else 0))

def clear_region(area,res):
    for obstacle in res:
        x,y,w,h=area
        u,v,a,b=obstacle
        if x>=u+a or y>=v+b or u>=x+w or v>=y+h:continue
        g=min(w,h)*.012
        candidates=[(x,y,u-x-g,h),(u+a+g,y,x+w-u-a-g,h),(x,y,w,v-y-g),(x,v+b+g,w,y+h-v-b-g)]
        area=max(candidates,key=lambda r:max(0,r[2])*max(0,r[3]))
    if min(area[2:])<1:raise ValueError('no clear content region')
    return area

def reflow(area,res,text,title,media):
    x,y,w,h=clear_region(area,res)
    gap=min(w,h)*.025
    rects={}
    if title in text:
        th=min(h*.32,max(h*.14,height(text[title],w,26)+8))
        rects[title]=(x,y,w,th)
        y+=th+gap
        h-=th+gap
    keys=[k for k in text if k!=title]
    bay=(x,y,w,h)
    if keys and media:
        if any('rows' in m for m in media) or len(media)>1:
            band=min(h*.45,max(h*.16,max(height(text[k],w/len(keys),17) for k in keys)+10))
            bay=(x,y+band+gap,w,h-band-gap)
            h=band
        else:
            bw=w*.4
            bay=(x+bw+gap,y,w-bw-gap,h)
            w=bw
    if len(keys)==1 and len(lines(text[keys[0]]))>=6 and not media:
        k=keys[0]
        seq=lines(text[k])
        mid=split(seq)
        if max(height(part,(w-gap)/2,14) for part in (seq[:mid],seq[mid:]))<=h-4:
            text[k],text[-3]=seq[:mid],seq[mid:]
            keys.append(-3)
    for j,k in enumerate(keys):
        stride=(w+gap)/len(keys)
        rects[k]=(x+j*stride,y,stride-gap,h)
    return rects,bay

def paginate(rows,area):
    """Variable length generation only. Preserve locators and first-column row keys."""
    w,h=area[2:]
    output=[]
    for n,row in enumerate(rows,1):
        parts=[row]
        if not set(row)&{'figures','figure','media','slots','seconds'}:
            if row.get('table') and not row.get('body'):
                data=row['table']['rows']
                cols=len(data[0])
                if cols<2 or not all(len(r)==cols for r in data):raise ValueError('invalid table')
                widths=[max(48,12+13*max(units(str(v)) for v in col)) for col in zip(*data)]
                batches=[[0]]
                for j in range(1,cols):
                    if len(batches[-1])>1 and sum(widths[k] for k in batches[-1])+widths[j]>w*.94:
                        batches.append([0])
                    batches[-1].append(j)
                block=max(1,int(h*.65/30)-1)
                parts=[]
                for ids in batches:
                    for k in range(1,max(2,len(data)),block):
                        matrix=[[r[j] for j in ids] for r in [data[0],*data[k:k+block]]]
                        parts.append(dict(row,table=dict(row['table'],rows=matrix)))
            elif row.get('body') and not row.get('table'):
                seq=[]
                for line in lines(row['body']):
                    val=line.get('text','') if isinstance(line,dict) else str(line)
                    while height([val],w*.88,16)>h*.65 and len(val)>2:
                        if '**' in val or '_{' in val or '^{' in val: break
                        low,high=1,len(val)
                        while high-low>1:
                            mid=(low+high)//2
                            if height([val[:mid]],w*.88,16)<=h*.61:low=mid
                            else: high=mid
                        end=max([m.end() for m in re.finditer(r'[。！？.!?;，,\s]',val[:low])] or [low])
                        seq.append(dict(line,text=val[:end]) if isinstance(line,dict) else val[:end])
                        val=val[end:]
                    seq.append(dict(line,text=val) if isinstance(line,dict) else val)
                chunks=[[]]
                for p in seq:
                    if chunks[-1] and height(chunks[-1]+[p],w*.88,16)>h*.65: chunks.append([])
                    chunks[-1].append(p)
                parts=[dict(row,body=chunk) for chunk in chunks]
        for k,part in enumerate(parts,1):
            item=dict(part,logical_page=n)
            if len(parts)>1 and row.get('title'):item['title']=f"{row['title']} ({k}/{len(parts)})"
            output.append(item)
    return output

def chart(slide,src,rect):
    """Copy an internal chart with its embedded data. No network or external workbook."""
    package=slide.part.package
    old=src.chart.part
    new=ChartPart.load(package.next_partname(ChartPart.partname_template),old.content_type,package,old.blob)
    mapping={}
    for rel in old.rels.values():
        if rel.is_external or rel.target_part.rels:
            raise ValueError('chart requires linked or nested data')
        part=rel.target_part
        name=str(part.partname)
        stem,ext=name.rsplit('.',1)
        key=re.sub(r'\d+$','',stem)+'%d.'+ext
        mapping[rel.rId]=new.relate_to(Part.load(package.next_partname(key),part.content_type,package,part.blob),rel.reltype)
    for el in new._element.iter():
        for attr,v in el.attrib.items():
            if attr.startswith('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'):
                el.set(attr,mapping[v])
    node=deepcopy(src._element)
    for ph in node.xpath('.//p:ph'): ph.getparent().remove(ph)
    node.xpath('.//p:cNvPr')[0].set('id',str(slide.shapes._next_shape_id))
    node.xpath('.//c:chart')[0].set('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id',
                                   slide.part.relate_to(new,RT.CHART))
    slide.shapes._spTree.insert_element_before(node,'p:extLst')
    obj=slide.shapes[-1]
    x,y,w,h=rect
    ratio=src.width/src.height
    b=min(h,w/ratio)
    a=b*ratio
    obj.left,obj.top,obj.width,obj.height=map(Pt,(x+(w-a)/2,y+(h-b)/2,a,b))
    return obj

