"""Native scientific evidence transfer. Never dereference external relationships."""
from copy import deepcopy
from hashlib import sha256
from io import BytesIO
from zipfile import ZipFile
from urllib.parse import urlsplit
from lxml import etree as ET
from pptx.opc.package import Part, PackURI
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.xmlchemy import OxmlElement

RID = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
RELNS = RID[:-2]
NSC = '{http://schemas.openxmlformats.org/drawingml/2006/chart}'
REL_STYLE = 'http://schemas.microsoft.com/office/2011/relationships/chartStyle'
SUPPORT = {
    RT.CHART: ('/ppt/charts/transfer_chart%d.xml', {'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'}),
    REL_STYLE: ('/ppt/charts/transfer_style%d.xml', {'application/vnd.ms-office.chartstyle+xml'}),
    RT.CHART_COLOR_STYLE: ('/ppt/charts/transfer_colors%d.xml', {'application/vnd.ms-office.chartcolorstyle+xml'}),
    RT.PACKAGE: ('/ppt/embeddings/transfer_workbook%d.xlsx',
        {'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}),
}
MAX_BYTES = 32_000_000

def sha(blob):
    return sha256(blob).hexdigest()

def c14n(e):
    """Canonicalize an isolated subtree so ancestor namespace noise is ignored."""
    return ET.tostring(e, method='c14n', exclusive=True)

def solid(root, color='tx1'):
    style=OxmlElement('a:solidFill')
    node=OxmlElement('a:schemeClr')
    node.set('val',color)
    style.append(node)
    root.insert(0,style)

def pointrels(root):
    for e in root.iter():
        for name,value in list(e.items()):
            if name.startswith(RELNS):
                yield e,name,value

def digest_part(part, reltype, depth=0, state=None):
    """Fingerprint exact chart semantics and the bytes of embedded dependencies."""
    if reltype not in SUPPORT or depth>4:
        raise ValueError('unsupported chart dependency')
    _, types=SUPPORT[reltype]
    if part.content_type not in types:
        raise ValueError('unexpected chart dependency content type')
    state=state if state is not None else [0,0]
    raw=part.blob
    state[0]+=len(raw)
    state[1]+=1
    if state[0]>MAX_BYTES or state[1]>12 or not raw:
        raise ValueError('chart dependency graph exceeds native-transfer limits')
    if reltype==RT.PACKAGE:
        if len(part.rels) or not raw.startswith(b'PK'):
            raise ValueError('unsupported backing workbook')
        with ZipFile(BytesIO(raw)) as book:
            entries=book.infolist()
            names={e.filename.casefold() for e in entries}
            expected={'[content_types].xml','xl/workbook.xml'}
            if not expected <= names or len(entries)!=len(names) or len(entries)>512 or sum(e.file_size for e in entries)>MAX_BYTES:
                raise ValueError('invalid or oversized embedded OOXML workbook')
            if any(n.startswith(('xl/externallinks/','xl/activex/','xl/embeddings/','xl/querytables/')) or
                   n.endswith(('vbaproject.bin','connections.xml')) for n in names):
                raise ValueError('chart workbook contains unsupported active or linked content')
            for e in entries:
                if not e.filename.lower().endswith('.rels'): continue
                root=ET.fromstring(book.read(e),parser=ET.XMLParser(resolve_entities=False,no_network=True))
                if root.getroottree().docinfo.doctype or any(
                    n.get('TargetMode','').lower()=='external' for n in root):
                    raise ValueError('chart workbook contains unsupported external references')
        return sha(raw)
    root=ET.fromstring(raw,parser=ET.XMLParser(resolve_entities=False,no_network=True))
    if root.getroottree().docinfo.doctype:
        raise ValueError('DOCTYPE in chart part')
    deps={key:(r.reltype,dependency(r,depth,state)) for key,r in part.rels.items()}
    for node,name,rid in pointrels(root):
        if rid not in deps:
            raise ValueError('dangling chart dependency')
        node.set(name,'sha256:'+deps[rid][1])
    suffix='\n'.join(k+'='+v for k,v in sorted(deps.values())).encode()
    return sha(c14n(root)+b'\n'+suffix)

def dependency(r, depth, state):
    if r.is_external:
        raise ValueError('external chart workbook/dependency not transferred')
    return digest_part(r.target_part,r.reltype,depth+1,state)

def chart_label_candidates(obj):
    """Extract potential visible tokens, not invisible cache values."""
    root=obj.chart.part._element
    chart=root.find(NSC+'chart')
    title=chart.find(NSC+'title')
    named=[]
    if title is not None:
        named=[''.join(n.text or '' for n in title.iter('{http://schemas.openxmlformats.org/drawingml/2006/main}t'))]
    plot=chart.find(NSC+'plotArea')
    legend=chart.find(NSC+'legend')
    series=list(plot.iter(NSC+'ser'))
    cats=[]
    if any(ax.tag in (NSC+'catAx',NSC+'dateAx') and (
        ax.find(NSC+'delete') is None or ax.find(NSC+'delete').get('val') not in ('1','true')) and (
        ax.find(NSC+'tickLblPos') is None or ax.find(NSC+'tickLblPos').get('val')!='none'
    ) for ax in plot):
        cats=[p.text for ser in series for cat in ser.findall(NSC+'cat')
              for p in cat.iter(NSC+'v')]
    names=[v.text for ser in series for tx in ser.findall(NSC+'tx') for v in tx.iter(NSC+'v')] if legend is not None else []
    return [list(dict.fromkeys(x for x in g if x and any(c.isalpha() for c in x)))[:40] for g in (named,cats,names)]

def clone_parts(root_part, package, allocate):
    """Only chart/OOXML workbook/style assets; no source slide/layout/theme imports."""
    memo={}
    def clone(part, reltype):
        key=id(part)
        if key in memo:
            return memo[key]
        name=allocate(SUPPORT[reltype][0])
        new=Part(PackURI(name),part.content_type,package,part.blob)
        memo[key]=new
        repl={}
        for rid,r in part.rels.items():
            if r.is_external or r.reltype not in SUPPORT:
                raise ValueError('unsupported chart dependency')
            repl[rid]=new.relate_to(clone(r.target_part,r.reltype),r.reltype)
        if repl:
            tree=ET.fromstring(new.blob,parser=ET.XMLParser(resolve_entities=False,no_network=True))
            for node,name,rid in pointrels(tree):
                node.set(name,repl[rid])
            new.blob=ET.tostring(tree,encoding='UTF-8',xml_declaration=True,standalone=True)
        return new
    return clone(root_part,RT.CHART)

def chart_frame(src, slide, geom, slot):
    """Attach a trusted local chart graph to a newly instantiated target slide."""
    root=src.chart.part
    expected=digest_part(root,RT.CHART)
    used={str(p.partname) for p in slide.part.package.iter_parts()}
    def allocate(pattern):
        i=1
        while pattern%i in used: i+=1
        name=pattern%i
        used.add(name)
        return name
    part=clone_parts(root,slide.part.package,allocate)
    chartid=slide.part.relate_to(part,RT.CHART)
    el=deepcopy(src._element)
    # Do not copy source chart frame attributes, hyperlinks, locks, or source ph idx.
    graph=deepcopy(el.find('{*}graphic'))
    for node,name,_ in pointrels(graph):
        if node.tag!=NSC+'chart' or name!=RID:
            raise ValueError('unsupported relationship in source chart frame')
        node.set(name,chartid)
    x,y,w,h=map(int,geom)
    from pptx.oxml.shapes.graphfrm import CT_GraphicalObjectFrame
    frame=CT_GraphicalObjectFrame.new_graphicFrame(slide.shapes._next_shape_id,'Native evidence chart',x,y,w,h)
    frame.replace(frame.graphic,graph)
    if slot is not None:
        ph=deepcopy(slot._element.xpath('./p:nvSpPr/p:nvPr/p:ph')[0])
        validate_idx=slot.placeholder_format.idx
        frame.nvGraphicFramePr.nvPr.append(ph)
        tree=slot._element.getparent()
        tree.replace(slot._element,frame)
    else:
        validate_idx=None
        slide.shapes._spTree.insert_element_before(frame,'p:extLst')
    obj=slide.shapes._shape_factory(frame)
    return obj, expected, validate_idx

def table_signature(table):
    return [
       [dict(text=c.text, merge=[c.is_merge_origin,c.is_spanned,c.span_height,c.span_width],
             rich=signature(c.text_frame)) for c in row.cells]
       for row in table.rows
    ]

def text_plan(tf, part, flags, marker):
    out=[]
    for p in tf.paragraphs:
        raw=[]
        row={'text':p.text,'_native':raw}
        pp=p._p.pPr
        if pp is not None:
            bullet=next((child for child in pp.iterchildren() if ET.QName(child).localname.startswith('bu')
                and ET.QName(child).localname in ('buChar','buAutoNum','buBlip','buNone')),None)
            if bullet is not None and ET.QName(bullet).localname=='buChar':
                row['level']=p.level
                row['_bullet']=bullet.get('char','•')
            elif bullet is not None and ET.QName(bullet).localname!='buNone':
                flags.append(f'{marker}: custom bullet not transferred')
        if p.alignment is not None:
            row['_align']=p.alignment
        for child in p._p:
            if child.tag.endswith('}pPr') or child.tag.endswith('}endParaRPr'): continue
            ty=ET.QName(child).localname
            if ty=='br':
                raw.append({'br':True})
                continue
            if ty!='r':
                # Preserve the visible field value without claiming preserved behavior.
                value=''.join(e.text or '' for e in child.findall('{*}t'))
                if value: raw.append({'text':value})
                flags.append(f'{marker}: dynamic field/unknown text node')
                continue
            run=child.find('{*}t')
            prop=child.find('{*}rPr')
            entry={'text':run.text or '' if run is not None else ''}
            if prop is not None:
                for attr in ('b','i','u','strike','baseline'):
                    if prop.get(attr) is not None: entry[attr]=prop.get(attr)
                click=prop.find('{*}hlinkClick')
                if click is not None:
                    rid=click.get(RID,'')
                    r=part.rels.get(rid)
                    if r is not None and r.is_external and r.reltype==RT.HYPERLINK and urlsplit(r.target_ref).scheme.lower() in ('https','http','mailto'):
                        entry['url']=r.target_ref
                    else:
                        flags.append(f'{marker}: unsupported in-package or non-web hyperlink')
                if prop.find('{*}hlinkMouseOver') is not None:
                    flags.append(f'{marker}: mouse-over link not transferred')
            raw.append(entry)
        out.append(row)
    return out

def signature(tf):
    """Re-read logical runs based on the exact generated part and real links."""
    part=tf.part
    clean=[]
    for row in text_plan(tf,part,[],'verify'):
        clean.append([dict(sorted(r.items())) for r in row['_native']])
    return clean

def emit_run(p, r, pt, fonts, title=False):
    if r.get('br'):
        p.add_line_break()
        return
    from pptx.util import Pt
    run=p.add_run()
    run.text=r['text']
    run.font.size=Pt(pt*.78 if r.get('baseline','0') not in ('0','') else pt)
    rp=run._r.get_or_add_rPr()
    for attr in ('b','i','u','strike','baseline'):
        if attr in r: rp.set(attr,r[attr])
    if title and 'b' not in r: rp.set('b','1')
    for tag,font in zip(('latin','ea','cs'),fonts):
        element=OxmlElement('a:'+tag)
        element.set('typeface',font)
        rp.append(element)
    if 'url' in r:
        run.hyperlink.address=r['url']
