import argparse, json, shutil, subprocess, tempfile
from io import BytesIO
from pathlib import Path
from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER as P
from PIL import Image
from pptx.util import Pt

def write(p,obj):
    with tempfile.NamedTemporaryFile(dir=p.parent,delete=False) as f:
        t=Path(f.name); f.write(json.dumps(obj,ensure_ascii=False,indent=2).encode())
    t.replace(p)

def slots(s):
    return {p.placeholder_format.idx:p for p in s.placeholders if p.width and p.height and p.width>0 and p.height>0}

def layout(p,row):
    return p.slide_masters[row.get('master',0)].slide_layouts[row['layout']]

def clear(p):
    for z in list(p.slides._sldIdLst):
        p.part.drop_rel(z.rId); p.slides._sldIdLst.remove(z)

def inventory(file):
    p=Presentation(file); clear(p); rows=[]
    for i,m in enumerate(p.slide_masters):
        for j,l in enumerate(m.slide_layouts):
            s=p.slides.add_slide(l)
            rows.append(dict(master=i,layout=j,name=l.name,slots=[
                dict(idx=k,text=ph.has_text_frame,picture=ph.placeholder_format.type==P.PICTURE,
                     box=list(map(int,(ph.left,ph.top,ph.width,ph.height))))
                for k,ph in slots(s).items()]))
    return dict(width=p.slide_width,height=p.slide_height,layouts=rows)

def overlaps(a,b):
    x,y,w,h=a; X,Y,W,H=b
    return min(x+w,X+W)>max(x,X) and min(y+h,Y+H)>max(y,Y)

def box(ph):
    return tuple(map(int,(ph.left,ph.top,ph.width,ph.height)))

def in_bounds(b,p):
    x,y,w,h=b
    return x>=0 and y>=0 and w>0 and h>0 and x+w<=p.slide_width and y+h<=p.slide_height

def safe_file(base,name):
    p=(base/name).resolve()
    if not p.is_relative_to(base) or not p.is_file(): raise ValueError('source file unavailable/outside input root')
    return p

def material(shape):
    if shape.shape_type==13 or hasattr(shape,'image'):
        pic=(shape.crop_left,shape.crop_top,shape.crop_right,shape.crop_bottom)
        if any(abs(x)>0.0001 for x in pic): return 'unsupported_crop'
        if abs(shape.rotation or 0)>0.0001:return 'unsupported_rotation'
        return 'picture'
    if shape.shape_type not in (14,17,1) or not shape.has_text_frame:return 'unsupported_object'
    if any(node.tag.endswith(('}hlinkClick','}hlinkMouseOver','}fld')) for node in shape._element.iter()):
        return 'unsupported_fields_or_links'
    return 'text' if shape.text.strip() else 'empty'

def source_inventory(path):
    p=Presentation(path)
    return [{'slide':i,'items':[{'id':h.shape_id,'kind':material(h),'text':h.text if h.has_text_frame else None}
            for h in s.shapes if material(h)!='empty']} for i,s in enumerate(p.slides,1)]

def adapt_rows(plan,base):
    start=safe_file(base,plan['starting']); old=Presentation(start); proposed=plan['slides']
    if len(proposed)!=len(old.slides):raise ValueError('adapt mode preserves original slide count and order')
    catalog=dict(plan.get('source_map',{})); rows=[]
    for i,(s,row) in enumerate(zip(old.slides,proposed),1):
        actual={h.shape_id:(h,material(h)) for h in s.shapes if material(h)!='empty'}
        if any(k.startswith('unsupported') for _,k in actual.values()):
            raise ValueError(f'source slide {i} has unsupported native objects, links, crop or rotation; original preserved')
        if row.get('slots') or row.get('notes') or row.get('figure'):
            raise ValueError(f'source slide {i}: adapt mode only copies; it does not accept rewritten content')
        copies={int(k):int(v) for k,v in row.get('copy',{}).items()}
        pic=row.get('copy_picture')
        ids=list(copies.values())+([int(pic['id'])] if pic else [])
        if len(ids)!=len(set(ids)) or set(ids)!=set(actual):
            raise ValueError(f'source slide {i}: every nonempty source object must be mapped exactly once')
        if any(actual[x][1]!='text' for x in copies.values()) or (pic and actual[int(pic['id'])][1]!='picture'):
            raise ValueError(f'source slide {i}: wrong object type in copy map')
        nf=s.notes_slide.notes_text_frame if s.has_notes_slide else None
        note=nf.text if nf is not None else ''
        tag=f'original-slide-{i}'
        catalog[tag]=f"{plan['starting']}, slide {i}; original-slide provenance, not primary paper evidence"
        item=dict(row,slots={str(k):actual[v][0].text for k,v in copies.items()},notes=note,
                  sources=list(dict.fromkeys(row.get('sources',[])+[tag])),preserve_notes=True,origin_slide=i)
        if pic:
            im=actual[int(pic['id'])][0].image
            if im.ext.lower() not in ('png','jpg','jpeg'):raise ValueError(f'source slide {i}: unsupported embedded image format')
            item['figure']={'slot':int(pic['slot']),'source':tag,'blob':im.blob}
        rows.append(item)
    return rows,catalog

def contract_valid(spec,val):
    key=spec.get('type') if isinstance(spec,dict) else spec
    checks={'string':lambda x:isinstance(x,str),'path':lambda x:isinstance(x,str),
            'array':lambda x:isinstance(x,list),'object':lambda x:isinstance(x,dict),
            'integer':lambda x:type(x) is int,'number':lambda x:type(x) in (int,float),
            'boolean':lambda x:type(x) is bool}
    options=spec.get('enum') if isinstance(spec,dict) else None
    return (key not in checks or checks[key](val)) and (not options or val in options)

def build(case,plan,base,out,no_render):
    out.mkdir(parents=True,exist_ok=True)
    if any((out/name).exists() for name in ('result.json','presentation.pptx','presentation.pdf','.native-draft.pptx')) or any(out.glob('slide-*.png')):
        raise ValueError('output already has a prior run; use a fresh directory to avoid stale deliverables')
    result=dict(plan.get('result_fields',{})); contract=case.get('output_contract',{})
    if isinstance(contract,list): required=contract
    elif isinstance(contract,dict): required=list(contract.get('required',contract.get('properties',contract)))
    else: required=[]
    for k in required: result.setdefault(k,None)
    result['case_id']=case.get('case_id'); result['status']='partial'
    state=dict(exceptions=[],pages=[],pptx=None,pdf=None,pngs=[])
    def flush():
        result['adapt_audit']=state
        for k in required:
            v=plan.get('bindings',{}).get(k)
            if v in state: result[k]=state[v]
        write(out/'result.json',result)
    flush()
    if not result['case_id']:
        state['exceptions'].append('missing original case ID'); flush(); return
    try:
        mode=plan.get('mode','generate')
        if mode not in ('generate','adapt') or (plan.get('starting') and mode!='adapt'):
            raise ValueError('starting deck requires explicit adapt mode; original preserved')
        target=safe_file(base,plan['template']); p=Presentation(target); clear(p)
        rows,catalog=adapt_rows(plan,base) if mode=='adapt' else (plan['slides'],plan.get('source_map',{}))
        expected=plan['slide_count']
        if len(rows)!=expected or not rows: raise ValueError('planned slide count differs from required slide count')
        state['mode']=mode
        for i,row in enumerate(rows,1):
            flags=[]; s=p.slides.add_slide(layout(p,row)); live=slots(s)
            text=row.get('slots',{}); units=dict(row.get('figure') or {})
            figure_source=units.get('source')
            expected_figure=bool(units) or row.get('figure_required') is True
            if expected_figure and not units:flags.append('required figure plan missing')
            tags=row.get('sources',[])
            if not tags or any(not catalog.get(tag) for tag in tags): flags.append('source tag missing or unbound')
            text_done=[]
            for idx,value in text.items():
                ph=live.get(int(idx))
                if not ph or not ph.has_text_frame or ph.placeholder_format.type==P.PICTURE or not in_bounds(box(ph),p):
                    flags.append(f'text slot {idx} not writable'); continue
                ph.text_frame.text='\n'.join(map(str,value)) if isinstance(value,list) else str(value)
                text_done.append(int(idx))
            native_picture=False
            if units:
                try:
                    if not figure_source or figure_source not in catalog: raise ValueError('figure provenance unresolved')
                    fn=BytesIO(units['blob']) if 'blob' in units else safe_file(base,units['file'])
                    if not isinstance(fn,BytesIO) and fn.suffix.lower() not in ('.png','.jpg','.jpeg'): raise ValueError('unsupported picture format')
                    chosen=live.get(units.get('slot'))
                    candidates=([chosen] if chosen is not None else [])+[v for v in live.values() if v is not chosen and v.placeholder_format.type==P.PICTURE]
                    reserved=[box(live[k]) for k in text_done]
                    usable=next((box(h) for h in candidates if in_bounds(box(h),p) and not any(overlaps(box(h),z) for z in reserved)),None)
                    caption_box=None
                    if not usable and chosen is not None and chosen.placeholder_format.idx in text_done and chosen.placeholder_format.type in (P.OBJECT,P.BODY):
                        # Retain the editable caption in a shallow band at the bottom of this same native slot.
                        x,y,w,h=box(chosen); pad=min(w,h)//30; band=max(h//5,365760)
                        adjusted=(x+pad,y+pad,w-2*pad,h-band-2*pad)
                        rest=[box(live[k]) for k in text_done if k!=chosen.placeholder_format.idx]
                        if in_bounds(adjusted,p) and not any(overlaps(adjusted,z) for z in rest):
                            caption_box=(x+pad,y+h-band,w-2*pad,band); usable=adjusted
                    if usable is None: raise ValueError('no free bounded native slot for required figure')
                    x,y,w,h=usable
                    with Image.open(fn) as img: iw,ih=img.size; img.verify()
                    scale=min(w/iw,h/ih); a,b=round(iw*scale),round(ih*scale)
                    if isinstance(fn,BytesIO):fn.seek(0)
                    pic=s.shapes.add_picture(fn if isinstance(fn,BytesIO) else str(fn),x+(w-a)//2,y+(h-b)//2,width=a,height=b)
                    if caption_box:
                        text_box=s.shapes.add_textbox(*caption_box)
                        tf=text_box.text_frame
                        tf.word_wrap=True
                        tf.text=chosen.text_frame.text
                        for paragraph in tf.paragraphs:
                            paragraph.font.size=Pt(14)
                        chosen.text_frame.clear()
                    native_picture=pic.shape_type==13 and in_bounds(box(pic),p)
                    if not native_picture: raise ValueError('native picture verification failed')
                except (ValueError,KeyError,OSError) as e: flags.append(str(e))
            note=row.get('notes')
            nf=s.notes_slide.notes_text_frame
            if nf is None or not note: flags.append('speaker notes missing')
            elif row.get('preserve_notes'): nf.text=str(note)
            else: nf.text=str(note)+'\n'+'\n'.join(f'{k}: {catalog[k]}' for k in dict.fromkeys(tags+([figure_source] if native_picture else [])) if k in catalog)
            state['pages'].append(dict(page=i,layout=s.slide_layout.name,requested_text=len(text),written_text=len(text_done),required_picture=expected_figure,native_picture=native_picture,source_slide=row.get('origin_slide'),sources=tags,figure_source=figure_source if native_picture else None,flags=flags))
            state['exceptions'].extend(f'page {i}: {v}' for v in flags)
        draft=out/'.native-draft.pptx'; dest=out/'presentation.pptx'
        p.save(draft);check=Presentation(draft)
        if len(check.slides)!=expected: raise ValueError('native PPTX round-trip slide mismatch')
        for q,s in zip(state['pages'],check.slides):
            if q['required_picture'] and not (q['native_picture'] and any(h.shape_type==13 for h in s.shapes)): 
                state['exceptions'].append(f"page {q['page']}: required picture absent on round trip")
        draft.replace(dest); state['pptx']=dest.name
        flush()
        lo=shutil.which('soffice') or shutil.which('libreoffice')
        pp=shutil.which('pdftoppm')
        if no_render or not lo or not pp: raise ValueError('real PDF/PNG export unavailable')
        with tempfile.TemporaryDirectory() as td:
            d=Path(td); pdf=d/'presentation.pdf'
            subprocess.run([lo,'-env:UserInstallation='+(d/'profile').as_uri(),'--headless','--convert-to','pdf','--outdir',str(d),str(dest)],check=True,capture_output=True,timeout=90)
            with pdf.open('rb') as f:
                if not f.read(5)==b'%PDF-': raise ValueError('renderer did not produce real PDF')
            subprocess.run([pp,'-r','110','-png',str(pdf),str(d/'slide')],check=True,capture_output=True,timeout=60)
            figs=sorted(d.glob('slide-*.png'))
            if len(figs)!=expected: raise ValueError('rasterized page count mismatch')
            for img in figs:
                with Image.open(img) as im: im.verify()
                shutil.copyfile(img,out/img.name); state['pngs'].append(img.name)
            shutil.copyfile(pdf,out/pdf.name); state['pdf']=pdf.name
        specs=contract.get('properties',contract) if isinstance(contract,dict) else {}
        for k in required:
            if k=='status': continue
            v=plan.get('bindings',{}).get(k); actual=state[v] if v in state else result[k]
            if actual is None or not contract_valid(specs.get(k),actual):
                state['exceptions'].append(f'case contract field missing or invalid: {k}')
        if not state['exceptions']: result['status']='complete'
    except (KeyError,IndexError,ValueError,TypeError,OSError,subprocess.SubprocessError) as e:
        state['exceptions'].append(str(e))
    flush()

def read(p): return json.loads(p.read_text(encoding='utf-8-sig'))
if __name__=='__main__':
    cli=argparse.ArgumentParser()
    sub=cli.add_subparsers(dest='cmd',required=True)
    a=sub.add_parser('inspect'); a.add_argument('template',type=Path); a.add_argument('--starting',type=Path)
    b=sub.add_parser('build')
    for key in ('case','plan','input','output'): b.add_argument(key,type=Path)
    b.add_argument('--no-render',action='store_true')
    o=cli.parse_args()
    if o.cmd=='inspect':
        info=inventory(o.template)
        if o.starting: info['starting']=source_inventory(o.starting)
        print(json.dumps(info,ensure_ascii=True))
    else: build(read(o.case),read(o.plan),o.input.resolve(),o.output.resolve(),o.no_render)
