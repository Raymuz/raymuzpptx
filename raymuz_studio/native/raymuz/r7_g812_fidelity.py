"""G8.12.15 complete equation layout engine.

Original OMML is not reconstructed or paraphrased. Equation content is rendered
from its source XML, identity-checked, and placed on dedicated source-equation
slides when no existing reserved slots are available. Fail closed for any
unrenderable equation. This engine certifies structure and artifact presence,
NOT expert mathematical visual equivalence.
"""
from __future__ import annotations
import hashlib, io, json, re, subprocess, shutil, os
from copy import deepcopy
from pathlib import Path
from lxml import etree


def canon(node):
    return etree.tostring(node, method='c14n', with_comments=False)


def structural_identity(node):
    def walk(n):
        return [str(n.tag), sorted((str(k),str(v)) for k,v in n.attrib.items()),
                n.text or '', [[walk(c),c.tail or ''] for c in n]]
    return hashlib.sha256(json.dumps(walk(node),ensure_ascii=False,separators=(',',':')).encode()).hexdigest()


def extract(source):
    from docx import Document
    doc=Document(str(source)); out=[]
    for i,p in enumerate(doc.paragraphs):
        for n in p._p.xpath('.//m:oMath'):
            context=' '.join(doc.paragraphs[j].text for j in range(max(i-2,0),min(len(doc.paragraphs),i+3)))
            out.append({'index':len(out)+1,'paragraph':i,'sha256':hashlib.sha256(canon(n)).hexdigest(),
                        'structure_sha256':structural_identity(n),'node':deepcopy(n),'context':context})
    return out


def verify_roundtrip(entry, node):
    check=structural_identity(node)
    if check!=entry['structure_sha256']:
        raise RuntimeError('OMML_SOURCE_IDENTITY_LOST: structure altered')
    return {'source_omml_sha256':entry['sha256'], 'structural_sha256':check,
            'source_identity_verified':True}


def render_omml(entry,workspace):
    from docx import Document
    from PIL import Image, ImageChops
    import fitz
    workspace=Path(workspace);workspace.mkdir(parents=True,exist_ok=True)
    stem=f'original_equation_{entry["index"]:03d}'
    docx=workspace/(stem+'.docx')
    word=Document(); s=word.sections[0];s.top_margin=s.bottom_margin=s.left_margin=s.right_margin=304800
    word.add_paragraph()._p.append(deepcopy(entry['node']));word.save(docx)
    nodes=Document(docx).paragraphs[0]._p.xpath('.//m:oMath')
    if len(nodes)!=1:raise RuntimeError('OMML_SOURCE_IDENTITY_LOST: object count differs')
    identity=verify_roundtrip(entry,nodes[0])
    cmd=['libreoffice','-env:UserInstallation='+(workspace/(stem+'_profile')).as_uri(),
         '--headless','--convert-to','pdf','--outdir',str(workspace),str(docx)]
    if not shutil.which('libreoffice'):
        raise RuntimeError('SOURCE_OMML_RENDER_DEPENDENCY_MISSING: libreoffice executable')
    result=subprocess.run(cmd,capture_output=True,text=True,timeout=180)
    pdf=docx.with_suffix('.pdf')
    if result.returncode!=0 or not pdf.is_file() or pdf.stat().st_size<1000:
        raise RuntimeError('SOURCE_OMML_RENDER_FAILED: DOCX/PDF requires libreoffice-writer and libreoffice-math; '
                           + 'exit='+str(result.returncode)+' stdout='+result.stdout[-400:]+' stderr='+result.stderr[-400:])
    with fitz.open(pdf) as f:
        pix=f[0].get_pixmap(matrix=fitz.Matrix(3,3),alpha=False)
        image=Image.open(io.BytesIO(pix.tobytes('png'))).convert('RGB')
    diff=ImageChops.difference(image,Image.new('RGB',image.size,'white'))
    bbox=diff.point(lambda x:255 if x>25 else 0).getbbox()
    if not bbox:raise RuntimeError('SOURCE_EQUATION_RENDER_BLANK')
    box=(max(0,bbox[0]-18),max(0,bbox[1]-18),min(image.width,bbox[2]+18),min(image.height,bbox[3]+18))
    image=image.crop(box)
    if image.width<25 or image.height<15:raise RuntimeError('SOURCE_EQUATION_RENDER_TOO_SMALL')
    png=workspace/(stem+'.png');image.save(png)
    return png, {'pixel_size':[image.width,image.height],**identity,
                 'rendered_png_sha256':hashlib.sha256(png.read_bytes()).hexdigest()}


def _put_before(pres, newly_added, before_slide):
    seq=pres.slides._sldIdLst
    node=seq[-1]
    seq.remove(node)
    seq.insert(before_slide,node)


def _reference_offset(pres):
    for i,s in enumerate(pres.slides):
        text=next((sh.text.strip() for sh in s.shapes if sh.has_text_frame and sh.text.strip()),'')
        if re.match(r'(?i)^(references?|bibliography|works cited)\b',text):return i
    for i,s in enumerate(pres.slides):
        text=' '.join(sh.text for sh in s.shapes if sh.has_text_frame)
        if re.search(r'(?i)\bq\s*&\s*a\b|thank you',text):return i
    return len(pres.slides)


def place_equations(pres,source,workspace,limit=None,compact=False):
    from pptx.util import Inches,Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    from PIL import Image
    source=Path(source)
    if source.suffix.lower()!='.docx':return {'state':'NOT_APPLICABLE','source_equations':0,'receipts':[]}
    entries=extract(source)
    if limit is not None: entries=entries[:int(limit)]
    rendered=[];receipts=[]
    for e in entries:
        try:
            path,meta=render_omml(e,workspace)
            rendered.append((e,path,meta))
        except Exception as exc:
            receipts.append({'equation_index':e['index'],'paragraph':e['paragraph'],'state':'HOLD',
                             'reason':type(exc).__name__+': '+str(exc)[:250]})
    # Reserved, deterministic 2-equation pages guarantee no overlap with
    # narrative/tables; no guessed semantic matching or squeezed corner slots.
    insert_at=_reference_offset(pres)
    placements=[]
    from .r9_flow import palette
    from pptx.enum.shapes import MSO_SHAPE
    bg,fg=palette(pres)
    count=4 if compact else 2
    for start in range(0,len(rendered),count):
        batch=rendered[start:start+count]
        slide=pres.slides.add_slide(pres.slide_layouts[6]);_put_before(pres,slide,insert_at)
        insert_at+=1
        slide.background.fill.solid();slide.background.fill.fore_color.rgb=bg
        head=slide.shapes.add_textbox(Inches(.65),Inches(.25),pres.slide_width-Inches(1.3),Inches(.75))
        head.text='Source equations' if start else 'Mathematical model — source equations'
        for p in head.text_frame.paragraphs:
            for run in p.runs:run.font.size=Pt(26);run.font.bold=True;run.font.color.rgb=fg
        notes=[]
        for n,(e,path,meta) in enumerate(batch):
            with Image.open(path) as im:wpx,hpx=im.size
            # Use the entire usable slide width and a dedicated generous row.
            usable_height=pres.slide_height/914400
            row_height=(usable_height-1.25)/2
            row_y=1.2+(n//2 if compact else n)*row_height
            colw=(pres.slide_width-Inches(1.5)-Inches(.26))//2 if compact else pres.slide_width-Inches(1.5)
            left_edge=Inches(.75)+(n%2)*(colw+Inches(.26)) if compact else Inches(.75)
            label=slide.shapes.add_textbox(left_edge,Inches(row_y),colw,Inches(.38))
            label.text=f'Equation {e["index"]}  ·  original manuscript paragraph {e["paragraph"]+1}'
            if compact:label.text='Equation '+str(e['index'])
            for p in label.text_frame.paragraphs:
                for run in p.runs:run.font.size=Pt(16);run.font.color.rgb=fg
            panel_y=row_y+.48
            panel_h=row_height-.81
            panel=slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,left_edge,Inches(panel_y),colw,Inches(panel_h))
            panel.fill.solid();panel.fill.fore_color.rgb=RGBColor(255,255,255);panel.line.fill.background()
            panel.name='Equation panel '+str(e['index'])
            max_w=panel.width-Inches(.5);max_h=min(panel.height-Inches(.35),Inches(max(.85,hpx/75)))
            w=min(max_w,int(max_h*wpx/hpx));h=int(w*hpx/wpx)
            if h>max_h:
                h=max_h;w=int(h*wpx/hpx)
            if w<Inches(.75) or h<Inches(.20):
                receipts.append({'equation_index':e['index'],'paragraph':e['paragraph'],'state':'HOLD',
                                 'reason':'UNREADABLE_EVEN_IN_RESERVED_LAYOUT','pixel_size':meta['pixel_size']})
                continue
            left=left_edge+(colw-w)//2;top=panel.top+(panel.height-h)//2
            assert panel.left<left and top>panel.top and left+w<panel.left+panel.width and top+h<panel.top+panel.height
            shape=slide.shapes.add_picture(str(path),left,top,width=w,height=h)
            if shape.shape_type!=MSO_SHAPE_TYPE.PICTURE:
                raise RuntimeError('MATH_PICTURE_NOT_EMBEDDED')
            embedded=hashlib.sha256(shape.image.blob).hexdigest()
            if embedded!=meta['rendered_png_sha256']:
                raise RuntimeError('MATH_IMAGE_BYTES_MISMATCH')
            receipt={'equation_index':e['index'],'paragraph':e['paragraph'],'state':'PLACED',
                     'slide':insert_at,'shape_id':shape.shape_id,'image_sha256':embedded,
                     'display_width_inches':round(w/914400,2),'display_height_inches':round(h/914400,2),**meta}
            receipts.append(receipt);placements.append(receipt)
            notes.append(f'Original manuscript equation {e["index"]}; paragraph {e["paragraph"]+1}; source hash {e["sha256"]}. Verify visual notation against original.')
        slide.notes_slide.notes_text_frame.text='\n'.join(notes) or 'Source equation rendering requires review.'
    success=len(placements)==len(entries) and all(r['state']=='PLACED' for r in receipts)
    if not success:
        # Persist detailed receipt even when the caller raises and discards a PPTX.
        # This is a diagnostic artifact, NOT a silent pass.
        details={'source_equations':len(entries),'placed':len(placements),'failed':
                 [r for r in receipts if r.get('state')!='PLACED']}
        Path(workspace).mkdir(parents=True,exist_ok=True)
        (Path(workspace)/'EQUATION_FAILURE_RECEIPT.json').write_text(json.dumps(details,indent=2,default=str))
        raise RuntimeError('EQUATION_PLACEMENT_INCOMPLETE: '+json.dumps(details,default=str)[:1600])
    return {'state':'PASS_STRUCTURE_AND_PLACEMENT' if success else 'PLACEMENT_HOLD',
            'source_equations':len(entries),'placed':len(placements),'new_equation_slides':(len(rendered)+count-1)//count,
            'receipts':receipts,'visual_equivalence_certified':False,
            'layout_policy':'RESERVED_EQUATION_SLIDES_BEFORE_REFERENCES'}
