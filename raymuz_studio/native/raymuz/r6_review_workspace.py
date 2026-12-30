"""Raymuz R6 in-browser slide review and user-approved revision.

Works on generated PPTX/PDF artifacts; never modifies the source manuscript.
This is a deterministic editor, not a generative model.
"""
from __future__ import annotations
from pathlib import Path
from html import escape
from io import BytesIO
import base64, hashlib, json, shutil, subprocess, tempfile, uuid, zipfile


def _path(value):
    if isinstance(value,dict): return Path(str(value.get('path') or value.get('name') or ''))
    return Path(str(value or ''))


def _embed_preview(path):
    p=_path(path)
    if not p.is_file():return '<p style="color:#a32">Preview unavailable; try regenerating the PDF.</p>'
    if p.suffix.lower() not in ('.png','.jpeg','.jpg','.webp'):
        return '<p>Unsupported slide preview format</p>'
    mime='image/png' if p.suffix.lower()=='.png' else 'image/webp' if p.suffix.lower()=='.webp' else 'image/jpeg'
    encoded=base64.b64encode(p.read_bytes()).decode('ascii')
    return f'<img src="data:{mime};base64,{encoded}" alt="Slide preview" style="width:100%;height:auto;background:white;object-fit:contain;display:block;border-radius:8px"/>'


def render_preview_html(previews, max_images=100):
    blocks=[]
    for idx,item in enumerate((previews or [])[:max_images],1):
        path=item.get('image') or item.get('path') if isinstance(item,dict) else item[0] if isinstance(item,(tuple,list)) else item
        if isinstance(path,dict):path=path.get('path') or path.get('image')
        if not path:continue
        blocks.append('<div style="background:white;border:1px solid #cbd5e1;border-radius:10px;overflow:hidden;box-shadow:0 1px 4px #0001">'
            +_embed_preview(path)+f'<div style="padding:9px 12px;color:#203047;font-size:13px">Slide {idx}</div></div>')
    if not blocks:return '<section style="padding:26px;background:#f1f5f9;color:#334155;border-radius:10px">Generate a presentation to review its slides. No download starts automatically.</section>'
    return '<section style="padding:14px;background:#e8edf4;border-radius:12px"><div style="font-weight:700;color:#12243c;margin:0 0 12px">Actual slides — choose a slide number below to revise</div><div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(310px,1fr));gap:14px">'+''.join(blocks)+'</div></section>'


def pdf_previews(pdf_path,out_dir,max_pages=120):
    try: import pymupdf
    except ImportError: import fitz as pymupdf
    out=Path(out_dir);out.mkdir(parents=True,exist_ok=True)
    paths=[]
    with pymupdf.open(pdf_path) as pdf:
        for i in range(min(len(pdf),max_pages)):
            p=out/f'slide_{i+1:03d}.png'
            pdf[i].get_pixmap(matrix=pymupdf.Matrix(1.5,1.5),alpha=False).save(p)
            paths.append(str(p))
    return paths


def _shape_choices(slide):
    choices=[]
    for i,s in enumerate(slide.shapes):
        if s.has_text_frame and s.text.strip():
            choices.append((f'{i}: '+s.text.replace('\n',' / ')[:85],str(i)))
    return choices


def load_review_slide(pptx_path,pdf_path,number):
    from pptx import Presentation
    pptx=_path(pptx_path);pdf=_path(pdf_path)
    if not pptx.is_file():return '<p>No generated PowerPoint available.</p>',[],None,'Generate a presentation first.'
    pres=Presentation(str(pptx));n=int(number or 1)
    if not 1<=n<=len(pres.slides):return '<p>Invalid slide number.</p>',[],None,f'Choose slide 1–{len(pres.slides)}.'
    slides=pdf_previews(pdf,pptx.parent/'review_previews',max_pages=max(120,n)) if pdf.is_file() else []
    preview=_embed_preview(slides[n-1]) if len(slides)>=n else '<p>PDF preview unavailable.</p>'
    choices=_shape_choices(pres.slides[n-1]);val=choices[0][1] if choices else None
    return preview,choices,val,f'Slide {n} of {len(pres.slides)} · {len(choices)} editable text boxes. Select a text box to load its text.'


def read_text(pptx_path,number,shape_index):
    from pptx import Presentation
    p=_path(pptx_path)
    if not p.is_file() or shape_index is None:return ''
    pres=Presentation(str(p));n=int(number)-1;i=int(shape_index)
    if n<0 or n>=len(pres.slides):return ''
    shapes=pres.slides[n].shapes
    if i<0 or i>=len(shapes) or not shapes[i].has_text_frame:return ''
    return shapes[i].text


def _style_copy(shape,new_text):
    # Preserve first existing run's font settings and paragraph alignment.
    from pptx.util import Pt
    tf=shape.text_frame
    para=tf.paragraphs[0] if tf.paragraphs else None
    old=para.runs[0] if para is not None and para.runs else None
    font={}
    if old:
        font={'name':old.font.name,'size':old.font.size,'bold':old.font.bold,'italic':old.font.italic}
        try:font['color']=old.font.color.rgb
        except Exception:pass
    align=para.alignment if para else None
    tf.text=str(new_text)
    tf.word_wrap=True
    p=tf.paragraphs[0]
    if align is not None:p.alignment=align
    for run in p.runs:
        for k in ('name','size','bold','italic'):
            if font.get(k) is not None:setattr(run.font,k,font[k])
        if font.get('color') is not None:run.font.color.rgb=font['color']


def _add_note(slide,note):
    # Updating visible slide content is deliberate; author should review narration separately.
    try:
        if slide.has_notes_slide:
            frame=slide.notes_slide.notes_text_frame
            if frame:frame.text=(frame.text or '')+'\n[Slide revised after generation; review the speaking notes for accuracy.]'
    except Exception:pass


def _cover_full_bleed(prs,photo_path=None):
    from pptx.util import Inches,Pt
    from pptx.dml.color import RGBColor
    from PIL import Image
    slide=prs.slides[0];pictures=[s for s in slide.shapes if s.shape_type==13]
    p=_path(photo_path) if photo_path else None
    if p is None or not p.is_file():
        if not pictures:raise ValueError('No presenter photo is embedded in the cover; upload a valid image')
        source=BytesIO(pictures[-1].image.blob)
    else:source=str(p)
    with Image.open(source) as im:
        iw,ih=im.size
    W,H=prs.slide_width,prs.slide_height
    ratio=max(W/iw,H/ih)
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import PP_ALIGN
    import pptx.oxml.xmlchemy
    # Remove only opaque full-canvas decorative rectangles that would otherwise
    # hide the background photograph; retain all institutional text elements.
    for background in list(slide.shapes):
        if (not background.has_text_frame or not background.text.strip()) and background.width>=W*.96 and background.height>=H*.96 and background.shape_type!=13:
            node=background._element;node.getparent().remove(node)
    # Remove previous cover photo(s), but preserve title and academic metadata.
    for s in pictures:
        el=s._element;el.getparent().remove(el)
    pic=slide.shapes.add_picture(source,0,0,width=int(iw*ratio),height=int(ih*ratio))
    pic.left=(W-pic.width)//2;pic.top=(H-pic.height)//2
    tree=slide.shapes._spTree;tree.remove(pic._element);tree.insert(2,pic._element)
    # Make a dark transparent left panel over the image for academic metadata.
    overlay=slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,0,0,int(W*.68),H)
    overlay.fill.solid();overlay.fill.fore_color.rgb=RGBColor(8,22,42)
    overlay.line.fill.background()
    # alpha=70% opacity; keep the photo visible under the text panel.
    from pptx.oxml.xmlchemy import OxmlElement
    fill=overlay.fill._xPr.solidFill
    srgb=fill.srgbClr
    alpha=OxmlElement('a:alpha');alpha.set('val','70000');srgb.append(alpha)
    tree.remove(overlay._element);tree.insert(3,overlay._element)
    # Reposition the existing text boxes above the photo/panel.
    text_shapes=[s for s in slide.shapes if s.has_text_frame and s.text.strip()]
    content=[s for s in text_shapes if s.width>Inches(2.0)]
    n=len(content)
    for i,s in enumerate(content):
        s.left=Inches(.6);s.width=int(W*.58)
        s.top=Inches(.6 + i*max(.55, min(.95,5.6/max(1,n))))
        s.height=max(s.height,Inches(.48))
        for para in s.text_frame.paragraphs:
            for run in para.runs:
                run.font.color.rgb=RGBColor(255,255,255)
    return 'Applied full-slide background image; original institution/title/author text retained'


def _add_source_table(prs,evidence_zip,table_id,hard_limit=None):
    from pptx.util import Inches,Pt
    from pptx.dml.color import RGBColor
    source=_path(evidence_zip)
    if not source.is_file():raise ValueError('Complete evidence ZIP is unavailable')
    with zipfile.ZipFile(source) as z:
        inventory=json.loads(z.read('source_inventory.json'))
    tables=inventory.get('source_document',{}).get('tables',[])
    requested=str(table_id or '').strip().upper()
    match=next((t for t in tables if str(t.get('id','')).upper()==requested),None)
    if match is None:raise ValueError('Unknown source table ID. Example: TABLE_001')
    if hard_limit is not None and len(prs.slides)>=hard_limit:
        raise ValueError(f'Strict slide limit {hard_limit} blocks adding another slide; choose a larger maximum or replace existing content')
    rows=match.get('rows') or []
    if not rows:raise ValueError('Selected evidence table is empty')
    if len(rows)>13 or max(map(len,rows))>6:
        raise ValueError('Source table too large for one readable slide. Split it or select a smaller table; no cells were discarded.')
    slide=prs.slides.add_slide(prs.slide_layouts[6]);W,H=prs.slide_width,prs.slide_height
    heading=slide.shapes.add_textbox(Inches(.60),Inches(.40),W-Inches(1.2),Inches(.58))
    heading.text_frame.text=f"Source table — {match['id']}"
    for run in heading.text_frame.paragraphs[0].runs:
        run.font.size=Pt(28);run.font.bold=True;run.font.color.rgb=RGBColor(24,55,93)
    rcount=len(rows);cols=max(map(len,rows));top=Inches(1.35)
    table_height=min(H-Inches(2.1),Inches(.32+rcount*.39))
    table=slide.shapes.add_table(rcount,cols,Inches(.6),top,W-Inches(1.2),table_height).table
    for ri,row in enumerate(rows):
        for ci in range(cols):
            cell=table.cell(ri,ci);cell.text=str(row[ci] if ci<len(row) else '')
            for para in cell.text_frame.paragraphs:
                for run in para.runs:run.font.size=Pt(12 if rcount>8 else 15)
            if ri==0:
                cell.fill.solid();cell.fill.fore_color.rgb=RGBColor(31,66,108)
                for para in cell.text_frame.paragraphs:
                    for run in para.runs:run.font.color.rgb=RGBColor(255,255,255);run.font.bold=True
    foot=slide.shapes.add_textbox(Inches(.6),H-Inches(.55),W-Inches(1.2),Inches(.3))
    foot.text_frame.text=f"Source: original uploaded manuscript · {match['id']} · {match.get('section') or 'Source evidence'}"
    _add_note(slide,'Source table included from uploaded manuscript; verify reading notes')
    return f"Appended complete source table {match['id']} as slide {len(prs.slides)}"


def _convert_to_pdf(pptx,output):
    import os
    with tempfile.TemporaryDirectory(prefix='raymuz_reviewer_lo_') as t:
        cmd=['libreoffice','-env:UserInstallation=file://'+t,'--headless','--convert-to','pdf','--outdir',str(output),str(pptx)]
        result=subprocess.run(cmd,capture_output=True,text=True,timeout=140)
        if result.returncode!=0:raise RuntimeError('PDF conversion failed: '+result.stderr[-500:])
    pdf=output/(pptx.stem+'.pdf')
    if not pdf.is_file():raise RuntimeError('PDF was not produced; '+result.stdout[-500:])
    return pdf



def _continuation_colors(original_slide, presentation):
    """Read theme colors when available; always keep text high contrast."""
    from pptx.dml.color import RGBColor
    from pptx.enum.dml import MSO_FILL_TYPE
    rgb=None
    try:
        if original_slide.background.fill.type==MSO_FILL_TYPE.SOLID:
            rgb=original_slide.background.fill.fore_color.rgb
    except Exception:pass
    if rgb is None:
        for s in original_slide.shapes:
            try:
                if s.width >= presentation.slide_width*.95 and s.height >= presentation.slide_height*.95 and s.fill.type == MSO_FILL_TYPE.SOLID:
                    rgb=s.fill.fore_color.rgb
                    break
            except Exception:continue
    if rgb is None:rgb=RGBColor(255,255,255)
    vals=[v/255 for v in rgb]
    lin=[v/12.92 if v<=.04045 else ((v+.055)/1.055)**2.4 for v in vals]
    lum=sum(x*y for x,y in zip(lin,(.2126,.7152,.0722)))
    # Pick the strongest contrast; works for any custom slide background.
    ink=RGBColor(255,255,255) if 1.05/(lum+.05) >= (lum+.05)/.05 else RGBColor(15,23,42)
    return rgb,ink


def _insert_continuation_after(prs, original_index, point):
    """Create an editable, themed continuation immediately after the full slide."""
    from pptx.dml.color import RGBColor
    from pptx.util import Inches,Pt
    from pptx.enum.shapes import MSO_SHAPE
    original=prs.slides[original_index]
    bg,ink=_continuation_colors(original,prs)
    slide=prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb=bg
    W,H=prs.slide_width,prs.slide_height
    title='Continued evidence'
    for sh in original.shapes:
        if sh.has_text_frame and sh.text.strip() and sh.top < H*.28 and len(sh.text.strip()) < 115:
            title=sh.text.strip().splitlines()[0]
            break
    heading=slide.shapes.add_textbox(Inches(.65),Inches(.55),W-Inches(1.3),Inches(.85))
    heading.text_frame.word_wrap=True
    heading.text_frame.text=title+' — continued'
    for p in heading.text_frame.paragraphs:
        for r in p.runs:
            r.font.name='Liberation Sans';r.font.bold=True;r.font.size=Pt(27);r.font.color.rgb=ink
    # Subtle accent line, editable PowerPoint shape.
    bar=slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,Inches(.68),Inches(1.48),Inches(1.5),Inches(.045))
    bar.fill.solid()
    bar.fill.fore_color.rgb=RGBColor(207,158,69) if bg != RGBColor(255,255,255) else RGBColor(35,74,125)
    bar.line.fill.background()
    body=slide.shapes.add_textbox(Inches(.78),Inches(1.83),W-Inches(1.56),H-Inches(3.13))
    body.text_frame.word_wrap=True
    body.text_frame.margin_left=Inches(.07)
    body.text_frame.margin_right=Inches(.07)
    body.text_frame.text='• '+point
    for p in body.text_frame.paragraphs:
        for r in p.runs:
            r.font.name='Liberation Sans';r.font.size=Pt(19 if len(point)<=240 else 17)
            r.font.color.rgb=ink
    # Preserve attribution when the original slide has one, otherwise DO NOT
    # invent an institutional source or cite synthetic evidence as real.
    attribution='User-added content — confirm source and citation before submission'
    for sh in original.shapes:
        if sh.has_text_frame and sh.text.strip().lower().startswith('source:'):
            attribution=sh.text.strip()[:240]
            break
    foot=slide.shapes.add_textbox(Inches(.68),H-Inches(.66),W-Inches(1.36),Inches(.34))
    foot.text_frame.text=attribution
    for p in foot.text_frame.paragraphs:
        for r in p.runs:
            r.font.name='Liberation Sans';r.font.size=Pt(10);r.font.color.rgb=ink
    # pptx creates new slides at the end. Move it directly after the edited
    # slide so user-visible slide order and narrative continuity stay coherent.
    items=prs.slides._sldIdLst
    new_id=items[-1]
    items.remove(new_id)
    items.insert(original_index+1,new_id)
    _add_note(slide,'Continuation added during review; verify evidence and speaker notes')
    return slide

def apply_review(pptx_path,pdf_path,evidence_path,number,shape_index,new_text,action,image_file,table_id,strict,max_slides):
    """Apply one explicit action after the user clicks Review and apply.

    Returns updated PPTX, PDF, ZIP, full gallery, selected slide, and status.
    """
    from pptx import Presentation
    from pptx.util import Inches,Pt
    from pptx.dml.color import RGBColor
    from PIL import Image
    old=_path(pptx_path)
    if not old.is_file():raise ValueError('Generate a presentation before reviewing')
    pres=Presentation(str(old))
    n=int(number or 1)
    if n<1 or n>len(pres.slides):raise ValueError('Selected slide number is outside the generated deck')
    slide=pres.slides[n-1];action=str(action)
    if action in ('Replace selected text','Remove selected text'):
        if shape_index in (None,''):raise ValueError('Select a text box before editing')
        i=int(shape_index)
        if i<0 or i>=len(slide.shapes) or not slide.shapes[i].has_text_frame:raise ValueError('Invalid text box')
        _style_copy(slide.shapes[i],new_text if action.startswith('Replace') else '')
        _add_note(slide,'Text box revised')
        message=f'{action} on slide {n}'
    elif action=='Add source-supported point':
        txt=str(new_text or '').strip()
        if not txt:raise ValueError('Enter the point to add; do not invent unsupported statements')
        # A new point occupies the lower portion of the slide, only when free.
        text_bottom=max((s.top+s.height for s in slide.shapes if s.has_text_frame and s.text.strip()),default=Inches(1.5))
        y=max(Inches(1.45),text_bottom+Inches(.12))
        if y+Inches(.60)>pres.slide_height-Inches(.45):
            # Reflow onto a continuation slide instead of refusing a legitimate
            # addition. Keep enforceable institutional slide limits intact.
            maximum=int(max_slides) if strict and max_slides else None
            if maximum is not None and len(pres.slides)>=maximum:
                raise ValueError(f'Strict slide limit {maximum} reached; choose another slide, replace content, or obtain approval for more slides')
            slide=_insert_continuation_after(pres,n-1,txt)
            n+=1
            message=f'Added readable continuation slide {n}; review source attribution and notes'
        else:
            box=slide.shapes.add_textbox(Inches(.75),y,pres.slide_width-Inches(1.50),Inches(.60))
            box.text_frame.word_wrap=True
            box.text_frame.text='• '+txt
            # Respect the actual selected background, including dark themes.
            _,ink=_continuation_colors(slide,pres)
            for para in box.text_frame.paragraphs:
                for run in para.runs:
                    run.font.size=Pt(19)
                    run.font.color.rgb=ink
            _add_note(slide,'One point added')
            message=f'Added point to slide {n}; verify its source manually'
    elif action=='Add image to selected slide':
        p=_path(image_file)
        if not p.is_file():raise ValueError('Upload an image before adding it')
        with Image.open(p) as im:iw,ih=im.size
        maxw,maxh=pres.slide_width//3,pres.slide_height//2
        scale=min(maxw/iw,maxh/ih)
        slide.shapes.add_picture(str(p),int(pres.slide_width-maxw-Inches(.5)),Inches(1.40),width=int(iw*scale),height=int(ih*scale))
        message=f'Image added to slide {n}; visually check for text overlap'
    elif action=='Full-slide presenter photo on cover':
        if n!=1:raise ValueError('Full-slide presenter-photo layout applies to slide 1 only')
        message=_cover_full_bleed(pres,image_file)
    elif action=='Add source table as new slide':
        maximum=int(max_slides) if strict and max_slides else None
        message=_add_source_table(pres,evidence_path,table_id,maximum)
    else:raise ValueError('Choose a supported review action')
    review=old.parent/'reviewed_versions';review.mkdir(parents=True,exist_ok=True)
    tag=uuid.uuid4().hex[:8]
    newpptx=review/f'Raymuz_Reviewed_{tag}.pptx'
    pres.save(newpptx)
    newpdf=_convert_to_pdf(newpptx,review)
    try: import pymupdf
    except ImportError: import fitz as pymupdf
    with pymupdf.open(newpdf) as d:
        if len(d)!=len(pres.slides):raise RuntimeError('Slide/PDF page parity failed after edit')
    images=pdf_previews(newpdf,review/f'previews_{tag}')
    original_evidence=_path(evidence_path)
    bundle=review/f'Raymuz_Reviewed_Download_All_{tag}.zip'
    with zipfile.ZipFile(bundle,'w',zipfile.ZIP_DEFLATED) as z:
        z.write(newpptx,'presentation.pptx');z.write(newpdf,'presentation.pdf')
        if original_evidence.is_file():z.write(original_evidence,'complete_source_evidence.zip')
        z.writestr('REVIEW_NOTES.txt',f'Edited slide: {n}\nAction: {action}\n{message}\nHuman review required before academic submission.\n')
    with zipfile.ZipFile(bundle) as z:
        if z.testzip() is not None:raise RuntimeError('Review ZIP integrity failure')
    return str(newpptx),str(newpdf),str(bundle),render_preview_html(images),_embed_preview(images[min(n-1,len(images)-1)]),f'{message}. Review the updated preview and download only when satisfied. Speaker notes may require revision.'
