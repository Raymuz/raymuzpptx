"""PowerPoint typography/cover and native bullet spacing. Source-preserving post-render step."""
from pathlib import Path
import json


def _font(shape, font_name, pt):
    from pptx.util import Pt
    if not shape.has_text_frame:return
    for p in shape.text_frame.paragraphs:
        if font_name and font_name!='Theme default':
            p.font.name=font_name
        if pt is not None:p.font.size=Pt(float(pt))
        for r in p.runs:
            if font_name and font_name!='Theme default':r.font.name=font_name
            if pt is not None:r.font.size=Pt(float(pt))


def _cover(slide, profile, pres):
    from pptx.util import Inches, Pt
    from pptx.enum.text import PP_ALIGN
    title=str(profile.get('title') or '').strip()
    institution=str(profile.get('institution') or '').strip()
    # Existing objects: title, institution, author/department/program/degree, supervisor.
    text_shapes=[s for s in slide.shapes if s.has_text_frame and s.text.strip()]
    # Institutional identity must appear BEFORE presenter identity. Only positioning changes.
    institution_shape=next((s for s in text_shapes if institution and s.text.strip()==institution),None)
    if institution_shape:
        institution_shape.top=Inches(.72)
        institution_shape.height=Inches(.58)
        institution_shape.left=Inches(.80)
        institution_shape.width=pres.slide_width-Inches(1.60)
        _font(institution_shape,profile.get('heading_font'),23)
    # Original title is generally the first text shape created on cover.
    title_shape=next((s for s in text_shapes if title and s.text.strip()==title),None)
    if title_shape is None:
        title_shape=next((s for s in text_shapes if s is not institution_shape),None)
    if title_shape:
        title_shape.top=Inches(2.04)
        title_shape.height=Inches(1.38)
        _font(title_shape,profile.get('heading_font'),profile.get('heading_size_pt',32))
    # Original author's metadata follows institution and title.
    for s in text_shapes:
        if s is institution_shape or s is title_shape:continue
        if s.text.strip().lower().startswith('supervisor:'):
            s.top=Inches(5.35)
        elif s.top >= Inches(4.0) and s.top < Inches(5.4):
            s.top=Inches(4.47)
            _font(s,profile.get('body_font'),None)
    from pptx.dml.color import RGBColor
    def add_text(text,top,size):
        if not text:return
        box=slide.shapes.add_textbox(Inches(.82),Inches(top),pres.slide_width-Inches(3.25),Inches(.38))
        box.text_frame.word_wrap=True
        p=box.text_frame.paragraphs[0];p.text=text
        p.font.size=Pt(size)
        name=profile.get('body_font')
        if name and name!='Theme default':p.font.name=name
    school_info='  |  '.join(str(profile.get(k) or '').strip() for k in ('department','program') if profile.get(k))
    add_text(school_info,1.35,14)
    add_text(str(profile.get('cover_subtitle') or '').strip(),3.54,16)
    add_text(str(profile.get('cover_date') or '').strip(),5.95,12)
    photo=str(profile.get('cover_photo_path') or '').strip()
    if photo:
        p=Path(photo);assert p.is_file(),f'Missing cover photo: {photo}'
        from PIL import Image
        with Image.open(p) as im:
            width,height=im.size
            if width<100 or height<100:raise ValueError('Cover photo too small for presentation')
        # Portrait is confined to the cover, with transparent surrounding space.
        maxw,maxh=Inches(1.65),Inches(2.10)
        from PIL import Image
        with Image.open(p) as im:
            iw,ih=im.size
        scale=min(maxw/iw,maxh/ih)
        w,h=int(iw*scale),int(ih*scale)
        slide.shapes.add_picture(str(p),pres.slide_width-Inches(2.35),Inches(2.15),width=w,height=h)
    policy=profile.get('cover_number_policy','Start at 1 on cover')
    if policy=='Start at 1 on cover':
        # The renderer already numbers all subsequent slides from 2 onward.
        number=slide.shapes.add_textbox(pres.slide_width-Inches(.70),pres.slide_height-Inches(.47),Inches(.32),Inches(.24))
        par=number.text_frame.paragraphs[0];par.text='1';par.alignment=PP_ALIGN.RIGHT
        par.font.size=Pt(10)
    elif policy not in ('Cover unnumbered (institution/publisher requirement)','Use uploaded template numbering'):
        raise ValueError('Unknown cover numbering policy')
    return {'institution_first':bool(institution_shape),'cover_number_policy':policy,'cover_photo_added':bool(photo)}


def _bullet_pairs(slide):
    from pptx.enum.shapes import MSO_SHAPE_TYPE, MSO_AUTO_SHAPE_TYPE
    shapes=list(slide.shapes)
    pairs=[]
    for idx,mark in enumerate(shapes[:-1]):
        if mark.shape_type!=MSO_SHAPE_TYPE.AUTO_SHAPE:continue
        try:
            if mark.auto_shape_type!=MSO_AUTO_SHAPE_TYPE.OVAL:continue
        except Exception:continue
        if mark.width>mark.height*1.5 or mark.width>152400:continue # <= .1667 in
        nxt=shapes[idx+1]
        if not nxt.has_text_frame or not nxt.text.strip():continue
        if abs(nxt.top-mark.top)>457200:continue
        if abs(nxt.left-mark.left)>914400:continue
        pairs.append((mark,nxt))
    return pairs


def _space_bullets(slide, gap_inches, body_font, body_size):
    from pptx.util import Inches,Pt
    pairs=_bullet_pairs(slide)
    if len(pairs)<2:return 0
    pairs=sorted(pairs,key=lambda x:x[1].top)
    # Avoid moving bibliography and figures; only recognizable native bullet rows.
    gap=int(Inches(float(gap_inches)))
    changed=0
    for marker,shape in pairs:
        _font(shape,body_font,body_size)
        for par in shape.text_frame.paragraphs:
            par.space_before=Pt(0);par.space_after=Pt(0)
    prev_marker,prev_shape=pairs[0]
    for marker,shape in pairs[1:]:
        previous_bottom=prev_shape.top+prev_shape.height
        desired_top=previous_bottom+gap
        if shape.top>desired_top:
            move=shape.top-desired_top
            # Never push a bullet down; only close excessive gaps.
            shape.top-=move
            marker.top-=move
            changed+=1
        prev_marker,prev_shape=marker,shape
    return changed


def finalize_presentation(path,profile):
    from pptx import Presentation
    from pptx.util import Inches
    original=Path(path)
    pres=Presentation(str(original))
    original_count=len(pres.slides)
    assert original_count>=1
    heading_font=profile.get('heading_font','Theme default')
    body_font=profile.get('body_font','Theme default')
    title_size=float(profile.get('heading_size_pt',32))
    body_size=float(profile.get('body_size_pt',22))
    bullet_gap=float(profile.get('bullet_gap_inches',.19))
    assert 22<=title_size<=44 and 16<=body_size<=30
    assert .08<=bullet_gap<=.45
    cover_info=_cover(pres.slides[0],profile,pres)
    # For publisher/institution covers without a visible number, renumber the
    # subsequent physical slides 1, 2, 3 ... rather than starting at 2.
    if profile.get('cover_number_policy')=='Cover unnumbered (institution/publisher requirement)':
        for page,slide in enumerate(list(pres.slides)[1:],start=2):
            for shp in slide.shapes:
                if (shp.has_text_frame and shp.text.strip()==str(page)
                    and shp.left>pres.slide_width-Inches(1.20)
                    and shp.top>pres.slide_height-Inches(.80)):
                    shp.text_frame.paragraphs[0].text=str(page-1)
    changed=0
    for slide in list(pres.slides)[1:]:
        # Header is the prominent text box within the top 1.2 inches.
        candidates=[s for s in slide.shapes if s.has_text_frame and s.text.strip()
                    and s.top<Inches(1.15) and s.height>=Inches(.35)]
        if candidates:
            title=max(candidates,key=lambda s: len(s.text.strip()))
            _font(title,heading_font,title_size)
        changed+=_space_bullets(slide,bullet_gap,body_font,body_size)
    temp=original.with_name(original.stem+'.r6-inprogress.pptx')
    pres.save(str(temp))
    verified=Presentation(str(temp))
    assert len(verified.slides)==original_count
    import os
    os.replace(temp,original)
    return {'version':'R6','slide_count':original_count,'bullet_rows_repositioned':changed,
            'heading_font':heading_font,'body_font':body_font,'heading_size_pt':title_size,
            'body_size_pt':body_size,'bullet_gap_inches':bullet_gap,
            **cover_info,'visual_review_required':True}
