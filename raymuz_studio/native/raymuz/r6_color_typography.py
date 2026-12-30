"""Presentation typography and background contrast. No changes to manuscript data.

The background is an explicit user choice; foreground is derived from WCAG
relative luminance. Preserve all pictures, diagrams, and source evidence.
"""
from __future__ import annotations
import re, subprocess
from pathlib import Path
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE_TYPE
from lxml import etree

FONT_FALLBACK='Liberation Sans'

def rgbhex(s):
    s=str(s or '#10224E').strip()
    if not re.fullmatch(r'#[0-9A-Fa-f]{6}',s):
        raise ValueError('Slide background must be a six-digit #RRGGBB color')
    return tuple(int(s[i:i+2],16) for i in (1,3,5))

def lum(rgb):
    values=[]
    for v in rgb:
        x=v/255.0
        values.append(x/12.92 if x<=0.04045 else ((x+0.055)/1.055)**2.4)
    return .2126*values[0]+.7152*values[1]+.0722*values[2]

def contrast(a,b):
    l1,l2=sorted((lum(a),lum(b)),reverse=True)
    return (l1+.05)/(l2+.05)

def foreground(bg):
    black=(16,24,40)
    white=(250,251,255)
    return black if contrast(bg,black)>=contrast(bg,white) else white

def _installed(name):
    try:
        r=subprocess.run(['fc-match','-f','%{family}',name],capture_output=True,text=True,timeout=4)
        family=r.stdout.strip().split(',')[0].strip().lower()
        return bool(name) and name.lower() in family
    except Exception:
        return False

def resolve_font(requested):
    chosen=str(requested or '').strip()
    if not chosen or chosen in ('Theme default','Aptos','Aptos Display','Calibri','Arial'):
        return FONT_FALLBACK
    return chosen if _installed(chosen) else FONT_FALLBACK

def _color(rgb):
    return RGBColor(*rgb)

def _font_and_spacing(paragraph, name, fg):
    paragraph.font.name=name
    paragraph.font.color.rgb=_color(fg)
    for run in paragraph.runs:
        run.font.name=name
        run.font.color.rgb=_color(fg)
        # Remove explicit character spacing (including inherited edit artifacts).
        for node in run._r.xpath('./a:rPr'):
            if 'spc' in node.attrib:del node.attrib['spc']
    for node in paragraph._p.xpath('./a:pPr/a:defRPr'):
        if 'spc' in node.attrib:del node.attrib['spc']

def finish(path, background='#10224E', body_font='Theme default', heading_font='Theme default'):
    bg=rgbhex(background)
    fg=foreground(bg)
    # These accent shades have at least 4.5:1 contrast on the selected background.
    accent=(251,215,139) if fg[0]>128 else (17,66,125)
    if contrast(bg,accent)<4.5:accent=fg
    prs=Presentation(str(path))
    body=resolve_font(body_font)
    heading=resolve_font(heading_font)
    changed=0;table_cells=0;bg_shapes=0;photos=0
    for ix,slide in enumerate(prs.slides):
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb=_color(bg)
        for shape in slide.shapes:
            if shape.shape_type==MSO_SHAPE_TYPE.PICTURE:
                photos+=1
                continue
            # Cover's original two large navy rectangles obscure slide.background;
            # recolor only their fills, preserving the actual uploaded photo.
            if shape.shape_type==MSO_SHAPE_TYPE.AUTO_SHAPE:
                try:
                    if shape.height>=prs.slide_height*.88 and (shape.width>=prs.slide_width*.90 or (ix==0 and shape.width>=prs.slide_width*.30)):
                        shape.fill.solid();shape.fill.fore_color.rgb=_color(bg)
                        shape.line.fill.background();bg_shapes+=1
                except (AttributeError,ValueError):pass
            if shape.has_table:
                for ri,row in enumerate(shape.table.rows):
                    for cell in row.cells:
                        cell.fill.solid()
                        # Preserve row differentiation, but ensure text colors stay legible.
                        if ri==0:
                            cell_bg=tuple(max(0,min(255,round(.78*x))) for x in bg) if fg[0]>128 else tuple(max(0,min(255,round(.89*x))) for x in bg)
                        else:cell_bg=bg
                        cell.fill.fore_color.rgb=_color(cell_bg)
                        text_fg=foreground(cell_bg)
                        for p in cell.text_frame.paragraphs:
                            _font_and_spacing(p,body,text_fg);changed+=1
                        table_cells+=1
                continue
            if shape.has_text_frame:
                text=(shape.text or '').strip()
                name=heading if (ix==0 or (shape.top<prs.slide_height*.20 and len(text)<170)) else body
                use=accent if text.upper()=='PRESENTER' else fg
                for p in shape.text_frame.paragraphs:
                    _font_and_spacing(p,name,use);changed+=1
    out=Path(path)
    temp=out.with_name(out.stem+'.contrast-inprogress.pptx')
    prs.save(temp)
    verify=Presentation(str(temp))
    assert len(verify.slides)==len(prs.slides)
    temp.replace(out)
    return {'background':background,'foreground':'#%02X%02X%02X'%fg,
            'contrast_ratio':round(contrast(bg,fg),2),
            'body_font':body,'heading_font':heading,'slides':len(prs.slides),
            'paragraphs_restyled':changed,'table_cells':table_cells,
            'cover_background_panels_restyled':bg_shapes,'picture_shapes_preserved':photos,
            'manual_downloads_only':True}
