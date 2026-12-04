"""Raymuz Office-style design system. Programmatic originals, not copied Microsoft assets.
All shapes and text remain editable. This module never invokes a generative model.
"""
from __future__ import annotations
from copy import deepcopy
from .table_pagination import paginate_table, paginate_expected_cells, TablePaginationConflict
from .source_text import display_safe_cell, table_character_audit
from .table_visual_quality import (semantic_table_role, semantic_panel_heading,
    adaptive_column_widths, complete_source_caption, caption_layout, grounded_table3_highlights,
    semantic_continuation_display)
from pathlib import Path
import json, math, re

# Invented typographic/palette presets using broadly available Office fonts.
# These are *Raymuz-authored* styles, not Microsoft's proprietary theme files.
THEMES = {
 'academic-classic':dict(name='Academic Classic',font='Cambria',body_font='Calibri',background='FFFFFF',ink='1F3046',primary='203F66',accent='3A6995',muted='68798A',panel='F3F6FA',header='bottom-rule',density='normal'),
 'university-formal':dict(name='University Formal',font='Aptos Display',body_font='Aptos',background='FFFFFF',ink='172D47',primary='153860',accent='8D6B31',muted='5F6B78',panel='F6F4F0',header='top-rule',density='normal'),
 'minimal-white':dict(name='Minimal White',font='Aptos',body_font='Aptos',background='FFFFFF',ink='22272E',primary='22272E',accent='657786',muted='66737D',panel='F6F7F8',header='none',density='airy'),
 'modern-research':dict(name='Modern Research',font='Aptos Display',body_font='Aptos',background='F8FAFC',ink='19304A',primary='1766A2',accent='2A9D8F',muted='526E83',panel='EDF3F9',header='top-rule',density='normal'),
 'doctoral-defense':dict(name='Doctoral Defense',font='Cambria',body_font='Aptos',background='FFFFFF',ink='17233B',primary='253858',accent='5A6F92',muted='5D6879',panel='F1F3F7',header='side-rule',density='normal'),
 'technical-project':dict(name='Technical Project',font='Aptos Display',body_font='Consolas',background='FAFCFF',ink='14243B',primary='1D4772',accent='0F8178',muted='52697C',panel='EAF1F8',header='top-rule',density='compact'),
 'clinical-scientific':dict(name='Clinical / Scientific',font='Arial',body_font='Arial',background='FFFFFF',ink='193438',primary='15696F',accent='26878B',muted='577879',panel='EFF7F5',header='bottom-rule',density='normal'),
 'dark-auditorium':dict(name='Dark Auditorium',font='Aptos Display',body_font='Aptos',background='132138',ink='F6F8FC',primary='D6E9FF',accent='63B9E8',muted='B1C4D9',panel='1E3451',header='top-rule',density='airy'),
 'conference-paper':dict(name='Conference Paper',font='Arial',body_font='Arial',background='FFFFFF',ink='1B2936',primary='263D53',accent='C07132',muted='6E7983',panel='F4F4F3',header='top-rule',density='compact'),
 'office-neutral':dict(name='Office Neutral',font='Aptos',body_font='Aptos',background='FFFFFF',ink='27364A',primary='365F91',accent='4E83BD',muted='61718A',panel='F2F6FB',header='bottom-rule',density='normal')
}
# Original Raymuz-authored composition systems, not Microsoft's proprietary designs.
COMPOSITIONS = {
    'academic-classic':'traditional', 'university-formal':'institutional',
    'minimal-white':'minimal', 'modern-research':'research-card',
    'doctoral-defense':'sidebar', 'technical-project':'technical',
    'clinical-scientific':'clinical', 'dark-auditorium':'auditorium',
    'conference-paper':'conference', 'office-neutral':'office-grid',
}
for _id, _composition in COMPOSITIONS.items():
    THEMES[_id]['composition'] = _composition

LAYOUTS = ['cover','section','bullets','two-column','quote','table','figure','diagram','references','closing']

def save_catalog(path):
    target=Path(path);target.parent.mkdir(parents=True,exist_ok=True)
    target.write_text(json.dumps({'version':'raymuz-office-2','notice':'Independent Raymuz Office-style themes; no proprietary Microsoft assets','themes':THEMES,'layouts':LAYOUTS},indent=2),encoding='utf8')
    return target

def resolve_theme(name='academic-classic', overrides=None):
    if name not in THEMES:raise KeyError('Unknown Raymuz theme: '+str(name))
    theme=deepcopy(THEMES[name]);overrides=overrides or {}
    for k in ('font','body_font','primary','accent','background','ink','muted','panel'):
        if overrides.get(k):theme[k]=str(overrides[k]).lstrip('#')
    if overrides.get('composition') in set(COMPOSITIONS.values()): theme['composition']=overrides['composition']
    for k in ('background','ink','primary','accent','muted','panel'):
        if not re.fullmatch(r'[0-9A-Fa-f]{6}',theme[k]):raise ValueError('Invalid color '+k)
    return theme

# Runtime font compatibility is handled without installing or distributing font files.
# Caladea/Carlito are metrically compatible substitutes for Cambria/Calibri;
# they also avoid unstable fallback in some headless LibreOffice PDF converters.
# Named school font requirements are never silently certified as satisfied.
_FONT_SUBSTITUTES = {
    'Aptos': ('Carlito', 'Liberation Sans', 'DejaVu Sans'),
    'Aptos Display': ('Carlito', 'Liberation Sans', 'DejaVu Sans'),
    'Calibri': ('Carlito', 'Liberation Sans', 'DejaVu Sans'),
    'Cambria': ('Caladea', 'Liberation Serif', 'DejaVu Serif'),
    'Arial': ('Liberation Sans', 'Arimo', 'DejaVu Sans'),
    'Consolas': ('Liberation Mono', 'Cousine', 'DejaVu Sans Mono'),
}

def _installed_font_families():
    """Return installed font names for Linux/Colab. None means leave unchanged."""
    import subprocess, shutil
    if not shutil.which('fc-list'):
        return None
    try:
        p = subprocess.run(['fc-list', '--format', '%{family}\n'],
                           capture_output=True, text=True, timeout=15, check=True)
    except (OSError, subprocess.SubprocessError):
        return None
    found = set()
    for ln in p.stdout.splitlines():
        found.update(x.strip().casefold() for x in ln.split(',') if x.strip())
    return found

def resolve_export_fonts(theme, profile=None):
    """Use installed fonts for deterministic PDF rendering; record every change.

    If a school/organization explicitly specifies fonts, preserve the names
    in strict mode; report when they are absent instead of assuming compliance.
    """
    theme = deepcopy(theme)
    profile = profile or {}
    installed = _installed_font_families()
    notices = []
    if installed is None:
        return theme, [{'message': 'Font inventory unavailable; PDF typography requires visual review'}]
    rules_override = profile.get('design_overrides') or {}
    school_font_keys = {k for k in ('font','body_font') if k in rules_override}
    for key in ('font','body_font'):
        requested = str(theme.get(key,'')).strip()
        if not requested or requested.casefold() in installed:
            continue
        if key in school_font_keys and profile.get('font_policy','preserve_school') == 'preserve_school':
            notices.append({'field':key, 'requested':requested,
                            'status':'INSTITUTION_FONT_UNAVAILABLE',
                            'message':'School-specified font absent in this runtime; install the authorized font before PDF certification'})
            continue
        alternatives = _FONT_SUBSTITUTES.get(requested, ('Liberation Sans', 'Carlito', 'DejaVu Sans'))
        replacement = next((v for v in alternatives if v.casefold() in installed),None)
        if replacement:
            theme[key] = replacement
            notices.append({'field':key,'requested':requested,'used':replacement,
                            'status':'COMPATIBLE_FALLBACK',
                            'message':'Automatic Office-style fallback for this rendering environment'})
        else:
            notices.append({'field':key,'requested':requested,'status':'FONT_UNAVAILABLE',
                            'message':'No suitable installed font found'})
    return theme, notices

def _explicit_run_typography(paragraph, name, size, bold, color):
    """Set run-level fonts and zero letter tracking in PowerPoint OOXML.

    Paragraph-level defaults alone are not consistently honored by every
    LibreOffice build. Explicit run properties avoid inherited nonzero tracking.
    """
    from pptx.util import Pt
    for r in paragraph.runs:
        r.font.name = name
        r.font.size = Pt(size)
        r.font.bold = bool(bold)
        r.font.color.rgb = _rgb(color)
        rpr = r._r.get_or_add_rPr()
        rpr.set('spc','0')       # 0 hundredths of a point: normal letter spacing
        rpr.set('kern','1200')   # enable kerning at 12 pt and above

def _rgb(h):
    from pptx.dml.color import RGBColor
    return RGBColor.from_string(h.upper())

def _txt(slide,text,x,y,w,h,theme,size=18,bold=False,color=None,align=None):
    from pptx.util import Inches,Pt
    from pptx.enum.text import MSO_ANCHOR
    shape=slide.shapes.add_textbox(Inches(x),Inches(y),Inches(w),Inches(h))
    tf=shape.text_frame;tf.clear();tf.word_wrap=True;tf.margin_left=Inches(.02);tf.margin_right=Inches(.02)
    p=tf.paragraphs[0];p.text=str(text)
    fontname=theme['font'] if bold else theme['body_font']
    p.font.name=fontname;p.font.size=Pt(size);p.font.bold=bold
    p.font.color.rgb=_rgb(color or theme['ink'])
    _explicit_run_typography(p,fontname,size,bold,color or theme['ink'])
    if align is not None:p.alignment=align
    return shape

def _rect(slide,x,y,w,h,color,stroke=None):
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Inches
    s=slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,Inches(x),Inches(y),Inches(w),Inches(h))
    s.fill.solid();s.fill.fore_color.rgb=_rgb(color)
    if stroke:s.line.color.rgb=_rgb(stroke)
    else:s.line.fill.background()
    return s

def _picture(slide,path,x,y,maxw,maxh):
    from pptx.util import Inches
    from PIL import Image
    im=Image.open(path);iw,ih=im.size
    if iw<=0 or ih<=0:raise ValueError('Invalid image dimensions')
    scale=min(maxw/iw,maxh/ih);w,h=iw*scale,ih*scale
    return slide.shapes.add_picture(str(path),Inches(x+(maxw-w)/2),Inches(y+(maxh-h)/2),width=Inches(w),height=Inches(h))

def _notes(slide,text):
    slide.notes_slide.notes_text_frame.text=str(text or 'Source-grounded presentation notes pending review.')

def _content_bounds(theme,W,H,profile=None):
    """Shared safe content rectangle for every layout and uploaded-master mode."""
    if (profile or {}).get('template_path'):
        return .80,1.52,W-1.60,H-2.43
    comp=theme.get('composition','traditional')
    if comp=='sidebar': return 1.34,1.50,W-2.05,H-2.38
    if comp=='research-card': return .91,1.56,W-1.82,H-2.52
    if comp=='technical': return .94,1.59,W-1.86,H-2.53
    if comp=='clinical': return .89,1.60,W-1.78,H-2.56
    if comp=='conference': return .86,1.51,W-1.72,H-2.41
    if comp=='office-grid': return .88,1.54,W-1.76,H-2.46
    return .83,1.48,W-1.66,H-2.36


def _new(prs,theme,title,num,profile,kind='content'):
    from pptx.util import Inches
    blank=next((l for l in prs.slide_layouts if l.name.lower()=='blank'),prs.slide_layouts[-1])
    s=prs.slides.add_slide(blank);W=prs.slide_width/Inches(1);H=prs.slide_height/Inches(1)
    # A supplied school master is the strongest visual authority. Do not paint
    # a full-page rectangle or graphic bands over its inherited design.
    from_master=bool(profile.get('template_path'))
    comp=theme.get('composition','traditional')
    if not from_master:
        _rect(s,0,0,W,H,theme['background'])
        if comp=='traditional':
            _rect(s,.62,1.18,W-1.24,.035,theme['accent'])
            _rect(s,0,0,W,.10,theme['primary'])
        elif comp=='institutional':
            _rect(s,0,0,W,.20,theme['primary'])
            _rect(s,.62,1.29,W-1.24,.024,theme['accent'])
        elif comp=='minimal':
            _rect(s,.70,1.25,W-1.4,.014,theme['muted'])
        elif comp=='research-card':
            _rect(s,0,0,W,.19,theme['primary'])
            _rect(s,.67,1.38,W-1.34,H-2.16,theme['panel'])
            _rect(s,.67,1.38,.075,H-2.16,theme['accent'])
        elif comp=='sidebar':
            _rect(s,0,0,.26,H,theme['primary'])
            _rect(s,.27,0,.10,H,theme['accent'])
            _rect(s,.61,1.25,W-1.25,.022,theme['muted'])
        elif comp=='technical':
            _rect(s,0,0,W,.17,theme['primary'])
            _rect(s,.71,1.36,W-1.42,.045,theme['accent'])
            _rect(s,W-.44,.17,.07,H-.93,theme['accent'])
        elif comp=='clinical':
            _rect(s,0,0,W,.095,theme['accent'])
            _rect(s,.73,1.31,W-1.46,.055,theme['primary'])
        elif comp=='auditorium':
            _rect(s,0,0,W,.14,theme['accent'])
            _rect(s,.73,1.35,W-1.46,.035,theme['accent'])
        elif comp=='conference':
            _rect(s,0,0,W,.10,theme['primary'])
            _rect(s,.71,1.26,2.45,.07,theme['accent'])
        elif comp=='office-grid':
            _rect(s,0,0,W,.13,theme['primary'])
            _rect(s,.68,1.28,W-1.36,.018,theme['accent'])
            _rect(s,.68,1.34,.025,H-2.17,theme['accent'])
    if kind!='cover':
        left=1.25 if comp=='sidebar' and not from_master else .70
        width=W-left-1.16 if profile.get('logo_on_every_slide') else W-left-.68
        _txt(s,title,left,.45,max(1,width),.64,theme,size=29 if W>11 else 25,bold=True,color=theme['primary'])
        logo=profile.get('logo_path')
        if profile.get('logo_on_every_slide') and logo and Path(logo).is_file():
            _picture(s,logo,W-.99,.41,.47,.47)
        institution=str(profile.get('institution') or '')
        _txt(s,institution,.77 if comp!='sidebar' else 1.28,H-.43,W-1.90,.22,theme,size=10,color=theme['muted'])
        _txt(s,str(num),W-.71,H-.43,.35,.22,theme,size=10,color=theme['muted'])
    return s,W,H


def _measured_bullet_line_count(text, font_name, font_size, width_inches):
    """Conservatively estimate wrapped PowerPoint lines without modifying text.

    The estimate is used ONLY for deciding whether compact top-aligned rows fit.
    When it does not fit, the renderer retains its previous equal-row layout.
    Fonts are resolved through the installed font catalog when possible; no
    package installation or external service is required.
    """
    import subprocess
    try:
        from PIL import ImageFont
        match=subprocess.run(['fc-match','-f','%{file}',str(font_name)],
                             capture_output=True,text=True,timeout=4,check=True)
        path=match.stdout.strip()
        if not path or not Path(path).is_file():raise FileNotFoundError(font_name)
        # 4 image pixels per point, so both font and box use the same scale.
        face=ImageFont.truetype(path, max(12,int(round(font_size*4))))
        measure=lambda value: face.getlength(value)
    except (ImportError,OSError,ValueError,subprocess.SubprocessError):
        # Conservative fallback: average characters are ~0.60 em.
        measure=lambda value: len(value)*font_size*4*.60
    width=max(12.,width_inches*72*4*.91)   # safety margin for renderer font drift
    count=0
    for paragraph in str(text).split('\n'):
        if not paragraph.strip():
            count+=1
            continue
        words=paragraph.split()
        row=''
        for word in words:
            proposal=(row+' '+word).strip()
            if row and measure(proposal)>width:
                count+=1;row=word
            else:
                row=proposal
        count+=1 if row else 0
    return max(1,count)


def _compact_academic_bullet_rows(lines, theme, size, text_width, available_height):
    """Return top-aligned (offset,height) rows if text fits with natural gaps.

    Do not distribute short groups vertically across the whole canvas.
    Do not truncate, split, or silently reduce any claim to create the spacing.
    """
    font=theme.get('body_font','Calibri')
    heights=[]
    for value in lines:
        n=_measured_bullet_line_count(value,font,size,text_width)
        heights.append(max(.39,n*(size/72.0)*1.25+.13))
    # Spacing is between entire wrapped bullet paragraphs, not between their lines.
    density=theme.get('density','normal')
    gap={'compact':.16,'normal':.21,'airy':.27}.get(density,.21)
    total=sum(heights)+gap*(len(heights)-1)
    if total>available_height-.08:
        gap=.10
        total=sum(heights)+gap*(len(heights)-1)
    if total>available_height-.08:
        return None
    rows=[];cursor=.04
    for row_height in heights:
        rows.append((cursor,row_height));cursor+=row_height+gap
    return rows


def _add_bullets(s,items,theme,x,y,w,h,academic=False):
    """Editable bullets with independent markers and measured text boxes.

    A separate vector circle removes font-dependent symbol/baseline drift. Every
    row shares the same x coordinate; wrapping is inside its own text box.
    """
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Inches,Pt
    from pptx.enum.text import MSO_ANCHOR
    lines=[str(b).strip() for b in items if str(b).strip()]
    if not lines: raise ValueError('Content slide missing bullets')
    if len(lines)>6: raise ValueError('More than 6 bullets; split into additional slides')
    if any(len(b)>(340 if academic else 205) for b in lines):
        raise ValueError('Source claim cannot fit readable slide; editorial layout review required')
    row_height=h/len(lines)
    # Scale for 4:3 and longer text; avoid tiny 10–13 pt body text.
    longest=max(len(t) for t in lines)
    size=22 if w>=8.0 else 19
    if longest>110: size-=2
    if academic and longest>205: size-=2
    if len(lines)>=5: size-=2
    if row_height<.72: size-=2
    size=max(16,size)
    marker_d=.105 if size>=20 else .087
    gap=.30
    marker_x=x+.05
    text_x=x+gap+.04
    text_w=w-(text_x-x)-.08
    if text_w<=1.5: raise ValueError('Insufficient width for bullet text')
    # Academic mode: fit complete wrapped bullets together at the top of their
    # content region. If that cannot fit safely, use the unchanged legacy rows.
    compact_rows=(_compact_academic_bullet_rows(lines,theme,size,text_w,h)
                  if academic else None)
    for i,b in enumerate(lines):
        if compact_rows is not None:
            offset,box_height=compact_rows[i]
            row_y=y+offset
            text_top=row_y+.035
            text_height=max(.35,box_height-.07)
            center_y=text_top+.155+(size/72)/2
        else:
            row_y=y+i*row_height
            text_top=row_y+.09
            text_height=max(.35,row_height-.13)
            center_y=row_y+.155+(size/72)/2
        # Marker center aligned with the first line's optical center.
        circ=s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(marker_x), Inches(center_y-marker_d/2),Inches(marker_d),Inches(marker_d))
        circ.fill.solid();circ.fill.fore_color.rgb=_rgb(theme['accent']);circ.line.fill.background()
        shape=_txt(s,b,text_x,text_top,text_w,text_height,theme,size=size)
        tf=shape.text_frame
        tf.margin_top=Inches(.01);tf.margin_bottom=Inches(.01)
        tf.vertical_anchor=MSO_ANCHOR.TOP
        for par in tf.paragraphs:
            par.space_before=Pt(0);par.space_after=Pt(0)
    return len(lines)

def _add_ieee_reference_entries(slide,entries,theme,x,y,w,h):
    """Readable references; these are source-backed bibliography records."""
    if not entries or len(entries)>3:
        raise ValueError('IEEE reference slides support 1–3 entries per slide')
    each=h/len(entries)
    for i,entry in enumerate(entries):
        if len(str(entry))>480:raise RuntimeError('Bibliography continuation invariant failed')
        size=16 if len(entry)<190 else 14
        _txt(slide,str(entry),x+.08,y+i*each+.05,w-.16,each-.12,theme,size=size)


def _raymuz_paginate_reference_entries(slides, max_chars=360):
    """Expand overlength bibliography entries without changing original text.

    Split only entries that exceed the current 480-character renderer guard.
    Each overlength fragment is given a full slide for legibility.
    The original reference can be reconstructed by concatenating fragments.
    """
    from copy import deepcopy
    def split_exact(value):
        text = str(value)
        if len(text) <= 480:
            return [text]
        chunks=[]
        start=0
        while start < len(text):
            end=min(start+max_chars,len(text))
            if end < len(text):
                # Choose a word boundary without discarding the original space.
                boundary=max(text.rfind(' ',start+1,end),text.rfind('\n',start+1,end))
                if boundary > start+int(max_chars*.55):
                    end=boundary+1
            chunks.append(text[start:end])
            start=end
        assert ''.join(chunks)==text, 'Bibliography source fidelity failure'
        assert all(len(chunk)<=480 for chunk in chunks)
        return chunks
    expanded=[]
    audit=[]
    for source_index, slide in enumerate(slides):
        if slide.get('layout')!='references':
            expanded.append(slide)
            continue
        entries=[str(x) for x in slide.get('reference_entries',[])]
        if not entries:
            expanded.append(slide)
            continue
        groups=[]
        pending=[]
        for entry_index,entry in enumerate(entries):
            parts=split_exact(entry)
            if len(parts)==1:
                pending.append(parts[0])
                if len(pending)==3:
                    groups.append(pending);pending=[]
            else:
                if pending:groups.append(pending);pending=[]
                for part in parts:
                    groups.append([part])
                audit.append({'source_slide_index':source_index,
                              'entry_index':entry_index,
                              'original_length':len(entry),
                              'fragment_lengths':[len(x) for x in parts],
                              'source_text_preserved':''.join(parts)==entry})
        if pending:groups.append(pending)
        for group_number,group in enumerate(groups,1):
            copy=deepcopy(slide)
            copy['reference_entries']=group
            if len(groups)>1:
                base=str(slide.get('title') or 'References')
                suffix=f' (part {group_number}/{len(groups)})'
                copy['title']=base[:120-len(suffix)]+suffix
            expanded.append(copy)
    return expanded,audit

def render_office_deck(plan,doc,outfile,profile=None,theme_id='academic-classic',overrides=None):
    """Deterministic editor-friendly PPTX renderer; strict cap/accounting."""
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.enum.text import PP_ALIGN
    from pathlib import Path
    profile=profile or {};theme, font_notices=resolve_export_fonts(resolve_theme(theme_id,overrides),profile)
    templ=profile.get('template_path')
    if templ:
        if Path(templ).suffix.lower()!='.pptx':raise ValueError('Convert .potx to a blank .pptx master with PowerPoint; imported template must be .pptx')
        prs=Presentation(str(templ))
        if len(prs.slides):raise ValueError('Use an empty template/master .pptx; existing slides are not overwritten')
    else:
        prs=Presentation();prs.slide_width=Inches(10.0 if profile.get('aspect_ratio')=='4:3' else 13.333);prs.slide_height=Inches(7.5)
    if templ and profile.get('aspect_ratio') and abs(prs.slide_width / prs.slide_height-(4/3 if profile['aspect_ratio']=='4:3' else 16/9))>0.02:
        raise ValueError('Uploaded template aspect ratio conflicts with selected slide ratio')
    W=prs.slide_width/Inches(1);H=prs.slide_height/Inches(1)
    max_slides=int(profile.get('max_slides',40)); minutes=int(profile.get('minutes',15))
    if max_slides<1 or minutes<1:raise ValueError('Invalid slide/time limit')
    original_slides = list(plan.get('slides', []))
    tables = {x['id']: x for x in doc.get('tables', [])}
    # Source-grounded data highlight slide is optional and never replaces the
    # original exact-cell appendix. Only install if the source supports it.
    table_summary_audit = {'requested':bool(profile.get('source_table_highlights',False)),
                           'added':False,'source_table':None,'facts':[]}
    if table_summary_audit['requested']:
        for _table in doc.get('tables', []):
            _facts=grounded_table3_highlights(_table)
            if _facts and any('summary statistic' in str(_table.get(k,'')).casefold()
                              for k in ('source_caption','caption')):
                _summary={'title':'Student engagement — source table highlights',
                          'layout':'table-highlights', '_highlight_facts':_facts,
                          'citations':[{'section':'Source table', 'page':_table.get('page')}],
                          'bullets':[f"{f['label']}: {f['value']} ({f['detail']})" for f in _facts],
                          'estimated_minutes':1.0}
                _at=next((i+1 for i,v in enumerate(original_slides)
                          if str(v.get('title','')).lower().startswith('results')),len(original_slides))
                original_slides.insert(_at,_summary)
                table_summary_audit.update(added=True,source_table=_table['id'],facts=_facts)
                break
    figure_map = {x['id']: x for x in doc.get('figures', [])}
    bx0, by0, bw0, bh0 = _content_bounds(theme, W, H, profile)
    table_parts = {}
    table_audit = {}
    table_source_character_audit = {}
    for table_id, exhibit in tables.items():
        parts = paginate_table(exhibit.get('rows', []), bw0)
        table_parts[table_id] = parts
        table_audit[table_id] = paginate_expected_cells(exhibit.get('rows', []), parts)
        flagged = table_character_audit(exhibit.get('rows', []))
        if flagged:
            table_source_character_audit[table_id] = flagged
    slides = []
    for item in original_slides:
        id_ = item.get('exhibit_id')
        if id_ and id_ not in tables and id_ not in figure_map:
            raise ValueError('Unknown exhibit ID: ' + str(id_))
        if id_ in table_parts:
            for part in table_parts[id_]:
                copy = deepcopy(item)
                copy['_table_segment'] = part
                if part.total_pages > 1:
                    copy['title'] = str(item.get('title', 'Table')) + f' (part {part.page}/{part.total_pages})'
                slides.append(copy)
        else:
            slides.append(item)
    slides,raymuz_bibliography_continuation_audit = _raymuz_paginate_reference_entries(slides)
    if any(len(str(s.get('title','')))>120 for s in slides):
        raise ValueError('Slide title too long for safe layout')
    exhibits=[]; emitted=set()
    if profile.get('include_all_exhibits', True):
        linked_ids = {s.get('exhibit_id') for s in original_slides}
        for t in doc.get('tables', []):
            if t['id'] not in linked_ids:
                for part in table_parts[t['id']]:
                    exhibits.append(('table', t, part))
        for f in doc.get('figures', []):
            if f['id'] not in linked_ids:
                exhibits.append(('figure', f, None))
    title_count=1
    slide_count=title_count+len(slides)+len(exhibits)
    counted=title_count+len(slides)+(0 if profile.get('appendix_exempt_from_limit',False) else len(exhibits))
    if counted>max_slides and profile.get('slide_limit_policy','hard')!='advisory':
        raise ValueError(f'Slide cap conflict: need {counted} counted slides; allowed {max_slides}. Source table cells may not be omitted.')
    table_render_records=[]
    semantic_header_audit=[]
    title=str(profile.get('title') or doc.get('title') or doc.get('source_name') or 'Academic Presentation')
    s,_,_=_new(prs,theme,title,1,profile,'cover')
    _txt(s,title,.9,1.62,W-1.85,1.9,theme,size=36 if W>11 else 31,bold=True,color=theme['primary'])
    _txt(s,str(profile.get('institution') or 'Institution not specified'),.8,3.8,W-1.6,.6,theme,size=23)
    meta='  |  '.join(str(profile.get(k,'')) for k in ('author','department','program','kind','degree') if profile.get(k))
    if meta:_txt(s,meta,.8,4.55,W-1.6,.8,theme,size=15,color=theme['muted'])
    if profile.get('supervisor'):_txt(s,'Supervisor: '+str(profile['supervisor']),.8,5.35,W-2.8,.45,theme,size=13,color=theme['muted'])
    logo=profile.get('logo_path')
    if logo and Path(logo).is_file():_picture(s,logo,W-2.4,H-2.0,1.65,1.2)
    from .speaker_notes import cover_narrative, narrate_slide, exhibit_narrative, note_audit
    _notes(s,cover_narrative(profile,doc))
    for i,item in enumerate(slides,2):
        layout=item.get('layout','bullets')
        s,_,_=_new(prs,theme,item.get('title','Untitled'),i,profile)
        bx,by,bw,bh=_content_bounds(theme,W,H,profile)
        id_=item.get('exhibit_id')
        if id_ in tables:
            part=item['_table_segment']
            cp=complete_source_caption('table',tables[id_],plan,profile)
            table_box,cpbox=_exhibit_layout(bx,by,bw,bh,H,cp,profile)
            display_rows,semantic_audit=(semantic_continuation_display(tables[id_].get('rows',[]),part)
                if profile.get('academic_quality_mode') else (part.rows,None))
            _write_table(s,display_rows,theme,W,H,box=table_box,
                         adaptive=bool(profile.get('academic_quality_mode')))
            table_render_records.append((len(prs.slides),id_,part,display_rows))
            if semantic_audit:semantic_header_audit.append({'table_id':id_,**semantic_audit})
            emitted.add(id_)
            if cp:_draw_complete_caption(s,cp,theme,bx,bw,cpbox)
        elif id_ in figure_map:
            f=figure_map[id_]
            cp=complete_source_caption('figure',f,plan,profile)
            exhibit_box,cpbox=_exhibit_layout(bx,by,bw,bh,H,cp,profile)
            _picture(s,f['path'],*exhibit_box);emitted.add(id_)
            if cp:_draw_complete_caption(s,cp,theme,bx,bw,cpbox)
        elif layout=='table-highlights':
            _draw_source_highlights(s,item['_highlight_facts'],theme,bx,by,bw,bh)
        elif layout=='references':
            _add_ieee_reference_entries(s,item.get('reference_entries',[]),theme,bx,by,bw,bh)
        elif layout=='diagram' and item.get('diagram'):
            from .diagrams import draw_diagram
            draw_diagram(s,item['diagram'],theme,box=(bx,by,bw,bh))
        elif layout=='two-column' and len(item.get('bullets',[]))>=2:
            bullets=item['bullets'];mid=(len(bullets)+1)//2
            _add_bullets(s,bullets[:mid],theme,bx,by,(bw-.34)/2,bh,academic=bool(profile.get('academic_quality_mode')))
            _add_bullets(s,bullets[mid:],theme,bx+(bw+.34)/2,by,(bw-.34)/2,bh,academic=bool(profile.get('academic_quality_mode')))
        else:
            bullet_items=item.get('bullets',[])
            # In quality mode do not distribute one sentence over a huge empty
            # region; content remains editable and is never artificially padded.
            if profile.get('academic_quality_mode'):
                bh=min(bh,max(1.30,0.80+0.92*len(bullet_items)))
            _add_bullets(s,bullet_items,theme,bx,by,bw,bh,academic=bool(profile.get('academic_quality_mode')))
        provenance=' · '.join(f"{c.get('section','')}{(' p.'+str(c['page'])) if c.get('page') else ''}" for c in item.get('citations',[])[:3])
        if provenance and layout!='references' and id_ not in tables and id_ not in figure_map:
            markers=' '.join(item.get('ieee_citation_markers',[]))
            footer=('Source: '+provenance[:155]+(' · '+markers if markers else ''))
            _txt(s,footer,.8,H-.87,W-1.6,.23,theme,size=10,color=theme['muted'])
        if id_ in tables:
            part=item['_table_segment']
            _notes(s,narrate_slide(item,doc,max_words=min(420,max(100,int(float(item.get('estimated_minutes') or 1.5)*145))))
                     + ' ' + exhibit_narrative(tables[id_],display_rows))
        else:
            _notes(s,narrate_slide(item,doc,max_words=min(420,max(100,int(float(item.get('estimated_minutes') or 1.5)*145)))))
    for ty,ex,part in exhibits:
        page_suffix=f' (part {part.page}/{part.total_pages})' if ty=='table' and part.total_pages>1 else ''
        if profile.get('academic_quality_mode'):
            from .citations import source_exhibit_public_label
            public_title='Appendix — '+source_exhibit_public_label(ty,ex)+page_suffix
        else:
            public_title='Appendix — '+ex['id']+page_suffix
        s,_,_=_new(prs,theme,public_title,len(prs.slides)+1,profile)
        bx,by,bw,bh=_content_bounds(theme,W,H,profile)
        from .citations import source_exhibit_caption
        cap=source_exhibit_caption(ty,ex,plan,profile)
        cap=complete_source_caption(ty,ex,plan,profile)
        exhibit_box,cpbox=_exhibit_layout(bx,by,bw,bh,H,cap,profile)
        if ty=='table':
            display_rows,semantic_audit=(semantic_continuation_display(ex.get('rows',[]),part)
                if profile.get('academic_quality_mode') else (part.rows,None))
            _write_table(s,display_rows,theme,W,H,box=exhibit_box,
                         adaptive=bool(profile.get('academic_quality_mode')))
            table_render_records.append((len(prs.slides),ex['id'],part,display_rows))
            if semantic_audit:semantic_header_audit.append({'table_id':ex['id'],**semantic_audit})
        else:_picture(s,ex['path'],*exhibit_box)
        if cap:_draw_complete_caption(s,cap,theme,bx,bw,cpbox)
        if ty=='table':
            spoken = exhibit_narrative(ex,display_rows)
            if part.total_pages>1:
                spoken += f' This is portion {part.page} of {part.total_pages} of the original table.'
            _notes(s,spoken)
        else:
            _notes(s,exhibit_narrative(ex))
        emitted.add(ex['id'])
    target=Path(outfile);target.parent.mkdir(parents=True,exist_ok=True);prs.save(str(target))
    check=Presentation(str(target))
    if len(check.slides)!=slide_count:raise RuntimeError('PPTX did not reopen with expected number of slides')
    if not all(s.has_notes_slide for s in check.slides):raise RuntimeError('Missing speaker notes')
    expected={x['id'] for x in doc.get('tables',[])+doc.get('figures',[])} if profile.get('include_all_exhibits',True) else set()
    if expected-emitted:raise RuntimeError('Missing source exhibits: '+str(sorted(expected-emitted)))
    # Reopen the real PowerPoint and compare every emitted table cell with its
    # original source position. Visual review is separate, but no data may vanish.
    actual_source_cell_coverage=set()
    for page, table_id, part, display_rows in table_render_records:
        candidates = [shape.table for shape in check.slides[page-1].shapes if shape.has_table]
        if len(candidates) != 1:
            raise RuntimeError(f'Expected one native table on slide {page} for {table_id}')
        actual = tuple(tuple(candidates[0].cell(i,j).text
                    for j in range(len(part.source_columns)))
                    for i in range(len(part.source_rows)))
        expected_display = tuple(tuple(display_safe_cell(value) for value in row) for row in display_rows)
        if actual != expected_display:
            raise RuntimeError(f'PPTX table cells changed on slide {page} for {table_id}')
        for rpos,source_ri in enumerate(part.source_rows):
            for cpos,source_ci in enumerate(part.source_columns):
                original_cell=display_safe_cell(part.rows[rpos][cpos])
                if actual[rpos][cpos]==original_cell:
                    actual_source_cell_coverage.add((table_id,source_ri,source_ci,original_cell))
    for tid, parts in table_parts.items():
        if tid in emitted:
            recorded = [part for _, table_id, part, _ in table_render_records if table_id==tid]
            if {p.page for p in recorded} != {p.page for p in parts}:
                raise RuntimeError(f'Source table {tid} is missing continuation pages')
            canonical={(tid,ri,ci,display_safe_cell(str(value)))
                for ri,row in enumerate(tables[tid].get('rows',[]))
                for ci,value in enumerate(row)}
            missing=canonical-actual_source_cell_coverage
            if missing:
                raise RuntimeError(f'{tid}: {len(missing)} canonical source cells missing from editable PPTX')

    narrative_audit=note_audit([{**x,'speaker_notes':narrate_slide(x,doc,max_words=min(420,max(100,int(float(x.get('estimated_minutes') or 1.5)*145))))} for x in slides],profile)
    result=dict(citation_manifest=plan.get('citation_manifest',{'style':profile.get('citation_style','source-as-is')}),
                figure_table_source_citations={'tables':bool(profile.get('cite_tables')),'figures':bool(profile.get('cite_figures'))},
                table_pagination_audit=table_audit,
                table_continuation_slides=sum(max(0,len(parts)-1) for tid,parts in table_parts.items() if tid in emitted),
                table_cell_roundtrip_verified=True,
                table_cell_roundtrip_mode=('semantic_repeated_header_display_with_canonical_coverage' if semantic_header_audit else
                                           'display_safe_mapped' if table_source_character_audit else 'exact'),
                table_source_character_audit=table_source_character_audit,
                semantic_header_display_audit=semantic_header_audit,
                canonical_source_cells_verified=True,
                source_table_highlights_audit=table_summary_audit,
                adaptive_table_layout=bool(profile.get('academic_quality_mode')),
                source_character_review_required=bool(table_source_character_audit),
                quality_holds=(['SOURCE_UNPRINTABLE_CONTROL_CHARACTER_REQUIRES_REVIEW'] if table_source_character_audit else []),
                speaker_note_audit=narrative_audit,pptx_path=str(target),design_source=profile.get('design_source','user_or_default'),theme_id=theme_id,aspect_ratio=profile.get('aspect_ratio','16:9'),actual_slides=len(check.slides),exhibits_included=sorted(emitted),source_exhibits_missing=sorted(expected-emitted),speaker_notes_present=True,renderer='deterministic-python-pptx',reopened=True,institutional_verified=bool(profile.get('approved_institution_rules',False)) and not font_notices,ready_to_submit=False,visual_preflight_pending=True,font_resolution=font_notices,actual_fonts={'title':theme['font'],'body':theme['body_font']})
    (target.parent/(target.stem+'_report.json')).write_text(json.dumps(result,indent=2),encoding='utf8')
    return result

def _exhibit_layout(bx,by,bw,bh,H,caption,profile):
    """Reserve true wrapped-caption space rather than placing text over table."""
    if not caption:
        return (bx,by,bw,bh),None
    if not profile.get('academic_quality_mode'):
        return (bx,by,bw,max(.6,bh-.44)),dict(y=H-1.03,height=.29,size=10)
    cap=caption_layout(caption,bw,H)
    available=max(1.0,cap['y']-by-.20)
    return (bx,by,bw,min(bh,available)),cap


def _draw_complete_caption(slide,caption,theme,x,w,layout):
    from pptx.enum.text import MSO_AUTO_SIZE
    shape=_txt(slide,caption,x,layout['y'],w,layout['height'],theme,
               size=layout['size'],color=theme['muted'])
    shape.text_frame.word_wrap=True
    # Office may shrink a long caption to fit, but must not crop it in source.
    shape.text_frame.auto_size=MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    return shape


def _draw_source_highlights(slide,facts,theme,x,y,w,h):
    """Four native, editable source-derived metric panels; no image or invented KPI."""
    if not facts:return
    margin=.20;cols=2;rows=(len(facts)+1)//2
    cw=(w-margin)/2;rh=min(1.78,(h-.20)/max(1,rows))
    for idx,fact in enumerate(facts):
        cx=x+(idx%2)*(cw+margin)
        cy=y+(idx//2)*rh
        _rect(slide,cx,cy,cw,rh-.12,theme['panel'])
        _rect(slide,cx,cy,.055,rh-.12,theme['accent'])
        _txt(slide,fact['label'],cx+.20,cy+.18,cw-.35,.40,theme,size=17,bold=True)
        _txt(slide,fact['value'],cx+.20,cy+.63,cw-.34,.52,theme,size=28,
             bold=True,color=theme['primary'])
        _txt(slide,fact['detail'],cx+.20,cy+1.23,cw-.34,.28,theme,size=12,
             color=theme['muted'])


def _write_table(slide,rows,theme,W,H,box=None,adaptive=False):
    from pptx.util import Inches,Pt
    from pptx.enum.text import MSO_ANCHOR,PP_ALIGN
    rows=rows or []
    if not rows:raise ValueError('Empty source table')
    cols=max(len(r) for r in rows)
    if cols>8 or len(rows)>9:raise ValueError('Source table exceeds single-slide width or height: split or review manually')
    bx,by,bw,bh=box or (.7,1.42,W-1.4,H-2.2)
    panel=semantic_table_role(rows) if adaptive else 'other'
    if adaptive and semantic_panel_heading(panel):
        label=semantic_panel_heading(panel)
        _txt(slide,label,bx+.06,by,bw-.12,.30,theme,size=13,bold=True,color=theme['primary'])
        by+=.35;bh=max(1.0,bh-.35)
    table_height=min(bh,max(1.2,len(rows)*.57))
    tbl=slide.shapes.add_table(len(rows),cols,Inches(bx),Inches(by),Inches(bw),Inches(table_height)).table
    if adaptive:
        widths=adaptive_column_widths(rows,bw)
        for j,width in enumerate(widths):tbl.columns[j].width=Inches(width)
    mask_empty_category_cols=(adaptive and cols>3 and
        [str(x) for x in rows[0][:3]]==['Variable','N','Percentage'] and
        all(not any(str(r[j]).strip() for r in rows) for j in range(3,cols)))
    for ri,row in enumerate(rows):
        section_header=adaptive and ri>0 and len(row)>=3 and str(row[0]).strip().casefold()=='variable' \
            and str(row[2]).strip().casefold() in {'perc.','percent','percentage','%'}
        for ci in range(cols):
            c=tbl.cell(ri,ci)
            c.text=display_safe_cell(row[ci] if ci<len(row) else '')
            c.fill.solid()
            tone=theme['primary'] if ri==0 else (theme['accent'] if section_header else
                (theme['panel'] if (ri%2==0 or not adaptive) else theme['background']))
            if mask_empty_category_cols and ci>=3:
                # These are genuine blank source cells, retained in the PPTX
                # but not presented as meaningful extra statistical columns.
                tone=theme['background']
            c.fill.fore_color.rgb=_rgb(tone)
            if adaptive:
                c.margin_left=Inches(.08);c.margin_right=Inches(.055)
                c.margin_top=Inches(.035);c.margin_bottom=Inches(.02)
                c.vertical_anchor=MSO_ANCHOR.MIDDLE
            for para in c.text_frame.paragraphs:
                size=(10.5 if cols>=6 else 12.5) if adaptive else (11 if cols>=6 else 13)
                color=theme['background'] if ri==0 or section_header else theme['ink']
                para.font.name=theme['body_font'];para.font.size=Pt(size)
                para.font.bold=(ri==0 or section_header or (adaptive and ci==0))
                para.font.color.rgb=_rgb(color)
                if adaptive and ci>0 and ri>0 and not section_header:
                    para.alignment=PP_ALIGN.RIGHT
                _explicit_run_typography(para,theme['body_font'],size,
                                         (ri==0 or section_header or (adaptive and ci==0)),color)
    return tbl
