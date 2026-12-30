"""External-independent OOXML structural checks; does NOT replace visual human preflight."""
from __future__ import annotations
from pathlib import Path
import zipfile,json,re

def preflight_pptx(path,max_slides=None,*,source_notes=None):
    from pptx import Presentation
    p=Path(path);problems=[]
    if not p.is_file():raise FileNotFoundError(str(p))
    if not zipfile.is_zipfile(p):raise ValueError('Not an OOXML ZIP PowerPoint')
    with zipfile.ZipFile(p) as z:
        bad=z.testzip()
        if bad:problems.append('Corrupt PPTX part '+bad)
        names=set(z.namelist())
        for needed in ('[Content_Types].xml','ppt/presentation.xml'):
            if needed not in names:problems.append('Missing OOXML part '+needed)
    deck=Presentation(str(p));cnt=len(deck.slides)
    if max_slides and cnt>max_slides:problems.append(f'{cnt} slides exceeds limit {max_slides}')
    if cnt==0:problems.append('Empty deck')
    optional=set()
    if source_notes:
        from .r9_source_notes import verify
        verify(deck,source_notes)
        optional={r['slide'] for r in source_notes['slides'] if r['kind'] in ('cover','structural','figure','equation','table') and r['slide'] in source_notes['intentionally_empty']}
    for i,sl in enumerate(deck.slides,1):
        if not sl.has_notes_slide or (i not in optional and not (sl.notes_slide.notes_text_frame.text or '').strip()):problems.append(f'Slide {i}: speaker notes empty')
        for sh in sl.shapes:
            if sh.left<0 or sh.top<0 or sh.left+sh.width>deck.slide_width+20000 or sh.top+sh.height>deck.slide_height+20000:
                problems.append(f'Slide {i}: shape extends outside slide bounds')
    return {'pptx':str(p),'slide_count':cnt,'ooxml_integrity_pass':not problems,'issues':problems,
            'visual_text_overlap_validated':False,'rasterized_pdf_visual_review_performed':False,
            'ready_to_submit':False}
