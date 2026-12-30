"""Raymuz G8.12.33: final-artifact, source-stage-aware presentation quality assurance.
Non-generative: never authors missing scientific conclusions or sources.
"""
from __future__ import annotations
import re, json, math
from pathlib import Path
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_COLOR_TYPE
from pptx.enum.shapes import MSO_SHAPE_TYPE

_WORD = re.compile(r"\b[\w'-]+\b", re.UNICODE)

def source_stage(docx):
    from docx import Document
    doc=Document(str(docx))
    head=' '.join(p.text for p in doc.paragraphs[:45]).lower()
    headings=[p.text.strip() for p in doc.paragraphs if 'heading' in p.style.name.lower() and p.text.strip()]
    if 'dissertation prospectus' in head or 'research proposal' in head or 'thesis proposal' in head:
        stage='proposal'
    elif 'dissertation' in head or 'thesis' in head:
        stage='completed_study_or_unspecified'
    else: stage='unclassified'
    return {'stage':stage,'source_headings':headings}

def _title(sl):
    if sl.shapes.title and sl.shapes.title.has_text_frame and sl.shapes.title.text.strip():
        return sl.shapes.title.text.strip()
    for sh in sl.shapes:
        if sh.has_text_frame and sh.text.strip():return sh.text.strip()
    return ''

def _color_tuple(color):
    try:
        if color.type==MSO_COLOR_TYPE.RGB and color.rgb is not None:
            return tuple(int(color.rgb[i:i+2],16) for i in (0,2,4)) if isinstance(color.rgb,str) else tuple(color.rgb)
    except Exception:pass
    return None

def _luminance(rgb):
    def v(c):
        x=c/255
        return x/12.92 if x<=.04045 else ((x+.055)/1.055)**2.4
    return .2126*v(rgb[0])+.7152*v(rgb[1])+.0722*v(rgb[2])

def contrast(a,b):
    l1,l2=sorted((_luminance(a),_luminance(b)),reverse=True)
    return round((l1+.05)/(l2+.05),2)

def _background(sl):
    try:return _color_tuple(sl.background.fill.fore_color)
    except Exception:return None

def _shape_fill(sh):
    try:
        if sh.fill.type is not None:return _color_tuple(sh.fill.fore_color)
    except Exception:pass
    return None

def _title_background(sl, title_shape):
    base=_background(sl)
    if title_shape is None:return base
    # Find the foremost solid background geometrically behind the title,
    # never assume the slide background is exposed through a header banner.
    cx=title_shape.left+title_shape.width//2
    cy=title_shape.top+title_shape.height//2
    shapes=list(sl.shapes)
    title_index=next((i for i, sh in enumerate(shapes) if sh._element is title_shape._element),len(shapes))
    for sh in reversed(shapes[:title_index]):
        if sh.left<=cx<=sh.left+sh.width and sh.top<=cy<=sh.top+sh.height:
            f=_shape_fill(sh)
            if f is not None:return f
    return base

def _find_title_shape(sl):
    if sl.shapes.title and sl.shapes.title.has_text_frame and sl.shapes.title.text.strip():
        return sl.shapes.title
    return next((sh for sh in sl.shapes if sh.has_text_frame and sh.text.strip()),None)

def _notes(sl):
    try:return sl.notes_slide.notes_text_frame.text if sl.has_notes_slide else ''
    except Exception:return ''

def audit(pptx, pdf=None, source_docx=None, *, requested_stage=None):
    import fitz
    prs=Presentation(str(pptx))
    stage=source_stage(source_docx) if source_docx else {'stage':'unclassified','source_headings':[]}
    if requested_stage:stage['stage']=requested_stage
    issues=[];slides=[]
    def issue(code,severity,slide=None,**meta):issues.append({'code':code,'severity':severity,'slide':slide,**meta})
    W,H=prs.slide_width,prs.slide_height
    titles=[]
    for i,sl in enumerate(prs.slides,1):
        title=_title(sl);titles.append(title)
        notes=_notes(sl);words=len(_WORD.findall(notes))
        table_count=sum(bool(sh.has_table) for sh in sl.shapes)
        images=sum(sh.shape_type==MSO_SHAPE_TYPE.PICTURE for sh in sl.shapes)
        text_shapes=[sh for sh in sl.shapes if sh.has_text_frame and sh.text.strip()]
        if i>1 and not title:issue('SLIDE_WITHOUT_TITLE','warning',i)
        if not notes.strip():issue('SPEAKER_NOTES_MISSING','warning',i)
        elif words<20 and i not in (1,len(prs.slides)):
            issue('SPEAKER_NOTES_TOO_SHORT','warning',i,words=words)
        for sh in sl.shapes:
            if sh.left < -91440 or sh.top < -91440 or sh.left+sh.width > W+91440 or sh.top+sh.height>H+91440:
                # Some full-bleed background shapes intentionally extend beyond trim.
                if sh.has_text_frame or sh.has_table or sh.shape_type==MSO_SHAPE_TYPE.PICTURE:
                    issue('CONTENT_SHAPE_OUTSIDE_SLIDE','fail',i,shape=sh.name)
        for sh in text_shapes:
            if len(sh.text)>500 and not re.search(r'referenc|bibliograph',title,re.I):
                issue('DENSE_BODY_TEXT_REVIEW','warning',i,characters=len(sh.text),shape=sh.name)
        ts=_find_title_shape(sl)
        if ts is not None:
            bg=_title_background(sl,ts)
            for p in ts.text_frame.paragraphs:
                for r in p.runs:
                    fg=_color_tuple(r.font.color)
                    if fg and bg and contrast(fg,bg)<3.0:
                        issue('TITLE_COLOR_CONTRAST_FAIL','fail',i,ratio=contrast(fg,bg),foreground=fg,background=bg)
                        break
        slides.append({'number':i,'title':title,'notes_words':words,'editable_tables':table_count,'pictures':images,'text_shapes':len(text_shapes)})
    norm=lambda x:re.sub(r'[^a-z0-9]+',' ',x.lower()).strip()
    name=[norm(t) for t in titles]
    def has_title(regex):return any(re.search(regex,x) for x in name)
    # Sections are *stage-aware*, not blind templates that invent findings.
    if stage['stage']=='proposal':
        if not has_title(r'\b(research (question|problem)|problem statement)'):
            issue('PROPOSAL_RESEARCH_PROBLEM_OR_QUESTIONS_MISSING','warning')
        if not has_title(r'\b(methodology|methods|research design)\b'):
            issue('PROPOSAL_METHODOLOGY_MISSING','warning')
        if not has_title(r'\b(proposed|anticipated|expected|contribution|significance|implications|conclusion)\b'):
            issue('PROPOSAL_SIGNIFICANCE_OR_CLOSING_MISSING','warning')
    elif stage['stage']=='completed_study_or_unspecified':
        for code,rx in [('RESULTS_SECTION_MISSING',r'\b(results|findings)\b'),
                        ('DISCUSSION_SECTION_MISSING',r'\bdiscussion\b'),
                        ('CONCLUSION_SECTION_MISSING',r'\bconclusion\b')]:
            if not has_title(rx):issue(code,'warning')
    # Always review claims of a completed study when source is explicitly proposal-stage.
    if stage['stage']=='proposal' and has_title(r'\b(results|findings)\b'):
        issue('PROPOSAL_LABELLED_AS_COMPLETED_RESULTS','warning')
    if has_title(r'\bconclusion\b'):
        ci=next(i for i,t in enumerate(name,1) if re.search(r'\bconclusion\b',t))
        if ci<len(prs.slides)*.55:
            issue('CONCLUSION_BEFORE_MAJORITY_OF_DECK','warning',ci)
    if not has_title(r'\breferences?\b'):
        issue('REFERENCE_SLIDES_MISSING','warning')
    pdf_pages=None
    if pdf is not None:
        with fitz.open(str(pdf)) as doc:
            pdf_pages=len(doc)
            if pdf_pages!=len(prs.slides):issue('PPTX_PDF_PAGE_COUNT_MISMATCH','fail',pptx=len(prs.slides),pdf=pdf_pages)
            for n,page in enumerate(doc,1):
                rect=page.rect
                for block in page.get_text('dict')['blocks']:
                    if 'lines' not in block:continue
                    for line in block['lines']:
                        for span in line['spans']:
                            if not span['text'].strip():continue
                            x0,y0,x1,y1=span['bbox']
                            if x1<0 or y1<0 or x0>rect.width or y0>rect.height:
                                issue('PDF_TEXT_OUTSIDE_PAGE','fail',n,text=span['text'][:65]);break
    result={'schema':'RAYMUZ_G8_12_33_FINAL_OUTPUT_QUALITY_V1','source_stage':stage,
            'slides_count':len(prs.slides),'pdf_pages':pdf_pages,'slides':slides,
            'issues':issues,'fail_count':sum(x['severity']=='fail' for x in issues),
            'warning_count':sum(x['severity']=='warning' for x in issues)}
    result['decision']='QUALITY_STRUCTURAL_FAIL' if result['fail_count'] else ('QUALITY_REVIEW_REQUIRED' if issues else 'QUALITY_AUTOMATED_PASS')
    return result

def write_report(pptx, pdf=None, source_docx=None, path=None):
    report=audit(pptx,pdf,source_docx)
    if path is None:path=Path(pptx).with_suffix('.final_quality.json')
    Path(path).write_text(json.dumps(report,indent=2,default=str),encoding='utf-8')
    return report


def repair_safe_title_contrast(prs):
    """Targeted visual repair only when explicit RGB title color is unreadable
    against a confidently identified solid surface behind it. No text is changed.
    """
    changed=[]
    for i,sl in enumerate(prs.slides,1):
        sh=_find_title_shape(sl)
        if sh is None:continue
        bg=_title_background(sl,sh)
        if bg is None:continue
        for paragraph in sh.text_frame.paragraphs:
            for run in paragraph.runs:
                fg=_color_tuple(run.font.color)
                if fg is None or contrast(fg,bg)>=3.0:continue
                candidate=max(((255,255,255),(0,0,0)),key=lambda c:contrast(c,bg))
                if contrast(candidate,bg)<4.5:continue
                run.font.color.rgb=RGBColor(*candidate)
                changed.append({'slide':i,'old_rgb':fg,'new_rgb':candidate,'background_rgb':bg})
    return {'safe_title_contrast_corrections':changed,'count':len(changed)}
