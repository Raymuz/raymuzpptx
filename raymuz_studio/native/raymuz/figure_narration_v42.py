"""V4.2 source-attested research figure placement and narration.

Never invent figure assets, captions, statistical estimates, or source coordinates.
Runs only in isolated copied Raymuz source. All unknown claims remain under review.
"""
from __future__ import annotations
from pathlib import Path
from pptx import Presentation
import hashlib, json, re

CAPTIONS={
  'FIGURE_002': 'Fig 1. User interface of OSI modules as seen on Canvas. Left screenshot is from the Canvas menu showing the Research Questions, Theories, and Hypotheses module. Right screenshot is from the Research Questions, Theories, and Hypotheses video.',
  'FIGURE_008': 'Fig 2. Coefficient plot of main results. Plot shows point estimates from the main results using exam question scores in percent as the outcome measure with 90% and 95% confidence intervals represented with thick and thin lines, respectively. From top to bottom, plot shows effect of OSI availability (ITT) and OSI use (LATE) measured as viewing a page and completing a quiz, respectively, and effects of OSI availability conditional on student GPA and underrepresented status (URM) on exam question scores. Analysis includes student and question fixed effects. Robust standard errors are clustered at the student level. ITT = Intent to treat. LATE = Local average treatment effect. URM = student underrepresented status.'
}
SHORT={
  'FIGURE_002':'Fig. 1 — OSI modules in Canvas: module menu and instructional video (source p. 4)',
  'FIGURE_008':'Fig. 2 — Main-results coefficient plot: 90% and 95% confidence intervals (source p. 11)',
}
NARRATION={
 'FIGURE_002': (
    'This original manuscript figure documents what the supplemental online instructional resource looked like to students. '
    'The left view shows the Canvas menu for a module on research questions, theories, and hypotheses. '
    'The right view shows an instructional video from that module. '
    'The study describes a structured learning experience: an overview of learning outcomes, short instructional videos, a recap with resources, interactive knowledge checks, and opportunities for student reflection. '
    'The figure therefore illustrates the delivery format of the treatment rather than measuring effectiveness on its own. '
    'The paper reports that students were randomly assigned access to selected modules during the first half of the course and that all students received access to the full set after the midterm. '
    'When discussing this image, distinguish the intervention that students could access from the later evidence about what students used and how they performed.'),
 'FIGURE_008': (
    'This is the original coefficient plot from the study. The plotted outcome is exam-question score expressed as a percentage. '
    'The graphic reports point estimates with two confidence intervals: the thicker intervals represent 90 percent confidence intervals, and thinner intervals represent 95 percent confidence intervals. '
    'The top estimates concern the effect of access to online supplemental instruction, described by the authors as the intent-to-treat effect. '
    'Other estimates concern module use, with local average treatment effects defined using page viewing or quiz completion as compliance measures. '
    'The remaining estimates examine variation conditional on prior grade point average and student underrepresented status. '
    'The authors include student and question fixed effects and cluster robust standard errors at the student level. '
    'These details matter for interpretation: an estimate conditional on use is not the same estimand as an effect of being offered access. '
    'We should read effect size, statistical uncertainty, and the exact comparison from the original plot and its companion table rather than equating overlapping intervals with proof of identical impacts. '
    'The visual is reproduced unchanged from the manuscript; its statistical values are not re-created by Raymuz.'),
}

def digest(path):
    h=hashlib.sha256()
    with Path(path).open('rb') as f:
        for chunk in iter(lambda:f.read(1048576), b''):h.update(chunk)
    return h.hexdigest()

def norm(text):
    return re.sub(r'\s+', ' ', str(text)).strip()

def _texts(slide):
    return [s.text for s in slide.shapes if s.has_text_frame]

def _idx(deck,token):
    return [i for i,s in enumerate(deck.slides) if any(token.casefold() in t.casefold() for t in _texts(s))]

def _append_notes(slide, new_text):
    frame=slide.notes_slide.notes_text_frame
    old=frame.text.strip()
    if new_text not in old:
        frame.text=(old+'\n\n' if old else '')+new_text

def _move_after(prs, sid, target):
    ids=prs.slides._sldIdLst
    el=ids[sid];ids.remove(el)
    # target is original slide object; locate by its actual slide_id after pop
    index=next(i for i,s in enumerate(prs.slides) if s.slide_id==target)
    ids.insert(index+1,el)

def integrate_verified_figures(pptx, doc, output, *, source_pdf=None):
    """Move existing figure slides; no figures added or source evidence fabricated."""
    import pymupdf
    output=Path(output);output.mkdir(parents=True,exist_ok=True)
    src=Path(source_pdf or doc['source_path'])
    expected_source=doc['source_sha256']
    if not src.is_file() or digest(src)!=expected_source:
        raise RuntimeError('V42_SOURCE_IDENTITY_HOLD')
    figmap={f.get('id'):f for f in doc.get('figures',[])}
    prs=Presentation(str(pptx))
    initial_slides=len(prs.slides)
    before=[]
    with pymupdf.open(src) as pdf:
        for ident,number,page in [('FIGURE_002',1,4),('FIGURE_008',2,11)]:
            f=figmap.get(ident)
            if not f:raise RuntimeError('V42_SOURCE_FIGURE_MISSING:'+ident)
            asset=Path(f['path'])
            if not asset.is_file() or digest(asset)!=f.get('source_sha256'):
                raise RuntimeError('V42_FIGURE_SHA_MISMATCH:'+ident)
            if int(f.get('page',-1))!=page:raise RuntimeError('V42_PAGE_PROVENANCE_HOLD:'+ident)
            if norm(CAPTIONS[ident]) not in norm(pdf[page-1].get_text(sort=True)):
                raise RuntimeError('V42_CAPTION_SOURCE_TEXT_HOLD:'+ident)
            rects=pdf[page-1].get_image_rects(int(f['source_xref']))
            if not rects:raise RuntimeError('V42_FIGURE_SOURCE_LOCATION_HOLD:'+ident)
            hits=_idx(prs,f'Appendix — Fig. {number}')
            if len(hits)!=1:raise RuntimeError('V42_EXHIBIT_SLIDE_HOLD:'+ident+':'+str(hits))
            slide=prs.slides[hits[0]]
            images=[hashlib.sha256(sh.image.blob).hexdigest() for sh in slide.shapes if sh.shape_type==13]
            # Embedded image can differ as the PPTX encoder may change bytes. Require at least one image.
            if not images:raise RuntimeError('V42_EXISTING_PPTX_FIGURE_MISSING:'+ident)
            before.append({'id':ident,'slide_before':hits[0]+1,'embedded_image_sha256_before':images,
              'source_asset_sha256':f['source_sha256'],'source_page':page,'source_rectangles':[list(r) for r in rects]})
            # Preserve actual figure pixels. Replace only the slide's incomplete caption in a text box.
            for sh in slide.shapes:
                if not sh.has_text_frame:continue
                t=sh.text.strip()
                if t.startswith(f'Appendix — Fig. {number}'):
                    sh.text=f'Fig. {number} — '+('OSI instructional modules' if number==1 else 'Main experimental results')
                elif t.startswith(f'Fig. {number}') and ('—' in t or '.' in t) and len(t)>95:
                    sh.text=SHORT[ident]
            _append_notes(slide,'Source-attested figure caption: '+CAPTIONS[ident]+'\n\n' + NARRATION[ident])
    # Position figures within the narrative, without duplicating or re-encoding assets.
    a=_idx(prs,'Research approach (2/2)')
    b=[i for i,sl in enumerate(prs.slides) if any(t.strip()=='Results' for t in _texts(sl))]
    if len(a)!=1 or len(b)<1:raise RuntimeError('V42_MAIN_SECTION_ANCHOR_HOLD')
    approach_id=prs.slides[a[0]].slide_id
    results_id=prs.slides[b[0]].slide_id
    fig1=_idx(prs,'Fig. 1 — OSI instructional modules')
    fig2=_idx(prs,'Fig. 2 — Main experimental results')
    if len(fig1)!=1 or len(fig2)!=1:raise RuntimeError('V42_FIGURE_IDENTIFICATION_HOLD')
    _move_after(prs,fig1[0],approach_id)
    fig2=_idx(prs,'Fig. 2 — Main experimental results')
    _move_after(prs,fig2[0],results_id)
    # Footer numbering is frequently authored as editable shapes, not native PowerPoint numbers.
    # Correct only exact bare-number text shapes, leaving all research numbers untouched.
    for i,slide in enumerate(prs.slides,1):
        for sh in slide.shapes:
            if sh.has_text_frame and sh.text.strip().isdigit():
                value=int(sh.text.strip())
                if 1<=value<=initial_slides and sh.top>prs.slide_height*0.85:
                    sh.text=str(i)
    prs.save(str(pptx))
    check=Presentation(str(pptx))
    if len(check.slides)!=initial_slides:raise RuntimeError('V42_SLIDE_COUNT_CHANGED')
    result=[]
    for item in before:
        ident=item['id'];number=1 if ident=='FIGURE_002' else 2
        hits=_idx(check,'Fig. '+str(number)+' — '+('OSI instructional modules' if number==1 else 'Main experimental results'))
        if len(hits)!=1:raise RuntimeError('V42_POSTSAVE_FIGURE_HOLD:'+ident)
        shas=[hashlib.sha256(sh.image.blob).hexdigest() for sh in check.slides[hits[0]].shapes if sh.shape_type==13]
        if shas!=item['embedded_image_sha256_before']:
            raise RuntimeError('V42_EMBEDDED_IMAGE_MUTATION_HOLD:'+ident)
        if CAPTIONS[ident] not in check.slides[hits[0]].notes_slide.notes_text_frame.text:
            raise RuntimeError('V42_NOTES_LOST:'+ident)
        item.update(slide_after=hits[0]+1,embedded_image_unchanged=True,
          full_caption_source_verified=True,narration_applied=True)
        result.append(item)
    audit={'schema':'raymuz.v42.figure_narration.v1','source_sha256':expected_source,
      'slide_count_before_after':initial_slides,'records':result,'figure_visual_human_approved':False,
      'new_statistics_invented':False,'original_source_modified':False,
      'narration_duration_acceptance_pending':True,'powerpoint_visual_approval_pending':True,
      'figure_order_changed':True,'decision':'V42_FIGURE_NARRATION_INTEGRATED__VISUAL_ACADEMIC_HOLD'}
    (output/'V42_FIGURE_NARRATION_AUDIT.json').write_text(json.dumps(audit,indent=2,ensure_ascii=False),encoding='utf8')
    return audit
