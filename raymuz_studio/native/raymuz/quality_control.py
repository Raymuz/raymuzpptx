"""Raymuz v0.3.8 conservative source-evidence and presentation-quality controls.

Nothing here decides that an unlabelled PDF image is a genuine research figure.
Unverified images stay in the original inventory and a review-only manifest;
all source data stays accessible for a human decision.
"""
from __future__ import annotations
from copy import deepcopy
from pathlib import Path
import json, re

FIG_CAPTION = re.compile(r'(?i)^\s*(?:fig(?:ure)?\.?\s*\d+[a-z]?\b|fig\s+\d+[a-z]?\b)')
REVIEW_TAGS = ('PAGE_REVIEW_',)

def classify_exhibits(doc: dict, workspace, profile=None):
    """Return render candidate inventory and complete independent audit.

    Manuscript inventory remains immutable; only approved figure objects appear
    in the presentation copy. Suppression is NEVER asserted as source deletion.
    """
    profile=profile or {}
    if not profile.get('academic_quality_mode'):
        return doc, {'enabled': False, 'total_figures':len(doc.get('figures',[])),
                     'included_figure_ids':[f['id'] for f in doc.get('figures',[])],
                     'requires_review':False}
    work=Path(workspace);work.mkdir(parents=True,exist_ok=True)
    approved=set(profile.get('approved_figure_ids') or [])
    records=[];present=[]
    for figure in doc.get('figures',[]):
        fid=str(figure.get('id',''))
        caption=str(figure.get('source_caption') or figure.get('caption') or '').strip()
        is_preview=bool(figure.get('page_preview_only')) or fid.startswith(REVIEW_TAGS)
        if is_preview:
            status='QA_PAGE_PREVIEW_ONLY';include=False
            reason='Complete PDF page screenshot is review evidence, not an individual research figure'
        elif fid in approved:
            status='USER_APPROVED_SOURCE_FIGURE';include=True
            reason='Explicitly approved user source figure ID'
        elif FIG_CAPTION.search(caption) and figure.get('page'):
            status='SOURCE_CAPTION_LINKED_CANDIDATE';include=True
            reason='PDF figure caption linked to image position; final human review still needed'
        else:
            status='UNVERIFIED_RASTER_REVIEW';include=False
            reason='No reliable figure-to-caption link; possible logo, publication icon, or unrelated image'
        records.append({'id':fid,'classification':status,'included_in_slides':include,
            'source_page':figure.get('page'),'source_caption':caption or None,
            'source_path':figure.get('path'),'source_sha256':figure.get('source_sha256'),
            'review_required':bool(figure.get('review_required',True)),
            'reason':reason})
        if include:present.append(figure)
    result=deepcopy(doc);result['figures']=deepcopy(present)
    # PDF text extraction includes printable table cells in the page text. Do not
    # turn those flattened copies into awkward prose bullets as well as tables.
    # The full text and all table cells remain unchanged in the source inventory.
    dedup=[]
    cleaned=[]
    for section in result.get('sections',[]):
        sec=deepcopy(section);lines=[]
        for ln in str(sec.get('text','')).splitlines():
            content=' '.join(ln.split())
            remove=False
            for tb in doc.get('tables',[]):
                if sec.get('page') and tb.get('page') and sec['page']>tb['page']:
                    continue
                caption=' '.join(str(tb.get('caption') or '').split())
                if caption and content.casefold()==caption.casefold():
                    remove=True;break
                for row in tb.get('rows',[]):
                    values=[str(x).strip() for x in row if str(x).strip()]
                    if len(values)<2 or not content.casefold().startswith(values[0].casefold()):
                        continue
                    pattern=r'\s+'.join(re.escape(v).replace(r'\ ',r'\s+') for v in values)
                    if re.fullmatch(pattern,content,flags=re.IGNORECASE):
                        remove=True;break
                if remove:break
            if remove:
                dedup.append({'section':sec.get('heading'),'page':sec.get('page'),
                              'reason':'DUPLICATED_EXTRACTED_TABLE_TEXT','source_line':ln})
            else: lines.append(ln)
        sec['text']='\n'.join(lines)
        if sec['text'].strip():cleaned.append(sec)
    result['sections']=cleaned
    audit={'version':'RAYMUZ_V038_SOURCE_FIGURE_REVIEW','enabled':True,
        'duplicate_table_lines_excluded_from_slide_planning':dedup,
        'total_figures':len(records),'included_figure_ids':[x['id'] for x in records if x['included_in_slides']],
        'qa_only_figure_ids':[x['id'] for x in records if x['classification']=='QA_PAGE_PREVIEW_ONLY'],
        'unverified_figure_ids':[x['id'] for x in records if x['classification']=='UNVERIFIED_RASTER_REVIEW'],
        'records':records,'requires_review':any(x['classification']!='USER_APPROVED_SOURCE_FIGURE' for x in records),
        'source_inventory_preserved':True}
    (work/'SOURCE_FIGURE_REVIEW_MANIFEST.json').write_text(json.dumps(audit,indent=2,ensure_ascii=False),encoding='utf8')
    return result,audit


def bibliography_review(doc, citation_manifest=None):
    """Document what the manuscript and numeric citation parser can actually prove."""
    from .citations import source_bibliography
    records=source_bibliography(doc)
    manifest=citation_manifest or {}
    source_count=len(records)
    format_issues=list(manifest.get('issues',[]))
    unknown=sum(not bool((r.get('metadata') or {}).get('type')) for r in records)
    linked=int(manifest.get('external_citations_linked',0) or 0)
    holds=[]
    if unknown:holds.append('UNSTRUCTURED_IEEE_BIBLIOGRAPHY_REQUIRES_HUMAN_FORMAT_VERIFICATION')
    if source_count==0:holds.append('NO_SOURCE_BIBLIOGRAPHY_DETECTED')
    if source_count and linked < source_count:
        holds.append('BIBLIOGRAPHY_TO_CLAIM_LINKS_INCOMPLETE_OR_UNVERIFIED')
    if format_issues:holds.append('CITATION_MANIFEST_ISSUES')
    return {'source_entries_detected':source_count,'unstructured_entries':unknown,
       'explicit_claim_links':linked,'citation_manifest_issues':format_issues,
       'holds':holds,'independently_ieee_compliant':not bool(holds)}


def source_glyph_review_pages(pdf_path, character_audit, out_dir):
    """Render original-PDF crops for ambiguous Unicode controls, without guessing glyphs."""
    out=Path(out_dir);out.mkdir(parents=True,exist_ok=True)
    report=[]
    if not character_audit or not Path(pdf_path).is_file() or Path(pdf_path).suffix.lower()!='.pdf':return report
    import pymupdf
    doc=pymupdf.open(str(pdf_path))
    for table_id, entries in character_audit.items():
        # Source extraction keeps a page index in the original table inventory;
        # callers can supply the page lookup with the table record.
        for entry in entries:
            page_num=entry.get('source_page')
            if not page_num or not (1<=int(page_num)<=len(doc)):
                report.append({'table_id':table_id,'status':'PAGE_UNKNOWN_REQUIRES_HUMAN_REVIEW',
                  'source_row':entry.get('source_row')});continue
            page=doc[int(page_num)-1]
            label=str(entry.get('source_value') or entry.get('display_value') or '').strip().split(' ')[0]
            matches=page.search_for(label) if len(label)>=3 else []
            box=matches[0] if matches else page.rect
            rect=pymupdf.Rect(max(0,box.x0-75),max(0,box.y0-48),
                               min(page.rect.width,box.x1+300),min(page.rect.height,box.y1+60))
            png=out/f'{table_id}_source_row_{entry.get("source_row",0):02}.png'
            page.get_pixmap(matrix=pymupdf.Matrix(2,2),clip=rect,alpha=False).save(str(png))
            report.append({'table_id':table_id,'source_row':entry.get('source_row'),
                           'source_page':page_num,'original_pdf_crop':str(png),
                           'status':'VISUAL_REVIEW_PENDING'})
    doc.close()
    return report


def build_quality_report(original_doc, presentation_doc, plan, render, exhibit_review):
    bib=bibliography_review(original_doc,render.get('citation_manifest'))
    notes=render.get('speaker_note_audit') or plan.get('speaker_note_audit') or {}
    holds=[]
    # Successfully quarantined non-source images or page-previews are ordinary
    # protective actions, not failures of the final presentation. Audit them.
    advisories=[]
    if exhibit_review.get('unverified_figure_ids'):
        advisories.append('Unverified raster images retained for independent source-figure review')
    if exhibit_review.get('qa_only_figure_ids'):
        advisories.append('Whole-page PDF screenshots preserved for QA and excluded from slides')
    if render.get('source_character_review_required'):holds.append('AMBIGUOUS_SOURCE_GLYPHS_REQUIRE_ORIGINAL_PDF_REVIEW')
    holds+=bib['holds']
    if notes.get('short_for_timing'):
        # Per-slide allocation shortfalls are pacing signals, not evidence that
        # the whole presentation is short. A sufficiently supported total note
        # duration must not trigger a false quality HOLD or force filler text.
        spoken=notes.get('estimated_total_content_spoken_minutes')
        target=notes.get('target_content_speaking_minutes')
        try:
            total_ok=(spoken is not None and target is not None and
                      float(target)>0 and float(spoken)>=float(target)*0.90)
        except (TypeError,ValueError):
            total_ok=False
        if total_ok:
            advisories.append('Individual presentation slides may need pacing adjustment; overall evidence-grounded narration is not short for configured duration')
        else:
            holds.append('READ_ALOUD_NARRATION_SHORT_FOR_REQUESTED_DURATION')
    try:
        total=float(notes.get('estimated_total_content_spoken_minutes') or 0)
        target=float(notes.get('target_content_speaking_minutes') or 0)
        if target>0 and total>target*1.10:
            advisories.append('Narration may exceed configured speaking duration; review pacing and consider selective shortening, not invented filler')
    except (TypeError,ValueError):
        pass
    advisory=list(plan.get('planning_warnings',[]))+advisories
    if plan.get('academic_evidence_selection_audit'):
        excluded=sum(len(row['excluded']) for row in plan['academic_evidence_selection_audit'])
        advisory.append(f'{excluded} source candidates left out of slides by relevance ranking; source inventory unchanged')
    return {'version':'0.3.10','source_tables':len(original_doc.get('tables',[])),
           'nonblocking_design_advisories':advisory,
       'academic_evidence_selection_audit':plan.get('academic_evidence_selection_audit',[]),
       'human_visual_and_academic_review_required':True,
       'source_figures_total':len(original_doc.get('figures',[])),
       'slides_with_selected_figures':len(presentation_doc.get('figures',[])),
       'figure_review':exhibit_review,'bibliography_review':bib,
       'narration_review':{'slides_short_for_timing':notes.get('short_for_timing',[]),
                           'method':notes.get('method'),'source_grounded':True},
       'academic_quality_holds':list(dict.fromkeys(holds)),
       'source_inventory_preserved':True,'source_and_slide_citation_review_required':True,
       'ready_to_submit':False}
