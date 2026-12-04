"""Standalone, additive Raymuz MarkFlow bridge. Never patches the existing generator."""
from __future__ import annotations
import argparse, hashlib, json, os
from pathlib import Path
from .markflow import extract_to_markflow, load_markflow
from .bibliography_bridge import recover_pdf_bibliography, bibliography_audit
from .ieee_verified_display import apply_verified_ieee_displays
from .verified_table_glyphs import apply_verified_table_glyphs

def run(manifest,output,profile_overrides=None):
    """Plan from pre-extracted source inventory; append source-preserved equation slides."""
    from raymuz.requirements import apply_school_rules
    from raymuz.hierarchical import process_full_manuscript
    from raymuz.planning import plan_for_request
    from raymuz.office import (render_office_deck, resolve_theme, _new, _picture,
                               _txt, _notes, _content_bounds)
    from raymuz.quality_control import classify_exhibits, build_quality_report
    from raymuz.orchestrator import check_source_coverage
    from raymuz.core import validate_plan
    from raymuz.exporting import convert_pptx_to_pdf, pdf_capability
    from pptx import Presentation
    manifest=Path(manifest).resolve()
    doc=load_markflow(manifest,include_equations=False)
    output=Path(output);output.mkdir(parents=True,exist_ok=True)
    source_doc=doc  # validated, immutable source inventory
    # Native evidence capture: before any publisher display correction or planning.
    from raymuz.native_evidence_bridge import capture_native_inventory, audit_native_presentation
    native_source_audit=capture_native_inventory(doc,output)
    doc, verified_glyph_audit=apply_verified_table_glyphs(doc)
    (output/'M1_VERIFIED_SOURCE_GLYPH_DISPLAY_AUDIT.json').write_text(
        json.dumps(verified_glyph_audit,indent=2,ensure_ascii=False),encoding='utf-8')
    # The source package remains immutable. Build a reference-aware in-memory
    # document, with the bibliography traced to its original PDF page.
    reference_audit=bibliography_audit(doc)
    bibliography=reference_audit['references']
    if bibliography and not doc.get('references'):
        doc=dict(doc, references=bibliography)
    requested=dict(profile_overrides or {})
    # Academic references should appear when a source bibliography is recovered,
    # unless the user explicitly chooses a separate bibliography-only deliverable.
    default_include_references=bool(bibliography or doc.get('references'))
    profile=apply_school_rules({
       'kind':'article','paper_type':'Research Article','institution':'Institution not specified',
       'theme_id':'university-formal','academic_quality_mode':True,'quality_first':True,
       'max_slides':24,'target_slides':24,'slide_limit_policy':'advisory',
       'include_all_exhibits':True,'cite_figures':True,'cite_tables':True,
       'citation_style':'IEEE','minutes':20,
       'include_references':default_include_references,
       'source_table_highlights':True,
       **requested}, {})
    theme_id=profile['theme_id'];theme=resolve_theme(theme_id)
    if os.environ.get('RAYMUZ_M1_PDF_LAYOUT_REFRESH')=='1':
        from raymuz.core import pdf_layout_sections,sha256_file
        from pathlib import Path as _Path
        source=_Path(doc['source_path'])
        if source.suffix.lower()!='.pdf' or sha256_file(source)!=doc['source_sha256']:
            raise RuntimeError('M1_LAYOUT_REFRESH_HOLD_SOURCE_IDENTITY')
        refreshed,layout_audit=pdf_layout_sections(source)
        if not refreshed or not any(row['passages'] for row in refreshed):
            raise RuntimeError('M1_LAYOUT_REFRESH_HOLD_EMPTY_SOURCE')
        # Save separate audit; original pre-extracted table, figure, equation,
        # and bibliography records remain the authoritative asset inventory.
        (output/'M1_PDF_LAYOUT_REFRESH_AUDIT.json').write_text(
            json.dumps(layout_audit,indent=2,ensure_ascii=False),encoding='utf-8')
        doc=dict(doc,sections=refreshed)
    selection_doc,audit=classify_exhibits(doc,output/'quality_review',profile)
    # Preserve existing long-document processing, academic planning, and quality checks.
    _, full_audit=process_full_manuscript(selection_doc,requirements=profile)
    plan=plan_for_request(selection_doc,profile)
    checked=validate_plan(plan,selection_doc)
    coverage=check_source_coverage(plan,selection_doc)
    if not checked['valid_schema_and_grounding'] or coverage['defects']:
        raise RuntimeError('MarkFlow-to-Raymuz source grounding failed: '+str((checked['defects']+coverage['defects'])[:5]))
    # Publisher-backed display correction after original source/plan validation.
    # Never alter manuscript citations, bibliography numbering, or table data.
    plan, ieee_display_audit=apply_verified_ieee_displays(plan,selection_doc)
    pptx=output/'presentation.pptx'
    rendered=render_office_deck(plan,selection_doc,pptx,profile,theme_id=theme_id)
    quality=build_quality_report(source_doc,selection_doc,plan,rendered,audit)
    # Format compliance applies to selected slide references, not all 45
    # original bibliography entries. Preserve the source-inventory warnings as
    # advisory information rather than unrelated release blockers.
    if (ieee_display_audit['status']=='SELECTED_REFERENCES_PUBLISHER_VERIFIED'
        and plan.get('citation_manifest',{}).get('external_citations_linked',0)>0
        and not plan.get('citation_manifest',{}).get('issues')):
        superseded={'UNSTRUCTURED_IEEE_BIBLIOGRAPHY_REQUIRES_HUMAN_FORMAT_VERIFICATION',
                    'BIBLIOGRAPHY_TO_CLAIM_LINKS_INCOMPLETE_OR_UNVERIFIED'}
        current=quality.get('academic_quality_holds',[])
        moved=[x for x in current if x in superseded]
        quality['academic_quality_holds']=[x for x in current if x not in superseded]
        quality.setdefault('nonblocking_design_advisories',[]).extend(
            ['Unused original bibliography entries remain verbatim in the source audit'] if moved else [])
        ieee_display_audit['superseded_legacy_source_inventory_holds']=moved
    # Independently verify that the final editable PowerPoint contains each
    # precise publisher-verified display. Audit does not imply academic approval.
    from pptx import Presentation as _CheckDeck
    _verify=_CheckDeck(str(pptx))
    _slide_text='\n'.join(sh.text for sl in _verify.slides for sh in sl.shapes if sh.has_text_frame)
    for _item in ieee_display_audit['publisher_verified_selected']:
        if _item['new_display'] not in _slide_text:
            raise RuntimeError('Verified IEEE reference not embedded in PPTX: '+str(_item['source_number']))
    ieee_display_audit['pptx_display_roundtrip_verified']=True
    (output/'M1_IEEE_PUBLISHER_DISPLAY_AUDIT.json').write_text(
        json.dumps(ieee_display_audit,indent=2,ensure_ascii=False),encoding='utf-8')
    # Saved independently from the slides: never replace/overwrite the source
    # manuscript bibliography or conceal incomplete citation coverage.
    (output/'SOURCE_BIBLIOGRAPHY_AUDIT.json').write_text(
        json.dumps({k:v for k,v in reference_audit.items() if k!='references'},indent=2,ensure_ascii=False),encoding='utf-8')
    (output/'SOURCE_BIBLIOGRAPHY_EXACT_TEXT.json').write_text(
        json.dumps({'source_sha256':doc['source_sha256'],
                    'verbatim_extracted_entries':bibliography,
                    'unverified_original_metadata':True},indent=2,ensure_ascii=False),encoding='utf-8')
    # Mathematical source visuals are appended as dedicated, prominent slide exhibits.
    # No guessed LaTeX is substituted for the original rendering. No original
    # research figures or tables are silently overwritten.
    prs=Presentation(str(pptx));embedded=[]
    # Do not invent an institution on the title, footer, or any other slide.
    # The source manuscript and institution policy remain unchanged.
    if not profile.get('institution') or str(profile.get('institution')).strip().casefold()=='institution not specified':
        for slide in prs.slides:
            for shape in list(slide.shapes):
                if shape.has_text_frame and shape.text.strip() in {'Institution not specified','Institution not supplied'}:
                    shape._element.getparent().remove(shape._element)
    for e in doc.get('equations',[]):
        path=e.get('visual_path')
        if not path or not Path(path).is_file():continue
        ord_=int(e['id'].split('_')[-1]);slide_no=len(prs.slides)+1
        slide,W,H=_new(prs,theme,f'Equation {ord_}',slide_no,profile)
        bx,by,bw,bh=_content_bounds(theme,W,H,profile)
        # Keep expressions prominent but do not magnify a two-term formula
        # to fill the entire slide. Extended formulas receive more width.
        expr_len=len(str(e.get('original_text') or ''))
        eq_width=min(bw,4.8 if expr_len<35 else 8.0)
        eq_height=min(bh,1.6 if expr_len<35 else 3.2)
        eq_x=bx+(bw-eq_width)/2
        eq_y=by+(bh-eq_height)/2-.20
        picture=_picture(slide,path,eq_x,eq_y,eq_width,eq_height)
        _txt(slide, f'Equation {ord_} — Original manuscript source'+
             (f', p. {e["page"]}' if e.get('page') else ' (Word equation)'),
             .83,H-1.02,W-1.66,.33,theme,size=11,color=theme['muted'])
        _notes(slide,'This slide displays a mathematical expression preserved from the uploaded manuscript. '+
            'The notation should be checked against the source before presentation.')
        # A check on the OOXML-embedded source image catches accidental re-rasterization.
        original_sha=hashlib.sha256(Path(path).read_bytes()).hexdigest()
        embedded.append({'id':e['id'],'slide':slide_no,'source_page':e.get('page'),
            'source_image_sha256':original_sha,'original_text':e.get('original_text'),
            'original_omml_path':e.get('original_omml_path'),
            'formula_visual_review_required':True})
    prs.save(str(pptx))
    from raymuz.figure_narration_v42 import integrate_verified_figures
    v42_figure_audit=integrate_verified_figures(pptx,source_doc,output)
    check=Presentation(str(pptx))
    for row in embedded:
        s=check.slides[row['slide']-1]
        shas=[hashlib.sha256(shape.image.blob).hexdigest()
              for shape in s.shapes if shape.shape_type==13]
        if row['source_image_sha256'] not in shas:
            raise RuntimeError('Equation image changed in PowerPoint: '+row['id'])
    if not all(s.has_notes_slide for s in check.slides):raise RuntimeError('Speaker notes missing')
    pdf=None
    if pdf_capability()['available']:
        conversion=convert_pptx_to_pdf(pptx,output)
        pdf=Path(conversion['pdf_path'])
        if conversion['pdf_pages']!=len(check.slides):raise RuntimeError('PDF/PPTX page mismatch')
    report={'decision':'MARKFLOW_STRUCTURAL_PASS__MATHEMATICS_AND_ACADEMIC_REVIEW_PENDING',
        'source_sha256':doc['source_sha256'],'pptx':str(pptx),'pdf':str(pdf) if pdf else None,
        'bibliography_source_entries_detected':reference_audit['entries_detected'],
        'bibliography_sequence_complete':reference_audit['number_sequence_complete'],
        'bibliography_source_pages':reference_audit['source_pages'],
        'bibliography_audit':str(output/'SOURCE_BIBLIOGRAPHY_AUDIT.json'),
        'bibliography_verbatim_source_file':str(output/'SOURCE_BIBLIOGRAPHY_EXACT_TEXT.json'),
        'ieee_display_audit':str(output/'M1_IEEE_PUBLISHER_DISPLAY_AUDIT.json'),
        'verified_glyph_display_audit':str(output/'M1_VERIFIED_SOURCE_GLYPH_DISPLAY_AUDIT.json'),
        'verified_glyph_display_count':len(verified_glyph_audit['mapping_entries']),
        'verified_glyph_display_status':verified_glyph_audit['status'],
        'publisher_verified_reference_displays':ieee_display_audit['rendered_citation_updates'],
        'ieee_display_status':ieee_display_audit['status'],
        'reference_slides':sum(sl.title.text.startswith('References') if sl.shapes.title else any(sh.has_text_frame and sh.text.strip().startswith('References') for sh in sl.shapes) for sl in check.slides),
        'explicit_citation_links':rendered.get('citation_manifest',{}).get('external_citations_linked',0),
        'slides':len(check.slides),'source_tables':len(doc['tables']),
        'table_cells':sum(sum(len(row) for row in tb['rows']) for tb in doc['tables']),
        'source_figures':len(source_doc['figures']),
        'equations_detected':len(doc['equations']),
        'equation_visuals_embedded_verified':len(embedded),
        'equation_slide_provenance':embedded,
        'source_table_cell_roundtrip':rendered['table_cell_roundtrip_verified'],
        'adaptive_table_layout':rendered.get('adaptive_table_layout',False),
        'source_table_highlights_audit':rendered.get('source_table_highlights_audit',{}),
        'math_visual_verification_required':bool(doc['equations']),
        'incomplete_math_detection_possible':True,
        'academic_quality_holds':quality.get('academic_quality_holds',[])
            +(['SOURCE_BIBLIOGRAPHY_NUMBER_SEQUENCE_INCOMPLETE'] if bibliography and not reference_audit['number_sequence_complete'] else [])
            +(['SOURCE_TABLE_CAPTION_WITHOUT_STRUCTURED_ROWS'] if doc.get('markflow_unextracted_table_captions') else []),
        'ready_to_submit':False,'generated_from_preextracted_inventory':True,
        'original_raymuz_source_modified':False}
    # Audit actual editable PPTX after all final slide mutations, without rewriting it.
    native_result=audit_native_presentation(check,output,native_source_audit)
    report['native_evidence_audit']=str(output/'NATIVE_PRESENTATION_EVIDENCE_AUDIT.json')
    report['native_source_evidence_audit']=str(output/'NATIVE_SOURCE_EVIDENCE_AUDIT.json')
    report['native_evidence_integration_executed']=True
    report['native_academic_holds']=native_result['academic_holds']
    report['v42_figure_narration_audit']=str(output/'V42_FIGURE_NARRATION_AUDIT.json')
    report['v42_figure_narration_integrated']=True
    (output/'MARKFLOW_TO_RAYMUZ_REPORT.json').write_text(json.dumps(report,indent=2,ensure_ascii=False),encoding='utf-8')
    return report

def main():
    p=argparse.ArgumentParser(description='Source-preserving local manuscript extraction to Raymuz')
    p.add_argument('--source',help='Original PDF/DOCX manuscript')
    p.add_argument('--markflow',help='Existing MarkFlow package directory')
    p.add_argument('--output',required=True)
    p.add_argument('--generate',action='store_true',help='Create PowerPoint/PDF from extracted inventory')
    p.add_argument('--profile-json',help='Optional Raymuz presentation preferences JSON')
    a=p.parse_args()
    if bool(a.source)==bool(a.markflow):p.error('Provide either --source or --markflow')
    output=Path(a.output).resolve();output.mkdir(parents=True,exist_ok=True)
    if a.source:
        package=output/'markflow'
        extraction=extract_to_markflow(a.source,package)
        manifest=package/'MARKFLOW_MANIFEST.json'
        print('[MARKFLOW EXTRACTION]',json.dumps(extraction,ensure_ascii=False))
    else:manifest=Path(a.markflow)/'MARKFLOW_MANIFEST.json'
    if a.generate:
        overrides=json.loads(Path(a.profile_json).read_text()) if a.profile_json else None
        report=run(manifest,output/'presentation',profile_overrides=overrides)
        print('[PRESENTATION]',json.dumps(report,ensure_ascii=False))
    else:print('[MANIFEST]',manifest)
    print('[SOURCE MODIFIED] False')

if __name__=='__main__':main()
