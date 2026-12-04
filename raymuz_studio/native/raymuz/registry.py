"""Preserved original Relevance tool IDs with safe local adapter dispatch.
An ID in this registry is NOT evidence that the remote tool has been imported or deployed.
"""
from __future__ import annotations
import json
from pathlib import Path

ORIGINAL_TOOLS = [
('c0d9ad1d-0ef1-4a09-bc83-2d17c8053326','Slide Writer','academic_slide_writer','local_equivalent'),
('9b3653f6-752b-4abc-90f9-5332c161e3bd','PPTX Generator - Stateless Slide Converter - Raymuz','render_office_pptx','local_equivalent'),
('6433d930-778f-479f-93ad-9cac6fed645e','Keynote PPTX TOOL','keynote_compatibility','external_unverified'),
('0b6b7392-40bb-4fe8-9436-a04c21848163','PROFESSIONAL SLIDE RENDERING & COMPLIANCE AGENT','office_theme_and_preflight','local_equivalent'),
('46654241-4b7d-490a-b7ab-8a12c7bdd0ca','Extract and Format Tables for pptx Generation','extract_exhibits','local_equivalent'),
('e5521b73-f947-4e58-a9bb-f062faabb89f','Get tool runs','get_run_history','local_equivalent'),
('3cb2d3fb-171e-4ae5-b027-d5f0a4aeaec0','Prepare Academic Slides from Document v2','prepare_plan','local_equivalent'),
('890ec5de-4328-444b-8811-83498cc5bf43','Normalize text for PPTX generation','normalize_manuscript','local_equivalent'),
('28317bcd-ebcf-4354-93e4-b48427784983','Generate Slide Diagrams','render_educational_diagram','local_equivalent'),
('46dd436b-ed05-41c5-acc7-b40acb8b2129','validation, enrichment','validate_academic_and_pptx','local_equivalent'),
(None,'Convert File to Markdown','markdown_export','local_equivalent'),
(None,'Convert a file to text','plain_text_export','local_equivalent'),
]
LEGACY_TOOLS = [
('Convert_PDF_to_text','plain_text_export','local_equivalent'),
('Extract_Tables_from_Documents','extract_exhibits','local_equivalent'),
('Parse_Document__Reducto','vendor_document_parser','external_unverified'),
('Manuscript_Extract_Normalize','normalize_manuscript','local_equivalent'),
('LLM Content Transformer','academic_slide_writer','local_equivalent'),
('Generate_Academic_Diagrams_and_Charts','render_educational_diagram','local_equivalent'),
('Generate_Slides_Image','external_image_generation','disabled_for_non_ai_design'),
('Runware_-_Prompt_Enhance','external_image_generation','disabled_for_non_ai_design'),
('Consolidate_Slide_Images_and_Inject_URLs','source_images_only','partial_local_equivalent'),
('Validate_and_Normalize_Slides_for_PPTX_Generation','validate_academic_and_pptx','local_equivalent'),
('Google_Slides_-_Create_Presentation','google_slides_export','external_unverified'),
('Convert_JSON-like_text_into_JSON','safe_json_parser','local_equivalent'),
('Format_Academic_References_and_Citations','citation_integrity','partial_local_equivalent'),
('Check_Document_Plagiarism','plagiarism_scan','external_unverified'),
('Microsoft/Canva integration options','template_import','partial_local_equivalent'),
]

def make_registry():
    recs=[{'id':i,'name':n,'responsibility':r,'status':s,'remote_definition_imported':False} for i,n,r,s in ORIGINAL_TOOLS]
    recs +=[{'id':None,'name':n,'responsibility':r,'status':s,'remote_definition_imported':False,'historical_unverified':True} for n,r,s in LEGACY_TOOLS]
    return {'registry_version':'raymuz-2.0','original_agent':'Raymuz - Academic Presentation Creator',
            'warning':'The registry preserves user-provided names/IDs; it DOES NOT contain original Relevance tool source/configuration.',
            'tools':recs}

def save_registry(path):
    p=Path(path);p.parent.mkdir(parents=True,exist_ok=True);p.write_text(json.dumps(make_registry(),indent=2),encoding='utf8');return p

def require_local(name):
    r=[r for r in make_registry()['tools'] if r['name']==name]
    if not r:raise KeyError('Unknown tool')
    if r[0]['status'] not in ('local_equivalent','partial_local_equivalent'):
        raise RuntimeError('External Relevance/third-party tool not connected: '+name)
    return r[0]['responsibility']
