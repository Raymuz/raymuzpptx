"""Pure, testable presentation-studio service behind Gradio UI."""
from __future__ import annotations
import json, shutil, uuid, zipfile
from pathlib import Path
from .requirements import apply_school_rules, load_school_rules
from .templates import prepare_empty_template
from .office import THEMES
from .orchestrator import orchestrate
from .verification import preflight_pptx
from .exporting import convert_pptx_to_pdf, render_pdf_preview, pdf_capability

ALLOWED_INPUTS={'.pdf','.docx'}

def _asset(path,dest,allowed,max_mb):
    if not path:return ''
    src=Path(path)
    if src.suffix.lower() not in allowed:raise ValueError(f'Invalid {dest} file type: {src.suffix}')
    if not src.is_file() or src.stat().st_size>max_mb*1024*1024:raise ValueError(f'Uploaded file {dest} missing or over {max_mb} MB')
    return src

def build_presentation(input_file,output_root,request,school_rule_file=None,logo_file=None,template_file=None,
                       output_format='Both PPTX and PDF',preview_pages=8):
    """Generate files and an independent report. No external AI inference used here.

    Output may require human source review; programmatic generation cannot certify
    full school compliance or layout pixel perfection without human validation.
    """
    src=_asset(input_file,'manuscript',ALLOWED_INPUTS,100)
    if not src:raise ValueError('Upload a complete PDF or DOCX manuscript first')
    if output_format not in ('PPTX only','PDF only','Both PPTX and PDF'):
        raise ValueError('Choose a supported export format')
    job_dir=Path(output_root)/('job_'+uuid.uuid4().hex[:12])
    upload=job_dir/'inputs';upload.mkdir(parents=True,exist_ok=True)
    manuscript=upload/('manuscript'+src.suffix.lower());shutil.copy2(src,manuscript)
    req=dict(request)
    # Copy optional cover portrait into the job's own immutable input directory.
    if req.get('cover_photo_path'):
        src_photo=_asset(req['cover_photo_path'],'cover photograph',{'.png','.jpg','.jpeg'},10)
        from PIL import Image
        with Image.open(src_photo) as im:
            im.verify()
        photo_dst=upload/('cover_photo'+src_photo.suffix.lower())
        shutil.copy2(src_photo,photo_dst)
        req['cover_photo_path']=str(photo_dst)
    if school_rule_file:
        school=_asset(school_rule_file,'institution guidelines',{'.json','.pdf','.docx','.txt'},15)
        school_dest=upload/('institution_guidelines'+school.suffix.lower());shutil.copy2(school,school_dest)
    else: school_dest=None
    rules,school_meta=load_school_rules(school_dest)
    if logo_file:
        logo=_asset(logo_file,'school logo',{'.png','.jpg','.jpeg'},10)
        logo_dest=upload/('organization_logo'+logo.suffix.lower());shutil.copy2(logo,logo_dest)
        req['logo_path']=str(logo_dest)
    if template_file:
        template=_asset(template_file,'school template',{'.pptx','.potx'},40)
        template_dest=upload/('university_template'+template.suffix.lower());shutil.copy2(template,template_dest)
        req['template_path']=prepare_empty_template(template_dest,upload)
    profile=apply_school_rules(req,rules)
    # A structured institutional rule explicitly requiring all source exhibits
    # inside the deck takes precedence over external evidence packaging.
    profile['institution_exhibit_slides_required']=bool(rules.get('include_all_exhibits') is True)
    # Verified school/publisher policy file wins over the manual cover-number choice.
    if rules.get('cover_number_policy'):
        accepted=('Start at 1 on cover',
                  'Cover unnumbered (institution/publisher requirement)',
                  'Use uploaded template numbering')
        if rules['cover_number_policy'] not in accepted:
            raise ValueError('Unsupported institution cover numbering policy')
        profile['cover_number_policy']=rules['cover_number_policy']
    theme_id=profile['theme_id']
    # User-provided policy cannot prove institutional authenticity; provenance retained.
    profile['approved_institution_rules']=False
    profile['school_guidelines_file']=str(school_dest or '')
    profile['school_rules_metadata']=school_meta
    profile['kind']=profile['kind']
    overrides=profile.get('design_overrides',{})
    # Explicit manuscript-processing consent; existing backend secret is reused.
    plan_provider = None
    if profile.get('r9_gpt_bullets_enabled'):
        from .r9_gpt_bullets import copyedit_plan
        plan_provider = copyedit_plan
    report=orchestrate(manuscript,job_dir,profile=profile,theme_id=theme_id,
                       plan_provider=plan_provider,theme_overrides=overrides or None)
    pptx_path=report['render']['pptx_path']
    from .presentation_customization import finalize_presentation
    customization_audit=finalize_presentation(pptx_path,profile)
    from .r6_color_typography import finish as r6_finish_color_typography
    color_audit=r6_finish_color_typography(
        pptx_path, profile.get('slide_background_color','#10224E'),
        profile.get('body_font','Theme default'), profile.get('heading_font','Theme default'))
    customization_audit['background_and_typography']=color_audit
    report['design_customization']=customization_audit
    structural=preflight_pptx(pptx_path)
    if not structural['ooxml_integrity_pass']:
        raise RuntimeError('PPTX failed structural validation: '+str(structural['issues'][:4]))
    count=report['render']['actual_slides']
    if profile.get('institution_min_slides') and count<profile['institution_min_slides']:
        raise RuntimeError(f'Generated {count} physical slides, below institution minimum {profile["institution_min_slides"]}. Add genuinely source-supported content or change requirements.')
    if (count>profile['max_slides'] and not profile.get('appendix_exempt_from_limit')
            and profile.get('slide_limit_policy','hard')!='advisory'):
        raise RuntimeError('Rendered deck exceeds organization maximum slide count')
    result={'job_dir':str(job_dir),'pptx_path':pptx_path,'pdf_path':None,'preview_paths':[],
            'design_customization':customization_audit,'paper_type':profile['paper_type'],'theme':theme_id,'design_source':profile.get('design_source'),
            'design_overrides':profile.get('design_overrides',{}),
            'institution_master_used':bool(profile.get('template_path')),'requested_target_slides':profile.get('target_slides'),
            'actual_slides':count,'minutes':profile['minutes'],'q_and_a_minutes':profile['q_and_a_minutes'],
            'slide_limit_policy':profile.get('slide_limit_policy','hard'),'resolved_max_slides':profile['max_slides'],
            'preferred_max_slides':profile.get('preferred_max_slides',profile['max_slides']),
            'school_guidelines':school_meta,'tool_registry_version':report['tool_registry_version'],
            'content_plan':report['content'],'model_execution':report.get('model_execution',{}),'coverage':report['coverage'],
            'planning_warnings':report.get('planning_warnings',[]),
            'speaker_note_audit':report['render'].get('speaker_note_audit',{}),
            'publication_style':profile.get('citation_style','source-as-is'),
            'citation_authority':profile.get('citation_authority','institution'),
            'citation_manifest':report['render'].get('citation_manifest',{}),
            'source_evidence_zip':report.get('source_evidence_archive'),
            'evidence_packaging':report.get('evidence_packaging',{}),
            'source_exhibit_captions':report['render'].get('figure_table_source_citations',{}),
            'source_extraction_warnings':report.get('source_extraction_warnings',[]),
            'academic_quality':report.get('academic_quality'),
            'required_sections_checked':profile.get('required_sections',[]),'slide_preflight':structural,
            'unverified_institution_rules':True,'ready_to_submit':False,
            'review_needed':['Source figures and extracted tables','Institution official requirements',
                             'Slide typography and visual layout','Accuracy of all academic claims'],
            'runtime':{'pdf_converter':pdf_capability(),'ai_generation':bool(report.get('model_execution',{}).get('real_api_verified',False))}}
    if result.get('academic_quality'):
        result['review_needed'].extend(result['academic_quality'].get('academic_quality_holds',[]))
    if result.get('citation_manifest',{}).get('issues'):
        result['review_needed'].append('IEEE bibliographic review: '+', '.join(result['citation_manifest']['issues']))
    if result['speaker_note_audit'].get('short_for_timing'):
        result['review_needed'].append('Speaker notes are shorter than the allocated speaking time; source-backed expansion required')
    need_pdf=output_format!='PPTX only'
    # Create PDF for previews even if only PPTX requested, when local conversion exists.
    if pdf_capability()['available']:
        conversion=convert_pptx_to_pdf(pptx_path,job_dir/'output')
        result['pdf_path']=conversion['pdf_path']
        result['preview_paths']=render_pdf_preview(conversion['pdf_path'],job_dir/'output'/'previews',max_pages=preview_pages)
        result['pdf_page_count']=conversion['pdf_pages']
    elif need_pdf:
        raise RuntimeError('PDF export requested, but LibreOffice is unavailable. Install LibreOffice using the Colab setup cell or choose PPTX only.')
    else:
        result['planning_warnings'].append('PDF preview not produced: LibreOffice is unavailable.')
    if output_format=='PPTX only':result['pdf_download_path']=None
    else:result['pdf_download_path']=result.get('pdf_path')
    if output_format=='PDF only':result['pptx_download_path']=None
    else:result['pptx_download_path']=pptx_path
    # The PPTX stays in the run archive for reproducibility even in PDF-only mode.
    report_path=job_dir/'output'/'studio_quality_report.json'
    report_path.write_text(json.dumps(result,indent=2,default=str,ensure_ascii=False),encoding='utf8')
    result['quality_report_path']=str(report_path)
    return result
