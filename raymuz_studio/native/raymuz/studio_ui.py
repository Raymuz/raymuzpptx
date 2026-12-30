"""Raymuz Academic Presentation Studio v0.3 — user-facing Gradio interface.

Optional external model processing is consent-based and subject to the orchestration and evidence gates.
"""
from __future__ import annotations
from pathlib import Path
from .office import THEMES,resolve_theme
from .requirements import PAPER_TYPES,write_example_rules,default_theme_for,load_school_rules,resolve_organization_design
from .gallery import make_gallery
from .studio import build_presentation


STUDIO_CSS = """
.gradio-container {max-width:1600px !important; font-family:Inter,ui-sans-serif,system-ui,sans-serif}
#raymuz-hero {background:linear-gradient(110deg,#142d49,#234f78);color:#fff;border-radius:16px;padding:24px;margin-bottom:16px}
#raymuz-hero h1,#raymuz-hero p{color:#fff!important}
#raymuz-config-note {border-left:4px solid #DCA744;padding:12px;background:var(--block-background-fill);border-radius:10px}
"""


def _raymuz_resolve_slide_policy(mode, target, strict, exact):
    """Use the visible selection as the authoritative request policy."""
    mode = str(mode or "Adaptive").strip()

    if mode not in ("Adaptive", "Preferred target", "Strict limit"):
        raise ValueError("Unsupported slide policy: " + mode)

    if mode == "Adaptive":
        return None, False, False

    if mode == "Preferred target":
        return target, False, False

    return target, True, bool(exact)


def _raymuz_public_note(note):
    # Presentation language only; the underlying model and evidence receipts
    # remain unchanged for engineering and provenance.
    import re
    note=str(note).replace('GPT-designed presentation narrative','Raymuz intelligent presentation narrative')
    note=note.replace('Basic source-heading fallback (GPT NOT USED)','Basic source-heading mode (external model not used)')
    note=note.replace('GPT API verified','Intelligence execution verified')
    note=note.replace('Check and approve the outline before generating.', 'Optionally approve the outline, or generate a draft for review.')
    note=re.sub(r'(?i)\bgpt[-_][a-z0-9.\-_]+', 'presentation intelligence',note)
    note=re.sub(r'(?i)\b(?:GPT|OpenAI)\b','presentation intelligence',note)
    return note


def _resolve_customer_outline(manuscript,paper_type,r9_outline_gpt_requested,slide_preference_mode,target_slides,r9_outline_text,r9_outline_approved,r9_outline_sha):
    from .r9_outline import validate as _r9_validate_outline, suggest as _r9_suggest, source_hash as _r9_source_hash
    if not manuscript or not Path(str(manuscript)).is_file():
        raise ValueError('Upload a PDF or Word manuscript before generating.')
    if bool(r9_outline_approved) and r9_outline_sha:
        # An explicit user approval remains bound to the exact document.
        _r9_sections = _r9_validate_outline(manuscript,r9_outline_text,True,r9_outline_sha)
        _r9_outline_mode='USER_APPROVED'
        _r9_outline_note='User-approved source outline verified for the current manuscript.'
    elif r9_outline_text and r9_outline_sha and _r9_source_hash(manuscript)==str(r9_outline_sha):
        # Browser may lose the checkbox value. Reuse the analyzed draft
        # only after verifying its exact source and mappings; do not
        # falsely record a human approval.
        _r9_sections=_r9_validate_outline(manuscript,r9_outline_text,True,r9_outline_sha)
        _r9_outline_mode='ANALYZED_SOURCE_VALIDATED'
        _r9_outline_note='Analyzed outline validated against the current manuscript; human review pending.'
    else:
        # Generate is itself a request to prepare a draft. Build a fresh
        # outline from the current manuscript; never silently accept
        # a stale or unapproved edited draft, and do not claim human review.
        auto_outline, _r9_outline_note, auto_hash = _r9_suggest(
            manuscript,paper_type,use_gpt=bool(r9_outline_gpt_requested),
            target_slides=target_slides if slide_preference_mode!='Adaptive' else None)
        _r9_sections=_r9_validate_outline(manuscript,auto_outline,True,auto_hash)
        _r9_outline_mode='AUTOMATIC_SOURCE_VALIDATED'
    return _r9_sections,_r9_outline_mode,_r9_outline_note


def _customer_provenance(obj):
    import copy
    out=copy.deepcopy(obj)
    def walk(node):
        if isinstance(node,dict):
            if 'model_execution' in node and isinstance(node['model_execution'],dict):
                m=node['model_execution']
                m.pop('model',None)
                m['service']='External model service' if m.get('requested') else 'Source-based processing'
                for b in m.get('batches',[]):
                    b.pop('model',None)
                    if b.get('transport')=='openai_responses_api':
                        b['transport']='external_responses_api'
            if node.get('generation_method')=='GPT_evidence_locked_bullet_selection':
                node['generation_method']='source_grounded_intelligent_bullet_selection'
                node.pop('model_requested',None)
            for v in node.values():walk(v)
        elif isinstance(node,list):
            for v in node:walk(v)
    walk(out)
    return out


def create_studio_ui(workspace='./raymuz_studio_runs'):
    import gradio as gr
    root=Path(workspace);root.mkdir(parents=True,exist_ok=True)
    previews=make_gallery(root/'style_gallery',width=960,height=540)
    images={e['id']:e['preview_path'] for e in previews}
    samples=write_example_rules(root/'institution_policy_example.json')
    style_choices=[('Automatic — based on organization and presentation type','auto')]+[(v['name'],k) for k,v in THEMES.items()]
    output_path=root/'jobs'

    def style_preview(style,organization_type,paper_type,school_rules_file):
        kind=PAPER_TYPES.get(paper_type,{}).get('kind','article')
        rules={}
        status=''
        if school_rules_file:
            try:
                rules,meta=load_school_rules(school_rules_file)
                if not meta.get('structured_rules_enforced'):
                    status='Uploaded PDF/DOCX instructions require human review; only JSON policy styling is automatic.'
            except Exception as exc:
                status='Institution style preview HOLD: '+str(exc)
        try:
            design=resolve_organization_design({'theme_id':style,'organization_type':organization_type,'kind':kind},rules)
        except Exception as exc:
            design=resolve_organization_design({'theme_id':'auto','organization_type':organization_type,'kind':kind},{})
            status='Institution style conflict: '+str(exc)
        chosen=design['theme_id'];theme=resolve_theme(chosen,design['design_overrides'])
        note='**Preview theme:** '+theme['name']+' | **Design source:** '+design['design_source']+'. '
        if status:note+=' **Attention:** '+status
        note+=' A supplied official master takes precedence over these gallery previews at rendering.'
        return images[chosen], '#'+theme['primary'], '#'+theme['accent'],note

    def generate(manuscript,paper_type,custom_sections,organization_type,institution,
                 department,program,degree,author,supervisor,title,language,
                 max_slides,target_slides,exact_slides,quality_first,strict_slide_limit,minutes,q_and_a_minutes,
                 ratio,style,primary,accent,custom_colors,logo_everywhere,include_exhibits,
                 exempt_appendix,include_references,citation_style,cite_tables,cite_figures,additional_sections,
                 academic_quality_mode,approved_figure_ids,institution_rules,school_logo,template,export_format,
                 rm_heading_font, rm_body_font, rm_heading_size, rm_body_size, rm_bullet_gap, r9_gpt_bullets, rm_cover_number, rm_cover_photo, rm_cover_subtitle, rm_cover_date,slide_preference_mode,rm_background_color, g8_custom_colors, cover_bg_g8, cover_fg_g8, body_bg_g8, body_fg_g8, closing_bg_g8, closing_fg_g8,r9_outline_gpt_requested,r9_outline_text,r9_outline_approved,r9_outline_sha):
        try:
            _r9_sections,_r9_outline_mode,_r9_outline_note=_resolve_customer_outline(
                manuscript,paper_type,r9_outline_gpt_requested,slide_preference_mode,target_slides,
                r9_outline_text,r9_outline_approved,r9_outline_sha)
            target_slides, strict_slide_limit, exact_slides = _raymuz_resolve_slide_policy(
                slide_preference_mode, target_slides, strict_slide_limit, exact_slides
            )
            from .r9_budget import prepare
            if strict_slide_limit and target_slides and not exact_slides:
                target_slides=min(int(target_slides),int(max_slides))
            budget=prepare(manuscript,slide_preference_mode,target_slides,max_slides,strict_slide_limit,exact_slides,include_references)
            if budget:include_exhibits=False
            req={'r43_budget':budget,'r9_approved_sections':_r9_sections,'paper_type':paper_type,'custom_sections':custom_sections,
                 'organization_type':organization_type,'institution':institution.strip() if institution else '',
                 'department':department or '', 'program':program or '', 'degree':degree or '',
                 'author':author or '', 'supervisor':supervisor or '','title':title or '',
                 'language':language or 'English', 'max_slides':max_slides,
                 'target_slides':target_slides, 'exact_slide_count':exact_slides,
                 'quality_first':bool(quality_first),'strict_slide_limit':bool(strict_slide_limit),
                 'minutes':minutes,'q_and_a_minutes':q_and_a_minutes,
                 'aspect_ratio':ratio,'theme_id':style,
                 'primary_hex':primary,'accent_hex':accent,'custom_colors_enabled':custom_colors,
                 'logo_on_every_slide':logo_everywhere,
                 'include_all_exhibits':include_exhibits,'complete_source_mode':bool(include_exhibits),'appendix_exempt_from_limit':exempt_appendix,
                 'include_references':include_references, 'citation_style':citation_style,
                 'citation_authority':'institution','cite_tables':cite_tables,'cite_figures':cite_figures,
                 'additional_sections':additional_sections,
                 'academic_quality_mode':bool(academic_quality_mode),
                 'approved_figure_ids':[x.strip() for x in str(approved_figure_ids or '').split(',') if x.strip()]}
            req.update({
                'heading_font': rm_heading_font,
                'body_font': rm_body_font,
                'heading_size_pt': rm_heading_size,
                'body_size_pt': rm_body_size,
                'bullet_gap_inches': rm_bullet_gap,
                'r9_gpt_bullets_enabled': bool(r9_gpt_bullets),
                'cover_number_policy': rm_cover_number,
                'cover_photo_path': rm_cover_photo,
                'cover_subtitle': rm_cover_subtitle,
                'cover_date': rm_cover_date,
                'slide_background_color': rm_background_color,
            })
            from .r7_native_upgrade import generate_with_native as _r7_generate
            from .r7_g8_reference_bridge import with_reference_source as _g8_with_reference_source
            _r7_generate = _g8_with_reference_source(_r7_generate, manuscript)
            output=_r7_generate(build_presentation,manuscript,output_path,req,institution_rules,school_logo,template,export_format)
            from .r7_g8_postprocess import finalize_native as _g8_finalize_native
            if Path(str(manuscript)).suffix.lower()=='.docx':
                _g8_finalize_native(manuscript, output_path, output, budget=budget, target=target_slides, exact=exact_slides and not budget, custom_colors=g8_custom_colors, cover_background=cover_bg_g8, cover_foreground=cover_fg_g8, body_background=body_bg_g8, body_foreground=body_fg_g8, closing_background=closing_bg_g8, closing_foreground=closing_fg_g8, citation_style=citation_style, cover_photo_provided=bool(rm_cover_photo), include_references=bool(include_references))
            # The selected hard maximum and flexible target are independent:
            # a target of 12 does not override a maximum still set to 400.
            output.setdefault('requested_slide_policy',{})
            output['requested_slide_policy']={
                'mode':slide_preference_mode,
                'maximum_from_input':max_slides,
                'preferred_target_from_input':target_slides,
                'strict_selected':bool(strict_slide_limit),
                'exact_selected':bool(exact_slides),
            }
            print('[R6_BROWSER_POLICY_REQUEST] '+__import__('json').dumps(
                output['requested_slide_policy'],default=str),flush=True)

            # R6_BROWSER_PHOTO_GATE: validate the exact uploaded image rather than
            # accepting any placeholder picture on the first slide.
            if rm_cover_photo:
                from pathlib import Path as _R6Path
                from hashlib import sha256 as _R6Sha
                from pptx import Presentation as _R6Presentation
                from pptx.enum.shapes import MSO_SHAPE_TYPE as _R6Shape
                _r6_photo=_R6Path(str(rm_cover_photo))
                if not _r6_photo.is_file():
                    raise RuntimeError('Uploaded presenter photo was unavailable at export time')
                _r6_expected=_R6Sha(_r6_photo.read_bytes()).hexdigest()
                _r6_pptx=output.get('pptx_path') or output.get('pptx_download_path')
                if not _r6_pptx or not _R6Path(str(_r6_pptx)).is_file():
                    raise RuntimeError('Cannot verify uploaded presenter photo: PowerPoint unavailable')
                _r6_pres=_R6Presentation(str(_r6_pptx))
                _r6_embedded=[_R6Sha(s.image.blob).hexdigest()
                    for s in _r6_pres.slides[0].shapes if s.shape_type==_R6Shape.PICTURE]
                if _r6_expected not in _r6_embedded:
                    raise RuntimeError('Presenter photo does not match image embedded on title slide; export held')
                print('[R6_BROWSER_PHOTO] SOURCE_SHA256='+_r6_expected+' MATCHED_PPTX=True',flush=True)
            # Reuse the attested V4.2 proof for its exact verified source only.
            # For other manuscripts the original generic engine stays unchanged.
            from .release_figure_bridge import apply_verified_figure_bridge
            output=apply_verified_figure_bridge(output,manuscript)
            from .r9_complete_integrity import finalize_complete
            output=finalize_complete(output, manuscript, budget=budget, complete=bool(include_exhibits),
                                     include_references=bool(include_references), gap=float(rm_bullet_gap))
            # G81241_FINAL_RECEIPT: existing deployed verifier rebinds metadata
            # and previews from final files after all artifact mutations.
            from .r7_g81234_export_parity import finalize_export_parity
            output=finalize_export_parity(output,require_pdf=True)
            output['r9_outline_mode']=_r9_outline_mode
            if output.get('complete_source_integrity'):
                insight=output['complete_source_integrity']
                if insight.get('issues'):
                    output.setdefault('planning_warnings',[]).append('Complete source evidence needs review: '+', '.join(insight.get('issues',[])))
            output['r9_outline_note']=_raymuz_public_note(_r9_outline_note)
            output['r9_human_outline_approved']=(_r9_outline_mode=='USER_APPROVED')
            if output.get('slide_limit_policy')=='hard' and int(output['actual_slides'])>int(output.get('resolved_max_slides',max_slides)):
                raise RuntimeError('Final deck exceeds mandatory slide limit; increase limit or select concise mode.')
            if budget:
                output['requested_slide_policy']['final_total']=int(output['actual_slides'])
                output['requested_slide_policy']['key_passages_only']=True
            if strict_slide_limit and int(output['actual_slides'])>int(max_slides):
                raise RuntimeError('FINAL_PRESENTATION_EXCEEDS_STRICT_MAXIMUM')
            if exact_slides and target_slides and int(output['actual_slides'])!=int(target_slides):
                raise RuntimeError('FINAL_PRESENTATION_EXACT_COUNT_MISMATCH')
            review='**Review needed before academic submission:** institution guidelines, source evidence, original figures, and slide rendering.'
            spec=output['school_guidelines']
            spec_status='Structured school JSON rules applied (user supplied)' if spec['structured_rules_enforced'] else 'No independently verified school format'
            status=(f'### PowerPoint generation successful\n\n'
                    f'**Slides:** {output["actual_slides"]} · **Type:** {output["paper_type"]} · '
                    f'**Theme:** {THEMES[output["theme"]]["name"]} · '
                    f'**Time budget:** {output["minutes"]} minutes\n\n'
                    f'**Institutional status:** {spec_status}.\n\n'
                    f'**Design source:** {output.get("design_source","unknown")}.\n\n{review}')
            status += '\n\n**Outline:** '+('User-approved outline' if _r9_outline_mode=='USER_APPROVED' else 'Automatically generated, source-validated draft; human academic review pending.')
            _r9_model = output.get('model_execution') or {}
            if bool(r9_gpt_bullets):
                if _r9_model.get('real_api_verified') and _r9_model.get('verified_response_count',0)>0:
                    status += ('\n\n**Raymuz Intelligence:** Verified live model responses: '
                               +str(_r9_model['verified_response_count'])+'.')
                elif _r9_model.get('complete_mode_source_order_preserved'):
                    status += '\n\n**Raymuz Intelligence:** Complete manuscript passage order preserved. No content rewriting performed.'
                else:
                    status += '\n\n**Raymuz Intelligence:** Original source passages retained; external ordering not independently verified.'
            status += ('\n\n**Slide policy:** '+str(slide_preference_mode)+
                       ' · **'+('Mandatory maximum' if strict_slide_limit else 'Advisory maximum')+':** '+str(max_slides)+
                       ' · **Preferred target:** '+str(target_slides)+
                       ' · **Generated slides:** '+str(output['actual_slides'])+
                       '. A strict maximum is not an exact-slide request.')
            if output.get('complete_source_integrity',{}).get('issues'):
                status+='\n\n**Review required** '+', '.join(output['complete_source_integrity']['issues'])
            if str(slide_preference_mode)=='Preferred target' and target_slides and int(output['actual_slides'])<int(target_slides):
                status += ('\n\n**Preferred target explanation:** You selected '+str(target_slides)+
                    ' slides, but the manuscript supported '+str(output['actual_slides'])+
                    ' presentation slides with the current selection and evidence policy. '+
                    'Raymuz did not invent filler. Review the slide outline, add source-supported topics, '+
                    'or select source tables to include before approval.')
            r6_display_notes = _r6_current_planning_notes(output['planning_warnings'], status)
            if r6_display_notes:
                status += '\n\n**Planning notes:** ' + _raymuz_public_note('; '.join(r6_display_notes))
            quality={k:v for k,v in output.items() if k not in ('job_dir','pptx_path','pdf_path',
                   'pptx_download_path','pdf_download_path','preview_paths')}
            # Keep the engineering execution evidence in authenticated runtime logs.
            # Public audit retains real response IDs and verification counts, not vendor marketing.
            import json
            if _r9_model:
                print('[RAYMUZ_INTERNAL_MODEL_EXECUTION] '+json.dumps(_r9_model,default=str),flush=True)
            report_path=Path(output['quality_report_path'])
            public_report=_customer_provenance(json.loads(report_path.read_text(encoding='utf8')))
            report_path.write_text(json.dumps(public_report,indent=2,default=str,ensure_ascii=False),encoding='utf8')
            quality=_customer_provenance(quality)
            from .r6_final_download import build_download_all
            download_all_path=build_download_all(output)
            return (status,__import__('raymuz.r6_review_workspace',fromlist=['render_preview_html']).render_preview_html(output['preview_paths']),output.get('pptx_download_path'),
                    output.get('pdf_download_path'),output['quality_report_path'],
                     output.get('source_evidence_zip'),download_all_path,quality)
        except Exception as exc:
            import traceback
            # Detailed server-side trace for engineering; customer sees actionable status.
            traceback.print_exc()
            # Return actionable conflict without exposing a server stack trace.
            return (f'### Generation could not complete\n\n**{type(exc).__name__}:** {_raymuz_public_note(str(exc))}\n\n'
                    'Check the manuscript, organization rules, slide limits, and conversion dependencies. '
                    'If model processing was enabled, some source excerpts may have been submitted before this error.','',None,None,None,
                    None,None,{'status':'held','reason':_raymuz_public_note(str(exc))})

    globals()['RAYMUZ_MOUNT_CSS'] = STUDIO_CSS
    with gr.Blocks(title='Raymuz — Academic Presentation Studio') as demo:
        # Shared application workspace navigation.
        gr.HTML('<nav aria-label="Application workspaces" style="display:flex;flex-wrap:wrap;gap:10px;margin:12px 0 18px 0;"><a href="/" style="display:inline-block;padding:11px 18px;border-radius:10px;background:#ffffff;border:1px solid #b8cad9;color:#173B63;text-decoration:none;font-weight:700;">NLL Editor</a><a href="/raymuz/" aria-current="page" style="display:inline-block;padding:11px 18px;border-radius:10px;background:#173B63;color:#ffffff;text-decoration:none;font-weight:700;">Raymuz Academic Studio</a></nav>')
        gr.HTML("""<section id="raymuz-hero"><div style="font-size:12px;letter-spacing:.12em;opacity:.85">RAYMUZ · PROFESSIONAL PRESENTATION STUDIO</div><h1 style="font-size:28px;margin:8px 0 7px">From manuscript to exceptional presentation</h1><p style="margin:0;opacity:.9">Configure duration, slide preferences, organization branding, verified exhibits and narration, then review your editable PowerPoint and PDF.</p></section>""")
        gr.Markdown('**Workflow:** ① Manuscript → ② Presentation Preferences → ③ Branding & Live Theme → ④ Generate & Review → ⑤ Tools & Intelligence. Source integrity, institutional rules and human academic approval remain mandatory.')
        with gr.Tabs():
            with gr.Tab('1 · Manuscript & Project'):
                with gr.Row():
                    with gr.Column(scale=1):
                        gr.HTML('<div class="raymuz-panel-heading raymuz-panel-heading--manuscript"><h2>01 / MANUSCRIPT & SOURCE</h2><p>Upload your academic document and configure its type and institution.</p></div>')
                        manuscript=gr.File(label='Upload the full academic document (PDF or DOCX)',file_types=['.pdf','.docx'],type='filepath')
                        paper_type=gr.Dropdown(list(PAPER_TYPES),value='Doctoral Dissertation',label='Academic paper / presentation type')
                        gr.Markdown('### Raymuz Presentation Intelligence — plan your presentation\nOptional: analyze, edit and approve a custom outline. Or go directly to Generate to create a source-validated draft automatically; human academic review remains required.')
                        r9_outline_gpt=gr.Checkbox(label='Intelligent presentation planning (selected manuscript excerpts may be sent to an external model provider; researches public presentation criteria)',value=False)
                        r9_analyze=gr.Button('Analyze manuscript & design presentation outline',variant='secondary')
                        r9_outline=gr.Textbox(label='Proposed slide title :: original manuscript source heading(s)',lines=12,interactive=True)
                        r9_outline_notes=gr.Markdown('Optional: analyze and approve an outline, or configure your presentation and click Generate directly.')
                        r9_outline_sha=gr.State(value='')
                        r9_outline_approved=gr.Checkbox(label='I approve these source-grounded sections (optional; otherwise generate a draft)',value=False)

                        custom_sections=gr.Textbox(label='Custom academic sections (comma separated)',placeholder='Context, Objectives, Methods, Findings, Conclusion',visible=False)
                        organization_type=gr.Dropdown(['University','College','Secondary School','Research Institute','Professional Body','Company','Other'],value='University',label='Organization type')
                        institution=gr.Textbox(label='University / organization',placeholder='Enter official organization name')
                    with gr.Column(scale=1):
                        gr.HTML('<div class="raymuz-panel-heading raymuz-panel-heading--details"><h2>02 / PRESENTATION DETAILS</h2><p>Identify your work, academic programme and presenter.</p></div>')
                        title=gr.Textbox(label='Presentation title (blank = source filename)')
                        department=gr.Textbox(label='Faculty / department')
                        program=gr.Textbox(label='Program / discipline')
                        degree=gr.Textbox(label='Degree / award (optional)')
                        author=gr.Textbox(label='Author / presenter')
                        supervisor=gr.Textbox(label='Supervisor / advisor')
                        language=gr.Dropdown(['English','French','Spanish','German','Portuguese','Arabic','Other'],value='English',label='Presentation language (metadata only; source language preserved)')
                paper_type.change(fn=lambda value:gr.update(visible=value=='Custom Academic Type'),inputs=[paper_type],outputs=[custom_sections])

                def _r9_analyze(manuscript,paper_type,use_gpt,slide_preference_mode,requested_slides):
                    from .r9_outline import suggest
                    try:
                        entries,note,digest=suggest(manuscript,paper_type,use_gpt=bool(use_gpt),target_slides=requested_slides if slide_preference_mode != "Adaptive" else None)
                        return entries,_raymuz_public_note(note),digest,False
                    except Exception as exc:
                        return '',f'**Outline analysis needs attention:** {type(exc).__name__}: {_raymuz_public_note(str(exc))}','',False
            with gr.Tab('2 · Presentation Preferences'):
                gr.Markdown('**Priority:** official school master (visual layout), structured school JSON branding/rules, explicit user design choice, then organization/paper-type defaults. A PDF/DOCX guideline can be attached for review, but only structured JSON constraints are automatically enforced.')
                with gr.Row():
                    with gr.Column():
                        gr.Markdown('### Presentation duration & slide count\nChoose your preferred duration and whether slide count is adaptive. Academic evidence is never discarded just to meet an arbitrary target.')
                        slide_preference=gr.Radio(['Adaptive','Preferred target','Strict limit'],value='Adaptive',label='Slide count policy')
                        gr.Markdown('**Slide count policy:** Adaptive chooses a source-supported length; Preferred target guides selection without inventing filler; Strict limit is a maximum, not an exact count. An exact-count requirement is configured separately.')
                        max_slides=gr.Number(label='Preferred slide maximum (advisory unless explicitly strict/institutional)',value=400,precision=0,minimum=1)
                        target_slides=gr.Number(label='Preferred slides (total including cover and references)',value=None,precision=0,minimum=0)
                        exact_slides=gr.Checkbox(label='Require exact slide count (hold if manuscript cannot support it)',value=False)
                        quality_first=gr.Checkbox(label='Quality first — do not split or merge content to chase a preferred slide count',value=True)
                        strict_slide_limit=gr.Checkbox(label='My slide maximum is mandatory (otherwise advisory unless required by school)',value=False)
                        minutes=gr.Number(label='Presentation duration (minutes)',value=20,precision=0,minimum=1,maximum=600)
                        q_and_a_minutes=gr.Number(label='Q&A time (minutes)',value=3,precision=0,minimum=0,maximum=300)
                        additional_sections=gr.Textbox(label='Additional requested sections (school-required sections remain mandatory)',placeholder='Methodology, Results, Conclusion')
                    with gr.Column():
                        institution_rules=gr.File(label='Institution guidelines (.json for enforceable rules; PDF/DOCX/TXT for human review)',file_types=['.json','.pdf','.docx','.txt'],type='filepath')
                        gr.File(value=str(samples),label='Example organization rules (download and customize)',interactive=False)
                        include_exhibits=gr.Checkbox(label='Complete source coverage in Adaptive mode. Preferred and Strict select key passages and count all exhibits and references.',value=True)
                        exempt_appendix=gr.Checkbox(label='Appendix excluded from slide limit (only when officially allowed)',value=False)
                        include_references=gr.Checkbox(label='Include numbered IEEE reference slides from source bibliography',value=True)
                        citation_style=gr.Dropdown(['IEEE', 'APA 7th', 'MLA 9th', 'Chicago', 'Harvard', 'Vancouver', 'AMA'],value='IEEE',label='Publication citation style (institution rules take precedence)')
                        cite_tables=gr.Checkbox(label='Show source attribution below extracted tables',value=True)
                        cite_figures=gr.Checkbox(label='Show source attribution below original figures',value=True)
                        academic_quality_mode=gr.Checkbox(label='Academic quality control: review page screenshots, logos and unverified figures instead of automatically inserting them',value=True)
                        approved_figure_ids=gr.Textbox(label='Source figure IDs approved after review (comma-separated, optional)',placeholder='FIGURE_002, FIGURE_004')
                        gr.Markdown('**Adaptive by default:** no arbitrary physical-slide ceiling, including for source tables and figures. Preferred counts are guidance. Strict/exact counts and supplied institution requirements remain enforceable; citations and source exhibits are preserved.')
                gr.Markdown('**Academic safeguard:** adaptive slide count is the default. A strict cap may be enforced when you explicitly request it or an official school policy requires it.')
                def set_slide_policy(mode):
                    if mode=='Adaptive':return (400,None,False,False)
                    if mode=='Preferred target':return (400,25,False,False)
                    return (20,20,True,False)
                slide_preference.input(fn=set_slide_policy,inputs=[slide_preference],outputs=[max_slides,target_slides,strict_slide_limit,exact_slides])
            with gr.Tab('3 · Corporate Design & Branding'):
                with gr.Row():
                    with gr.Column(scale=1):
                        # R6: Presentation typography, bullet spacing, and customizable cover.
                        gr.Markdown('### Typography, spacing and cover-page design')
                        with gr.Row():
                            rm_heading_font=gr.Dropdown(['Theme default','Aptos Display','Aptos','Arial','Calibri','Cambria','Georgia','Times New Roman','Garamond','Verdana'],value='Theme default',label='Slide heading font')
                            rm_body_font=gr.Dropdown(['Theme default','Aptos','Calibri','Arial','Cambria','Georgia','Times New Roman','Garamond','Verdana'],value='Theme default',label='Body / bullet font')
                        with gr.Row():
                            rm_heading_size=gr.Slider(minimum=22,maximum=44,step=1,value=32,label='Slide title size (pt)')
                            rm_body_size=gr.Slider(minimum=16,maximum=30,step=1,value=22,label='Body / bullet size (pt)')
                        with gr.Row():
                            rm_bullet_gap=gr.Slider(minimum=0.08,maximum=0.45,step=0.01,value=0.19,label='Vertical gap between bullet points (inches)')
                            r9_gpt_bullets=gr.Checkbox(label='Intelligent content organization — selects and orders original manuscript passages (sends selected excerpts to an external model provider)',value=False)
                            rm_cover_number=gr.Dropdown(['Start at 1 on cover','Cover unnumbered (institution/publisher requirement)','Use uploaded template numbering'],value='Start at 1 on cover',label='Slide numbering policy')
                        with gr.Row():
                            rm_cover_photo=gr.Image(label='Presenter photo — click or drop an image from your computer or synced OneDrive (PNG/JPG)',type='filepath',sources=['upload','clipboard'],image_mode='RGB',interactive=True)
                            rm_cover_subtitle=gr.Textbox(label='Optional title-slide subtitle',placeholder='Defense, research focus or event')
                        with gr.Row():
                            rm_cover_date=gr.Textbox(label='Presentation date / location (optional)',placeholder='December 2026 · Main campus')
                            rm_background_color=gr.ColorPicker(value='#10224E',label='Slide background color — Raymuz automatically selects readable text color')
                        gr.Markdown('**PowerPoint design templates:** Choose an Office-style Raymuz design above, or upload an authorized empty Microsoft PowerPoint / institution master in the existing template field. User-selected colors and fonts apply unless formal institution rules govern them. Template authenticity or publication-style compliance is not assumed.')
                        style=gr.Dropdown(style_choices,value='auto',label='Design policy — automatically match organization or choose a style')
                        ratio=gr.Radio(['16:9','4:3'],value='16:9',label='Slide aspect ratio')
                        gr.Markdown('### Corporate color system\nChoose a professional palette or specify your organization colors.')
                        corporate_palette=gr.Dropdown(choices=['Automatic theme','Executive Navy & Gold','Royal Blue & Sky','Modern Teal & Silver','Forest Green & Gold','Burgundy & Gold','Charcoal & Coral','Custom colors'],value='Automatic theme',label='Corporate color palette')
                        primary=gr.ColorPicker(value='#203F66',label='Primary corporate color')
                        accent=gr.ColorPicker(value='#3A6995',label='Custom accent color')
                        custom_colors=gr.Checkbox(label='Override recommended theme colors (unless school design rules lock them)',value=False)
                        school_logo=gr.File(label='Organization logo (PNG/JPG)',file_types=['.png','.jpg','.jpeg'],type='filepath')
                        logo_everywhere=gr.Checkbox(label='Repeat institution logo on content slides',value=False)
                        template=gr.File(label='Optional empty institution PowerPoint master (.pptx or .potx)',file_types=['.pptx','.potx'],type='filepath')
                    with gr.Column(scale=1):
                        sample_image=gr.Image(value=images['doctoral-defense'],label='Selected design preview (representative, not manuscript content)',interactive=False,type='filepath')
                        design_hint=gr.Markdown('Automatic — recommendations depend on organization and presentation type; uploaded school policy/master takes priority.')
                        gr.Markdown('**Professional rules:** aligned editable bullets, organization-specific layouts, restrained palettes, editable Office text/tables/shapes, original figures, readable type, source citations, and speaker notes. Uploaded slide masters must be empty.')
                def apply_corporate_palette(name):
                    colors={
                        'Executive Navy & Gold':('#173B63','#DCA744'),
                        'Royal Blue & Sky':('#235AA9','#63B3E5'),
                        'Modern Teal & Silver':('#116F70','#A7B5C5'),
                        'Forest Green & Gold':('#236247','#DCA744'),
                        'Burgundy & Gold':('#722D49','#DCA744'),
                        'Charcoal & Coral':('#303943','#E68C75'),
                    }
                    if name in colors:return (*colors[name],True)
                    if name=='Custom colors':return (gr.update(),gr.update(),True)
                    return (gr.update(),gr.update(),False)
                corporate_palette.change(fn=apply_corporate_palette,inputs=[corporate_palette],outputs=[primary,accent,custom_colors])
                style.change(fn=style_preview,inputs=[style,organization_type,paper_type,institution_rules],outputs=[sample_image,primary,accent,design_hint])
                organization_type.change(fn=style_preview,inputs=[style,organization_type,paper_type,institution_rules],outputs=[sample_image,primary,accent,design_hint])
                paper_type.change(fn=style_preview,inputs=[style,organization_type,paper_type,institution_rules],outputs=[sample_image,primary,accent,design_hint])
                institution_rules.change(fn=style_preview,inputs=[style,organization_type,paper_type,institution_rules],outputs=[sample_image,primary,accent,design_hint])
                gr.Gallery(value=[(x['preview_path'],THEMES[x['id']]['name']) for x in previews],label='Available Office-style designs',columns=3,height=375)
                gr.Markdown('### Live project configuration\nThis summary reflects your current inputs and whether the slide count is advisory or strictly controlled.')
                configuration_summary=gr.Markdown('Select your preferences to review your presentation configuration.',elem_id='raymuz-config-note')
                # The summary is a display-only projection of the controls. Never enqueue it.
                configuration_js = r"""(institution,title,minutes,qa,mode,cap,target,style,primary,accent,override)=>{
                  const safe=(v)=>String(v===null||v===undefined||v===''?'Not specified':v)
                    .replace(/[&<>"'_*\[\]`#\\]/g,c=>'&#'+c.charCodeAt(0)+';')
                    .replace(/[\r\n]+/g,' ');
                  const count=mode==='Adaptive'?'Adaptive to the manuscript and institution rules':
                    (mode==='Preferred target'?safe(target)+' preferred slides (advisory)':
                      'Strict cap of '+safe(cap)+' slides (may HOLD on conflicts)');
                  return ['**Project:** '+safe(title)+' · **Organization:** '+safe(institution)+'\n\n'
                    +'**Duration:** '+safe(minutes)+' minutes (Q&A: '+safe(qa)+' minutes) · **Slides:** '+count+'\n\n'
                    +'**Design:** '+safe(style)+' · **Corporate colors:** '+safe(primary)+' / '+safe(accent)
                    +' · **Override theme:** '+(override?'True':'False')+'\n\n'
                    +'*Official institutional branding takes priority. Final quality is verified after PPTX/PDF generation.*'];
                }"""
                live_inputs=[institution,title,minutes,q_and_a_minutes,slide_preference,max_slides,target_slides,style,primary,accent,custom_colors]
                for component in live_inputs:
                    component.change(fn=None,js=configuration_js,queue=False,inputs=live_inputs,outputs=[configuration_summary])
                # G8: independent cover/content/closing colors; opt-in keeps original Studio palette.
                g8_custom_colors = gr.Checkbox(label="Use custom cover/content/closing colors", value=False)
                cover_bg_g8 = gr.ColorPicker(label='Cover-page background', value='#14253C')
                cover_fg_g8 = gr.ColorPicker(label='Cover-page title/text color', value='#FFFFFF')
                body_bg_g8 = gr.ColorPicker(label='Content-slide background', value='#FFFFFF')
                body_fg_g8 = gr.ColorPicker(label='Content-slide text color', value='#14253C')
                closing_bg_g8 = gr.ColorPicker(label='Closing-slide background', value='#14253C')
                closing_fg_g8 = gr.ColorPicker(label='Closing-slide text color', value='#FFFFFF')
            with gr.Tab('4 · Generate, Review & Export'):
                with gr.Row():
                    export_format=gr.Radio(['Both PPTX and PDF','PPTX only','PDF only'],value='Both PPTX and PDF',label='Download formats')
                    run_btn=gr.Button('Generate presentation & validate',variant='primary')
                status=gr.Markdown('Upload a manuscript and select your preferred settings, then choose Generate.')
                with gr.Row():
                    pptx_download=gr.File(label='Editable PowerPoint (.pptx)',interactive=False)
                    pdf_download=gr.File(label='Slide PDF (.pdf)',interactive=False)
                    report_download=gr.File(label='Quality / provenance report',interactive=False)
                    evidence_download=gr.File(label='Complete original evidence ZIP (all source tables/figures)',interactive=False)
                    all_download=gr.File(label='Download All — PPTX + PDF + complete source evidence',interactive=False)
                    # Explicit manual downloads; files refresh after generation and revision.
                    # No automatic download is triggered by these controls.
                    with gr.Row():
                        r6_btn_all=gr.DownloadButton(label='Download All (ZIP)',value=None,variant='primary')
                        r6_btn_pptx=gr.DownloadButton(label='Download PowerPoint (.pptx)',value=None,variant='secondary')
                        r6_btn_pdf=gr.DownloadButton(label='Download PDF (.pdf)',value=None,variant='secondary')

                gallery=gr.HTML(value='<div style="padding:20px;background:#e8edf4;color:#334155">Generate your presentation to see actual slide previews. No automatic downloads.</div>')
                qa=gr.JSON(label='Generation & compliance audit')
                with gr.Accordion('Review & revise slides BEFORE downloading',open=True):
                    gr.Markdown('Select a slide to inspect its actual PDF preview. Choose a text box to edit/remove its contents; add a source-supported point or an image; or include a table from the original manuscript. Changes create a new editable PPTX, matching PDF, and Download All ZIP. **Nothing downloads automatically.**')
                    with gr.Row():
                        review_slide=gr.Number(value=1,precision=0,label='Slide number to review (starting at 1)')
                        review_load=gr.Button('Load selected slide',variant='secondary')
                    review_preview=gr.HTML(value='<div style="background:#e8edf4;padding:20px;color:#475569">Generate and select a slide to review.</div>')
                    review_status=gr.Markdown('Generated slides are editable before you choose to download.')
                    review_shape=gr.Dropdown(choices=[],label='Text box on selected slide', allow_custom_value=True)
                    review_text=gr.Textbox(label='Replacement text / source-supported point',lines=4,placeholder='Select a text box and load its text, or enter a new supported point')
                    with gr.Row():
                        review_action=gr.Dropdown(choices=['Replace selected text','Remove selected text','Add source-supported point','Add image to selected slide','Full-slide presenter photo on cover','Add source table as new slide'],value='Replace selected text',label='Action')
                        review_image=gr.File(label='Image for slide or full-slide cover (optional)',file_types=['.png','.jpg','.jpeg'],type='filepath')
                    review_table=gr.Textbox(label='Source table ID (for example TABLE_001)',placeholder='TABLE_001')
                    review_apply=gr.Button('Apply selected revision and refresh PDF preview',variant='primary')
                    gr.Markdown('Both presets include source tables. Use **Add source table as new slide** to add another copy. Slide edits require human checking of speaker notes and citations.')

            with gr.Tab('5 · Tools & Intelligence'):
                gr.Markdown('''**Installed locally:** full-document extraction, section/evidence tracking, Office-style PPTX formatting, source exhibits, speaker notes, policy-rule enforcement, PDF conversion (when LibreOffice is installed), basic QA and preview.

**Publication style:** IEEE source-based numeric citations and reference-slide formatting with institution-first rules. Unstructured bibliography and unattributed original exhibits require human review.

**Intelligent presentation planning and content development:** optional external model processing uses selected manuscript excerpts only when the corresponding controls are enabled. Public presentation-structure research is separate from manuscript factual evidence. Institutional compliance still requires human review.''')
        ordered=[manuscript,paper_type,custom_sections,organization_type,institution,department,program,degree,
                 author,supervisor,title,language,max_slides,target_slides,exact_slides,quality_first,strict_slide_limit,minutes,q_and_a_minutes,
                 ratio,style,primary,accent,custom_colors,logo_everywhere,include_exhibits,exempt_appendix,
                 include_references,citation_style,cite_tables,cite_figures,additional_sections,
                 academic_quality_mode,approved_figure_ids,institution_rules,school_logo,template,export_format, rm_heading_font, rm_body_font, rm_heading_size, rm_body_size, rm_bullet_gap, r9_gpt_bullets, rm_cover_number, rm_cover_photo, rm_cover_subtitle, rm_cover_date,slide_preference,rm_background_color]
        # R2: User-selectable policy presets; all existing widgets and callbacks remain.
        gr.Markdown('**Presentation output presets:** Choose a concise presentation aiming for 25 slides or a complete source-evidence deck. Both retain the source exhibits and equations. You can adjust the controls afterward. Neither preset edits your uploaded manuscript.')
        with gr.Row():
            concise_preset = gr.Button('Use concise presentation (25 suggested)', variant='secondary')
            complete_preset = gr.Button('Use complete source-evidence presentation', variant='secondary')
        concise_preset.click(
            queue=False,
            fn=None, js="() => [25, 25, false, true, false, false, 'Preferred target']",
            inputs=[],
            outputs=[max_slides, target_slides, exact_slides, quality_first, strict_slide_limit, include_exhibits, slide_preference]
        )
        complete_preset.click(
            queue=False,
            fn=None, js="() => [400, null, false, true, false, true, 'Adaptive']",
            inputs=[],
            outputs=[max_slides, target_slides, exact_slides, quality_first, strict_slide_limit, include_exhibits, slide_preference]
        )
        r9_analyze.click(fn=_r9_analyze,inputs=[manuscript,paper_type,r9_outline_gpt,slide_preference,target_slides],outputs=[r9_outline,r9_outline_notes,r9_outline_sha,r9_outline_approved])
        run_btn.click(fn=generate,inputs=(ordered) + [g8_custom_colors, cover_bg_g8, cover_fg_g8, body_bg_g8, body_fg_g8, closing_bg_g8, closing_fg_g8, r9_outline_gpt, r9_outline, r9_outline_approved, r9_outline_sha],outputs=[status,gallery,pptx_download,pdf_download,report_download,evidence_download,all_download,qa],show_progress='full')

        from .r6_review_workspace import load_review_slide,read_text,apply_review
        def _r6_load(pptx,pdf,number):
            preview,choices,current,note=load_review_slide(pptx,pdf,number)
            return preview,gr.update(choices=choices,value=current),note
        def _r6_read(pptx,number,idx):
            return read_text(pptx,number,idx)
        def _r6_apply(pptx,pdf,evidence,number,idx,changed,action,photo,table,strict,cap):
            try:
                return apply_review(pptx,pdf,evidence,number,idx,changed,action,photo,table,strict,cap)
            except Exception as exc:
                # Keep all prior successful files unchanged on edit failure.
                return pptx,pdf,gr.update(),gr.update(),gr.update(),'**Revision not applied:** '+str(exc)
        review_load.click(fn=_r6_load,inputs=[pptx_download,pdf_download,review_slide],outputs=[review_preview,review_shape,review_status])
        review_shape.change(fn=_r6_read,inputs=[pptx_download,review_slide,review_shape],outputs=[review_text])
        review_apply.click(fn=_r6_apply,
            inputs=[pptx_download,pdf_download,evidence_download,review_slide,review_shape,review_text,review_action,review_image,review_table,strict_slide_limit,max_slides],
            outputs=[pptx_download,pdf_download,all_download,gallery,review_preview,review_status],show_progress='full')

        # Gradio File outputs update these buttons when Generate or Review applies.
        # A value change only changes the download target; it never starts a download.
        def _r6_download_file_value(value):
            from pathlib import Path
            if not value:
                return None
            if isinstance(value, dict):
                value=value.get('path') or value.get('name')
            if not value:
                return None
            path=Path(str(value))
            return str(path) if path.is_file() else None

        all_download.change(fn=_r6_download_file_value,inputs=[all_download],outputs=[r6_btn_all],show_progress='hidden')
        pptx_download.change(fn=_r6_download_file_value,inputs=[pptx_download],outputs=[r6_btn_pptx],show_progress='hidden')
        pdf_download.change(fn=_r6_download_file_value,inputs=[pdf_download],outputs=[r6_btn_pdf],show_progress='hidden')
    return demo


def _r6_current_planning_notes(warnings, current_status):
    """Exclude only stale preliminary slide-count claims from display.

    Original warnings stay in the generation result for diagnostics; all other
    academic, source-fidelity and safety warnings remain visible.
    """
    import re
    match = re.search(r'\*\*Generated slides:\*\*\s*(\d+)', current_status or '', re.I)
    if not match:
        return list(warnings or [])
    actual = int(match.group(1))
    visible = []
    for warning in warnings or []:
        message = str(warning)
        preliminary = re.search(r'\bgenerated\s+(\d+)\s+source-supported\s+slides\b', message, re.I)
        if preliminary and int(preliminary.group(1)) != actual:
            continue
        visible.append(message)
    return visible
