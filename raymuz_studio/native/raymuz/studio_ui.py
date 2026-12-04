"""Raymuz Academic Presentation Studio v0.3 — user-facing Gradio interface.

No user-generated manuscript is sent to an LLM from this module. Inference adapters
remain separate, optional and subject to the orchestration/evidence gates.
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
                 rm_heading_font, rm_body_font, rm_heading_size, rm_body_size, rm_bullet_gap, rm_cover_number, rm_cover_photo, rm_cover_subtitle, rm_cover_date):
        req={'paper_type':paper_type,'custom_sections':custom_sections,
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
             'include_all_exhibits':include_exhibits,'appendix_exempt_from_limit':exempt_appendix,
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
            'cover_number_policy': rm_cover_number,
            'cover_photo_path': rm_cover_photo,
            'cover_subtitle': rm_cover_subtitle,
            'cover_date': rm_cover_date,
        })
        try:
            output=build_presentation(manuscript,output_path,req,institution_rules,school_logo,template,export_format)
            # Reuse the attested V4.2 proof for its exact verified source only.
            # For other manuscripts the original generic engine stays unchanged.
            from .release_figure_bridge import apply_verified_figure_bridge
            output=apply_verified_figure_bridge(output,manuscript)
            review='**Review needed before academic submission:** institution guidelines, source evidence, original figures, and slide rendering.'
            spec=output['school_guidelines']
            spec_status='Structured school JSON rules applied (user supplied)' if spec['structured_rules_enforced'] else 'No independently verified school format'
            status=(f'### PowerPoint generation successful\n\n'
                    f'**Slides:** {output["actual_slides"]} · **Type:** {output["paper_type"]} · '
                    f'**Theme:** {THEMES[output["theme"]]["name"]} · '
                    f'**Time budget:** {output["minutes"]} minutes\n\n'
                    f'**Institutional status:** {spec_status}.\n\n'
                    f'**Design source:** {output.get("design_source","unknown")}.\n\n{review}')
            if output['planning_warnings']:
                status+='\n\n**Planning notes:** '+'; '.join(output['planning_warnings'])
            quality={k:v for k,v in output.items() if k not in ('job_dir','pptx_path','pdf_path',
                   'pptx_download_path','pdf_download_path','preview_paths')}
            return (status,output['preview_paths'],output.get('pptx_download_path'),
                    output.get('pdf_download_path'),output['quality_report_path'],quality)
        except Exception as exc:
            import traceback
            # Return actionable conflict without exposing a server stack trace.
            return (f'### Generation could not complete\n\n**{type(exc).__name__}:** {str(exc)}\n\n'
                    'Check the manuscript, organization rules, slide limits, and conversion dependencies. '
                    'Nothing has been submitted to an external service.',[],None,None,None,
                    {'status':'held','reason':str(exc)})

    globals()['RAYMUZ_MOUNT_CSS'] = STUDIO_CSS
    with gr.Blocks(title='Raymuz — Academic Presentation Studio') as demo:
        # Shared application workspace navigation.
        gr.HTML('<nav aria-label="Application workspaces" style="display:flex;flex-wrap:wrap;gap:10px;margin:12px 0 18px 0;"><a href="/" style="display:inline-block;padding:11px 18px;border-radius:10px;background:#ffffff;border:1px solid #b8cad9;color:#173B63;text-decoration:none;font-weight:700;">NLL Editor</a><a href="/raymuz/" aria-current="page" style="display:inline-block;padding:11px 18px;border-radius:10px;background:#173B63;color:#ffffff;text-decoration:none;font-weight:700;">Raymuz Academic Studio</a></nav>')
        gr.HTML("""<section id="raymuz-hero"><div style="font-size:12px;letter-spacing:.12em;opacity:.85">RAYMUZ · PROFESSIONAL PRESENTATION STUDIO</div><h1 style="font-size:28px;margin:8px 0 7px">From manuscript to exceptional presentation</h1><p style="margin:0;opacity:.9">Configure duration, slide preferences, organization branding, verified exhibits and narration, then review your editable PowerPoint and PDF.</p></section>""")
        gr.Markdown('**Workflow:** ① Manuscript → ② Presentation Preferences → ③ Branding & Live Theme → ④ Generate & Review → ⑤ Tools & Models. Source integrity, institutional rules and human academic approval remain mandatory.')
        with gr.Tabs():
            with gr.Tab('1 · Manuscript & Project'):
                with gr.Row():
                    with gr.Column(scale=1):
                        gr.HTML('<div class="raymuz-panel-heading raymuz-panel-heading--manuscript"><h2>01 / MANUSCRIPT & SOURCE</h2><p>Upload your academic document and configure its type and institution.</p></div>')
                        manuscript=gr.File(label='Upload the full academic document (PDF or DOCX)',file_types=['.pdf','.docx'],type='filepath')
                        paper_type=gr.Dropdown(list(PAPER_TYPES),value='Doctoral Dissertation',label='Academic paper / presentation type')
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
            with gr.Tab('2 · Presentation Preferences'):
                gr.Markdown('**Priority:** official school master (visual layout), structured school JSON branding/rules, explicit user design choice, then organization/paper-type defaults. A PDF/DOCX guideline can be attached for review, but only structured JSON constraints are automatically enforced.')
                with gr.Row():
                    with gr.Column():
                        gr.Markdown('### Presentation duration & slide count\nChoose your preferred duration and whether slide count is adaptive. Academic evidence is never discarded just to meet an arbitrary target.')
                        slide_preference=gr.Radio(['Adaptive','Preferred target','Strict limit'],value='Adaptive',label='Slide count policy')
                        max_slides=gr.Number(label='Slide maximum (advisory unless strict/institutional)',value=400,precision=0,minimum=1,maximum=400)
                        target_slides=gr.Number(label='Preferred slides (flexible target)',value=None,precision=0,minimum=0,maximum=400)
                        exact_slides=gr.Checkbox(label='Require exact slide count (hold if manuscript cannot support it)',value=False)
                        quality_first=gr.Checkbox(label='Quality first — do not split or merge content to chase a preferred slide count',value=True)
                        strict_slide_limit=gr.Checkbox(label='My slide maximum is mandatory (otherwise advisory unless required by school)',value=False)
                        minutes=gr.Number(label='Presentation duration (minutes)',value=20,precision=0,minimum=1,maximum=600)
                        q_and_a_minutes=gr.Number(label='Q&A time (minutes)',value=3,precision=0,minimum=0,maximum=300)
                        additional_sections=gr.Textbox(label='Additional requested sections (school-required sections remain mandatory)',placeholder='Methodology, Results, Conclusion')
                    with gr.Column():
                        institution_rules=gr.File(label='Institution guidelines (.json for enforceable rules; PDF/DOCX/TXT for human review)',file_types=['.json','.pdf','.docx','.txt'],type='filepath')
                        gr.File(value=str(samples),label='Example organization rules (download and customize)',interactive=False)
                        include_exhibits=gr.Checkbox(label='Preserve every extracted source table and figure',value=True)
                        exempt_appendix=gr.Checkbox(label='Appendix excluded from slide limit (only when officially allowed)',value=False)
                        include_references=gr.Checkbox(label='Include numbered IEEE reference slides from source bibliography',value=True)
                        citation_style=gr.Dropdown(['IEEE'],value='IEEE',label='Publication citation style (institution rules take precedence)')
                        cite_tables=gr.Checkbox(label='Show source attribution below extracted tables',value=True)
                        cite_figures=gr.Checkbox(label='Show source attribution below original figures',value=True)
                        academic_quality_mode=gr.Checkbox(label='Academic quality control: review page screenshots, logos and unverified figures instead of automatically inserting them',value=True)
                        approved_figure_ids=gr.Textbox(label='Source figure IDs approved after review (comma-separated, optional)',placeholder='FIGURE_002, FIGURE_004')
                        gr.Markdown('**Quality-first default:** preferred slide counts are guidance; longer decks are allowed when school rules do not set a strict limit. Explicit strict/exact limits remain enforceable. Source exhibits remain in the audit, research is never fabricated, and institution compliance is never claimed without verification.')
                gr.Markdown('**Academic safeguard:** adaptive slide count is the default. A strict cap may be enforced when you explicitly request it or an official school policy requires it.')
                def set_slide_policy(mode):
                    if mode=='Adaptive':return (400,None,False,False)
                    if mode=='Preferred target':return (400,20,False,False)
                    return (20,20,True,False)
                slide_preference.change(fn=set_slide_policy,inputs=[slide_preference],outputs=[max_slides,target_slides,strict_slide_limit,exact_slides])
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
                            rm_bullet_gap=gr.Slider(minimum=0.08,maximum=0.45,step=0.01,value=0.19,label='Maximum vertical gap between bullet points (inches)')
                            rm_cover_number=gr.Dropdown(['Start at 1 on cover','Cover unnumbered (institution/publisher requirement)','Use uploaded template numbering'],value='Start at 1 on cover',label='Slide numbering policy')
                        with gr.Row():
                            rm_cover_photo=gr.File(label='Optional presenter photo on title slide (PNG/JPG)',file_types=['.png','.jpg','.jpeg'],type='filepath')
                            rm_cover_subtitle=gr.Textbox(label='Optional title-slide subtitle',placeholder='Defense, research focus or event')
                        with gr.Row():
                            rm_cover_date=gr.Textbox(label='Presentation date / location (optional)',placeholder='December 2026 · Main campus')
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
                def configuration_markdown(institution,title,minutes,q_and_a,slide_mode,max_slides,target_slides,style,primary,accent,custom_colors):
                    import html
                    safe=lambda x:html.escape(str(x or 'Not specified'))
                    if slide_mode=='Adaptive':slide_text='Adaptive to the manuscript and institution rules'
                    elif slide_mode=='Preferred target':slide_text=f'{safe(target_slides)} preferred slides (advisory)'
                    else:slide_text=f'Strict cap of {safe(max_slides)} slides (may HOLD on conflicts)'
                    return ('**Project:** '+safe(title)+' · **Organization:** '+safe(institution)+'\n\n'
                            +'**Duration:** '+safe(minutes)+' minutes (Q&A: '+safe(q_and_a)+' minutes)'
                            +' · **Slides:** '+slide_text+'\n\n'
                            +'**Design:** '+safe(style)+' · **Corporate colors:** '+safe(primary)+' / '+safe(accent)
                            +' · **Override theme:** '+str(bool(custom_colors))+'\n\n'
                            +'*Official institutional branding takes priority. Final quality is verified after PPTX/PDF generation.*')
                live_inputs=[institution,title,minutes,q_and_a_minutes,slide_preference,max_slides,target_slides,style,primary,accent,custom_colors]
                for component in live_inputs:
                    component.change(fn=configuration_markdown,inputs=live_inputs,outputs=[configuration_summary])
            with gr.Tab('4 · Generate, Review & Export'):
                with gr.Row():
                    export_format=gr.Radio(['Both PPTX and PDF','PPTX only','PDF only'],value='Both PPTX and PDF',label='Download formats')
                    run_btn=gr.Button('Generate presentation & validate',variant='primary')
                status=gr.Markdown('Upload a manuscript and select your preferred settings, then choose Generate.')
                with gr.Row():
                    pptx_download=gr.File(label='Editable PowerPoint (.pptx)',interactive=False)
                    pdf_download=gr.File(label='Slide PDF (.pdf)',interactive=False)
                    report_download=gr.File(label='Quality / provenance report',interactive=False)
                gallery=gr.Gallery(label='Actual slide previews from the exported PDF',columns=2,rows=2,height=460)
                qa=gr.JSON(label='Generation & compliance audit')
            with gr.Tab('5 · Tools & Model Status'):
                gr.Markdown('''**Installed locally:** full-document extraction, section/evidence tracking, Office-style PPTX formatting, source exhibits, speaker notes, policy-rule enforcement, PDF conversion (when LibreOffice is installed), basic QA and preview.

**Publication style:** IEEE source-based numeric citations and reference-slide formatting with institution-first rules. Unstructured bibliography and unattributed original exhibits require human review.

**Not automatically activated:** Qwen fine-tuning, independent Raymuz model training, educational illustration LoRA, retired external agent connectors, Keynote/Google Slides connectors or institutional compliance verification.

No remote model calls occur when you click Generate in this notebook. The Relevance tool IDs and model research modules are retained in the accompanying ZIP.''')
        ordered=[manuscript,paper_type,custom_sections,organization_type,institution,department,program,degree,
                 author,supervisor,title,language,max_slides,target_slides,exact_slides,quality_first,strict_slide_limit,minutes,q_and_a_minutes,
                 ratio,style,primary,accent,custom_colors,logo_everywhere,include_exhibits,exempt_appendix,
                 include_references,citation_style,cite_tables,cite_figures,additional_sections,
                 academic_quality_mode,approved_figure_ids,institution_rules,school_logo,template,export_format, rm_heading_font, rm_body_font, rm_heading_size, rm_body_size, rm_bullet_gap, rm_cover_number, rm_cover_photo, rm_cover_subtitle, rm_cover_date]
        # R2: User-selectable policy presets; all existing widgets and callbacks remain.
        gr.Markdown('**Presentation output presets:** Choose a concise, source-grounded 25-slide presentation or a complete source-evidence deck. You can adjust the controls afterward. Neither preset edits your uploaded manuscript.')
        with gr.Row():
            concise_preset = gr.Button('Use concise 25-slide presentation', variant='secondary')
            complete_preset = gr.Button('Use complete source-evidence presentation', variant='secondary')
        concise_preset.click(
            fn=lambda: (25, 25, False, True, False, False),
            inputs=[],
            outputs=[max_slides, target_slides, exact_slides, quality_first, strict_slide_limit, include_exhibits]
        )
        complete_preset.click(
            fn=lambda: (400, 25, False, True, False, True),
            inputs=[],
            outputs=[max_slides, target_slides, exact_slides, quality_first, strict_slide_limit, include_exhibits]
        )
        run_btn.click(fn=generate,inputs=ordered,outputs=[status,gallery,pptx_download,pdf_download,report_download,qa],show_progress='full')
    return demo
