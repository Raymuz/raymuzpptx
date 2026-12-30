"""Raymuz planner/router: separate model reasoning from deterministic validation and rendering.
All significant steps write an auditable JSONL trace. External actions are opt-in.
"""
from __future__ import annotations
import os,json,hashlib,datetime,traceback,re
from pathlib import Path
from .core import ingest_manuscript,build_rule_plan,validate_plan,normalize_space,DEFAULT_RULES
from .office import render_office_deck, THEMES
from .diagrams import validate_diagram
from .hierarchical import process_full_manuscript
from .registry import make_registry

ROLE_PROMPTS = {
'router': '''You are Raymuz, the academic presentation coordinator. Your role is to interpret the user request, determine required tools, capture school constraints, and route tasks. Do not invent compliance or tool execution. Never modify source documents. Final output requires independent validation, not your own assurance.''',
'ingestion': '''Read the ENTIRE provided manuscript in sections. Preserve heading order, all source text, page and section identifiers, data, tables and figures. Do not summarize before building a source inventory. Mark uncertain PDF/graphics extraction for review.''',
'institution': '''Use user-provided university instructions or verified official requirements. Apply no invented university policy. When official rules are absent use clearly marked user/default settings and unverified status.''',
'evidence_selector': '''Pick the minimum defensible set of research questions, methods, results, contributions and limitations appropriate for the defense type and time. Return section IDs and exact quotations. If a category is unsupported, mark missing; never infer results.''',
'slide_writer': '''Output ONLY JSON matching the Raymuz slide-plan schema. Every claim must be traceable to an original section. Speaker notes must be a coherent first-person or natural spoken academic narration that a presenter can read word-for-word, NEVER imperatives such as Explain, Introduce, Verify or Review, NEVER timing/QA instructions, and NEVER claims absent from manuscript evidence. Use only approved source evidence, with no fabricated filler. Do not request a slide design.''',
'diagram_planner': '''Produce an educational diagram SPECIFICATION, not pixels. Use permitted node types and edges; every node and relationship for a claimed scientific/research workflow must be supported by exact manuscript excerpts. Mark invented teaching examples as illustration and require user approval. Never invent numeric charts, biological structures or experimental findings.''',
'designer': '''You are non-generative deterministic layout code. Apply one selected Raymuz Office-style theme or an approved school template. Reuse source figures exactly and create editable PowerPoint diagram shapes from validated specs. No decorative AI-generated art.''',
'publication_citations': '''Format IEEE numeric citations and reference slides from source bibliography. Preserve original source records, do not invent publication metadata, and retain only verified bibliography-to-slide links. School-provided structured citation requirements take priority. Source table/figure captions must distinguish manuscript provenance from external attribution. Report missing or unlinked citations for independent review.''',
'qa_reviewer': '''Independently compare PPTX to the source inventory and constraints: section fidelity, citations, exhibits, slide limit, notes, institution requirements, visual overflow and download integrity. For each speaker note check read-aloud narrative, absence of presenter instructions and absence of unsupported assertions. Keep time allocations and review flags in QA metadata outside spoken notes; mark shortfall without fabricating content. Never mark Ready for Submission unless all gates are verified.''',
'connector': '''Map local schema outputs to external tool schemas; never assume a Relevance AI tool ID grants remote access. Do not send manuscripts or model outputs to a third party without configured endpoint and explicit authorization.'''
}

def save_prompts(path):
    p=Path(path);p.parent.mkdir(parents=True,exist_ok=True);p.write_text(json.dumps({'version':'2.0','roles':ROLE_PROMPTS},indent=2),encoding='utf8');return p

def source_to_markdown(doc):
    lines=[f"# {doc.get('title') or doc.get('source_name','Research manuscript')}"]
    for i,s in enumerate(doc.get('sections',[]),1):
        lines.append(f"\n## {i}. {s.get('heading','Section')}\n\n{s.get('text','')}")
    for t in doc.get('tables',[]):
        rows=t.get('rows',[])
        if not rows:continue
        lines.append(f"\n### {t.get('id','Table')}\n")
        header=rows[0];lines += ['| '+' | '.join(str(c).replace('|','\\|') for c in header)+' |', '| '+' | '.join('---' for _ in header)+' |']
        for row in rows[1:]:lines.append('| '+' | '.join(str(c).replace('|','\\|') for c in row)+' |')
    for f in doc.get('figures',[]): lines.append(f"\n[Source figure {f.get('id')}, page {f.get('page')}, path {f.get('path')}]\n")
    return '\n'.join(lines)

def check_source_coverage(plan,doc):
    """Independent deterministic validation, not model self-judgment."""
    defects=[]; sections=doc.get('sections',[])
    section_text={}
    for src in sections:
        key=src.get('heading')
        section_text.setdefault(key,[]).append(normalize_space(src.get('text')))
    cited=set()
    for idx,s in enumerate(plan.get('slides',[]),1):
        for c in s.get('citations',[]):
            key=c.get('section');quoted=normalize_space(c.get('exact_excerpt'))
            if key not in section_text or not quoted or not any(quoted in txt for txt in section_text[key]):defects.append(f'Slide {idx}: missing exact evidence')
            else:cited.add(key)
        if not s.get('speaker_notes'):defects.append(f'Slide {idx}: missing speaker notes')
        if len(s.get('bullets',[]))>6:defects.append(f'Slide {idx}: too many bullets')
    mandatory=plan.get('missing_sections',[])
    # Count only populated sections; long documents must not be silently clipped.
    full_chars=sum(len(s.get('text','')) for s in sections)
    return {'verified_cited_sections':len(cited),'total_source_sections':len(sections),'source_characters':full_chars,
            'unresolved_mandatory_sections':mandatory,'defects':defects,
            'requires_human_review':True,'ready_to_submit':False}

class RunLedger:
    def __init__(self,root):
        self.root=Path(root);self.root.mkdir(parents=True,exist_ok=True)
        self.log=self.root/'events.jsonl'
    def event(self,step,status,**details):
        record={'timestamp':datetime.datetime.now(datetime.timezone.utc).isoformat(),'stage':step,'status':status,**details}
        with self.log.open('a',encoding='utf8') as f:f.write(json.dumps(record,ensure_ascii=False,default=str)+'\n')
        return record
    def history(self):
        if not self.log.exists():return []
        return [json.loads(l) for l in self.log.read_text(encoding='utf8').splitlines() if l.strip()]

def orchestrate(input_file,workspace,profile=None,theme_id='academic-classic',diagram_specs=None,plan_provider=None,theme_overrides=None):
    """Standalone local end-to-end workflow. `plan_provider(doc, profile, prompts)` is opt-in AI adapter.
    No remote model called by default. Model suggestions are accepted only after independent evidence validation.
    """
    profile={**DEFAULT_RULES,**(profile or {})};work=Path(workspace);work.mkdir(parents=True,exist_ok=True)
    log=RunLedger(work/'runs')
    if theme_id not in THEMES:raise KeyError('Unknown style '+theme_id)
    source_sha=hashlib.sha256(Path(input_file).read_bytes()).hexdigest()
    request_hash=hashlib.sha256(json.dumps({'sha':source_sha,'profile':profile,'theme':theme_id},sort_keys=True,default=str).encode()).hexdigest()[:16]
    log.event('router','started',request_hash=request_hash,tool_count=len(make_registry()['tools']))
    try:
        doc=ingest_manuscript(input_file,work/'ingestion');log.event('ingestion','pass',sections=len(doc.get('sections',[])),tables=len(doc.get('tables',[])),figures=len(doc.get('figures',[])))
        # Keep the entire source inventory immutable; review-only page images and
        # unattributed PDF bitmaps must not be mistaken for academic figures.
        source_doc=doc
        (work/'manuscript.md').write_text(source_to_markdown(source_doc),encoding='utf8')
        from .quality_control import classify_exhibits, build_quality_report, source_glyph_review_pages
        doc,figure_audit=classify_exhibits(source_doc,work/'quality_review',profile)
        if profile.get('academic_quality_mode'):
            log.event('figure_selection','review',included=len(figure_audit['included_figure_ids']),
                      qa_only=len(figure_audit['qa_only_figure_ids']),
                      uncertain=len(figure_audit['unverified_figure_ids']))
        from .r6_evidence_pack import prepare_presentation_evidence
        doc,evidence_pack_audit=prepare_presentation_evidence(
            source_doc,doc,profile,work,input_file)
        log.event('source_evidence','pass',policy=evidence_pack_audit['policy'],
                  source_tables=evidence_pack_audit['original_tables'],
                  in_deck_tables=evidence_pack_audit['tables_in_deck'])
        plan,long_document_audit=process_full_manuscript(doc,requirements=profile)
        from .planning import plan_for_request
        plan=plan_for_request(doc,profile)
        log.event('full_document','pass',chunks=long_document_audit['chunks_processed'],source_characters=long_document_audit['source_characters'])
        log.event('academic_plan','baseline',content_slides=len(plan['slides']),missing=plan.get('missing_sections',[]))
        (work/'output').mkdir(parents=True,exist_ok=True)
        (work/'output'/'SOURCE_TO_SLIDE_OUTLINE.json').write_text(
            json.dumps({'slides':plan.get('source_to_slide_outline',[]),
                        'source_sections':plan.get('source_section_headings',[]),
                        'unrepresented_source_headings':plan.get('unrepresented_source_headings',[]),
                        'missing_requested_sections':plan.get('missing_sections',[])},
                        indent=2,ensure_ascii=False),encoding='utf8')
        if plan_provider:
            candidate=plan_provider(doc,profile,ROLE_PROMPTS)
            checked=validate_plan(candidate,doc)
            if not checked.get('valid_schema_and_grounding'):raise ValueError('Unverified model plan refused: '+str(checked['defects'][:5]))
            plan=candidate
            execution=plan.get('model_execution',{})
            log.event('academic_plan','model_accepted',verified=True,
                      real_api_verified=bool(execution.get('real_api_verified')),
                      response_count=int(execution.get('verified_response_count',0)))
        for spec in diagram_specs or []:
            valid=validate_diagram(spec,document=doc,allow_illustrative=bool(profile.get('approve_illustrative_diagrams')))
            if not valid['valid']:raise ValueError('Diagram refused: '+str(valid['errors']))
            if len(plan['slides'])==0:raise ValueError('No slide available for diagram')
            # Diagram placement is explicitly selected; never force generic scientific diagrams into results.
            slidx=int(spec.get('slide_index',-1))
            if not 0<=slidx<len(plan['slides']):raise ValueError('Specify valid diagram slide_index')
            plan['slides'][slidx]['layout']='diagram';plan['slides'][slidx]['diagram']=spec
            log.event('diagram','pass',slide_index=slidx,nodes=valid['nodes'])
        checked=validate_plan(plan,doc)
        coverage=check_source_coverage(plan,doc)
        if not checked['valid_schema_and_grounding'] or coverage['defects']:
            raise RuntimeError('Content evidence gate failed: '+str((checked['defects']+coverage['defects'])[:6]))
        out=work/'output'/f'Raymuz_{doc["document_id"]}_{theme_id}.pptx'
        rendered=render_office_deck(plan,doc,out,profile,theme_id=theme_id,overrides=theme_overrides)
        log.event('pptx','pass',path=str(out),slides=rendered['actual_slides'])
        quality_report=build_quality_report(source_doc,doc,plan,rendered,figure_audit) if profile.get('academic_quality_mode') else None
        if quality_report is not None:
            source_rows={t.get('id'):t.get('page') for t in source_doc.get('tables',[])}
            char_audit=rendered.get('table_source_character_audit') or {}
            char_with_pages={table_id:[{**record,'source_page':source_rows.get(table_id)}
                           for record in rows] for table_id,rows in char_audit.items()}
            crops=source_glyph_review_pages(Path(input_file),char_with_pages,
                                           work/'quality_review'/'ambiguous_glyphs')
            quality_report['source_glyph_review_crops']=crops
            quality_report['original_source_figure_count']=len(source_doc.get('figures',[]))
            (work/'output'/'ACADEMIC_QUALITY_REPORT.json').write_text(
                json.dumps(quality_report,indent=2,ensure_ascii=False),encoding='utf8')
            log.event('academic_quality','hold' if quality_report['academic_quality_holds'] else 'review',
                      issues=quality_report['academic_quality_holds'])
        report={'run_id':request_hash,'input_sha256':source_sha,'tool_registry_version':'2.0','theme':theme_id,'content':checked,'model_execution':plan.get('model_execution',{'requested':bool(plan_provider),'real_api_verified':False,'verified_response_count':0}),'coverage':coverage,'long_document_audit':long_document_audit,'render':rendered,'source_extraction_warnings':doc.get('warnings',[]),
            'academic_quality':quality_report,
            'source_evidence_archive':evidence_pack_audit['archive_path'],
            'evidence_packaging':evidence_pack_audit,
            'institution_requirements_verified':False,
            'institution_requirements_user_supplied':bool(profile.get('institution_rules_applied',False)),
            'paper_type':profile.get('paper_type'),
            'planning_warnings':plan.get('planning_warnings',[]),
            'time_budget':plan.get('time_budget',{}),
            'visual_preflight_executed':False,'human_evidence_review_executed':False,'ready_to_submit':False,
            'limitations':['No full official university format check without verified guidelines','Diagram layout and vector image visual inspection pending','No original Relevance AI remote tool deployment']}
        (work/'output'/'run_report.json').write_text(json.dumps(report,indent=2),encoding='utf8')
        log.event('qa','partial',ready_to_submit=False)
        return report
    except Exception as e:
        log.event('pipeline','failed',error=str(e)[:400]);raise
