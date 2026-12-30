"""Academic plan adjustment for requested paper type, slide count and speaking time.
No fabricated slide filler; all text must be supported by source manuscript excerpts.
"""
from __future__ import annotations
from copy import deepcopy
from .core import build_rule_plan, best_sections, split_sentences, normalize_space
from .requirements import RulesConflict

EXTRA_KINDS={
 'business': ['Executive Summary', 'Business Context', 'Performance', 'Market Analysis', 'Risks', 'Recommendations', 'Next Steps'],
 'executive': ['Executive Summary', 'Context', 'Key Findings', 'Risks', 'Recommendations', 'Decision', 'Next Steps'],
 'training': ['Learning Objectives', 'Introduction', 'Core Concepts', 'Examples', 'Practice', 'Knowledge Check', 'Summary'],
 'lecture': ['Learning Objectives', 'Overview', 'Core Concepts', 'Examples', 'Discussion', 'Summary'],
 'sales': ['Customer Problem', 'Solution', 'Benefits', 'Evidence', 'Implementation', 'Next Steps'],
 'investor': ['Business Overview', 'Market Opportunity', 'Product', 'Business Model', 'Traction', 'Risks', 'Financial Outlook', 'Funding Request'],
 'project_status': ['Project Overview', 'Objectives', 'Progress', 'Milestones', 'Risks', 'Decisions', 'Next Steps'],
 'conference':['Introduction','Research problem','Research approach','Results','Discussion','Contribution','Conclusion'],
 'capstone':['Introduction','Problem','Requirements','Design','Implementation','Testing','Results','Conclusion'],
 'literature_review':['Introduction','Research problem','Literature / gap','Methodology','Results','Discussion','Research gap','Conclusion'],
 'seminar':['Introduction','Objectives','Background','Methodology','Results','Discussion','Conclusion'],
 'report':['Introduction','Objectives','Methodology','Results','Discussion','Recommendations','Conclusion'],
}

def _make_plan_for_topics(doc,profile,topics):
    """Match requested topics against document headings. Missing topics stay missing."""
    slides=[];missing=[];seen=set();selection_audit=[]
    for topic in topics:
        if isinstance(topic,dict):
            display_title=str(topic.get('title') or '').strip()
            linked=topic.get('sources',[])
            lookup={}
            for section in doc.get('sections',[]):
                lookup.setdefault(normalize_space(section.get('heading','')).casefold(), section)
            sources=[lookup[normalize_space(name).casefold()] for name in linked if normalize_space(name).casefold() in lookup]
            if len(sources)!=len(linked):
                raise RulesConflict('APPROVED_OUTLINE_SOURCE_MISSING: '+display_title)
            topic=display_title
        else:
            sources=best_sections(doc,topic)
        bullets=[];citations=[]
        if profile.get('academic_quality_mode') or profile.get('r9_approved_sections'):
            if profile.get('r9_approved_sections'):
                from .r9_outline import narrative_evidence
                selected, ledger = narrative_evidence(topic,sources,seen,limit=4)
            else:
                from .academic_relevance import select_academic_evidence
                selected, ledger = select_academic_evidence(topic,sources,seen,limit=4)
            selection_audit.append(ledger)
            for item in selected:
                from .narration_quality import display_source_excerpt
                display,display_edits=display_source_excerpt(item['exact_excerpt'])
                bullets.append(display)
                citations.append({'section':item['heading'],'page':item['page'],
                                  'exact_excerpt':item['exact_excerpt'],
                                  'display_only_edits':display_edits})
        else:
            for source in sources:
                sentences=split_sentences(source.get('text')) or [normalize_space(source.get('text'))]
                for sentence in sentences:
                    if len(bullets)>=4:break
                    if not sentence or len(sentence)>205 or sentence.lower() in seen:continue
                    seen.add(sentence.lower());bullets.append(sentence)
                    citations.append({'section':source['heading'],'page':source.get('page'),'exact_excerpt':sentence})
        if bullets:
            slides.append({'title':topic,'layout':'bullets','bullets':bullets,'citations':citations,
                           'speaker_notes':'','academic_quality_evidence':bool(profile.get('academic_quality_mode') or profile.get('r9_approved_sections'))})
        else: missing.append(topic)
    return {'schema_version':'1.0','document_id':doc['document_id'],'requirements':profile,
            'academic_evidence_selection_audit':selection_audit,
            'slides':slides,'missing_sections':missing,
            'source_exhibits':{'tables':[x['id'] for x in doc.get('tables',[])],
                               'figures':[x['id'] for x in doc.get('figures',[])]},
            'generation_method':'extractive-rule-baseline','review_required':True,'ready_to_submit':False}

def estimated_exhibit_slides(doc, profile, slides=None):
    """Count extra physical slides required for source tables and figures.

    Linked exhibit slides replace an existing content slide, so only their
    continuation pages are extra. Unlinked exhibits become appendix slides.
    """
    from .table_pagination import estimated_table_pages
    linked={x.get('exhibit_id') for x in (slides or [])}
    include_all=bool(profile.get('include_all_exhibits',True))
    appendix=0
    linked_extra=0
    for t in doc.get('tables',[]):
        n=estimated_table_pages(t.get('rows',[]),profile.get('aspect_ratio','16:9'))
        if t['id'] in linked:
            linked_extra+=max(0,n-1)
        elif include_all:
            appendix+=n
    if include_all:
        appendix+=sum(f.get('id') not in linked for f in doc.get('figures',[]))
    return {'appendix_slides':appendix,'linked_table_continuations':linked_extra,
            'extra_slides':appendix+linked_extra}


def _combine(a,b):
    return {'title':a['title']+' / '+b['title'],
            'layout':'bullets', 'bullets':a.get('bullets',[])+b.get('bullets',[]),
            'citations':a.get('citations',[])+b.get('citations',[]),
            'speaker_notes':a.get('speaker_notes','')+'\n'+b.get('speaker_notes','')}

def _split(slide):
    b=slide.get('bullets',[]);c=slide.get('citations',[])
    if len(b)<2:return None
    mid=(len(b)+1)//2
    a=deepcopy(slide);z=deepcopy(slide)
    a['bullets']=b[:mid];z['bullets']=b[mid:]
    # Citations are aligned to bullets in deterministic baseline.
    if len(c)==len(b):a['citations']=c[:mid];z['citations']=c[mid:]
    a['speaker_notes']=''
    z['speaker_notes']=''
    a['title']=str(slide['title'])+' (1)';z['title']=str(slide['title'])+' (2)'
    return a,z

def fit_plan_to_slides(plan, doc,profile):
    result=deepcopy(plan)
    from .bullet_fitting import fit_bullets_to_slides
    result['slides'], fit_warnings = fit_bullets_to_slides(
        result['slides'], academic_quality=bool(profile.get('academic_quality_mode')))
    if fit_warnings:
        result.setdefault('planning_warnings',[]).append(
            f'{len(fit_warnings)} oversized manuscript passages were segmented without dropping source text; review slide phrasing and citations.'
        )
        result['source_excerpt_segmentation_audit']=fit_warnings
    content=result['slides']
    exhibit_budget=estimated_exhibit_slides(doc,profile,content)
    app=exhibit_budget['extra_slides']
    if profile.get('r43_budget'):
        from .r9_budget import select
        result['slides']=content=select(content,profile,app)
    # Linked table continuation pages always count; optional exemption affects
    # ONLY appendix pages, never in-place table continuation slides.
    counted_app=exhibit_budget['linked_table_continuations'] + (
        0 if profile.get('appendix_exempt_from_limit',False)
        else exhibit_budget['appendix_slides'])
    advisory=profile.get('slide_limit_policy')=='advisory'
    # No physical slide cap in adaptive mode. The source exhibit inventory,
    # original captions, table cells and references remain authoritative.
    # Explicit mandatory or institutional caps still fail closed.
    max_content=None if advisory else int(profile['max_slides'])-1-counted_app
    if max_content is not None and max_content<0:
        raise RulesConflict(f'Too many source exhibits ({app}) for the explicit mandatory presentation size; no data removed.')
    target=None if profile.get('r9_approved_sections') else profile.get('target_slides')
    if target and not (advisory and not profile.get('exact_slide_count')):
        desired=max(0,int(target)-1-app)  # Target refers to PHYSICAL slides including appendix.
        if desired>max_content and not profile.get('appendix_exempt_from_limit',False):
            raise RulesConflict('Selected target exceeds school slide cap with mandatory exhibits')
        # User-selected approximate target, not a mandate to invent ungrounded content.
        while len(content)>desired:
            candidates=[]
            for i in range(len(content)-1):
                a,b=content[i:i+2]
                combined=a.get('bullets',[])+b.get('bullets',[])
                if ('reference' in a['title'].lower() or 'reference' in b['title'].lower()):continue
                if len(combined)<=6 and max((len(x) for x in combined),default=0)<=205:
                    candidates.append((len(combined),i))
            if not candidates:break
            _,i=min(candidates)
            content[i:i+2]=[_combine(content[i],content[i+1])]
        # In academic-quality mode a *preferred* slide count is never a reason
        # to create a nearly empty one-bullet slide. Split only crowded slides.
        while len(content)<desired:
            min_bullets=5 if profile.get('academic_quality_mode') else 2
            candidates=[(-len(sl.get('bullets',[])),i) for i,sl in enumerate(content)
                        if len(sl.get('bullets',[]))>=min_bullets and 'reference' not in sl['title'].lower()]
            if not candidates:break
            _,i=min(candidates); parts=_split(content[i]);content[i:i+1]=list(parts)
    while max_content is not None and len(content)>max_content:
        candidates=[]
        for i in range(len(content)-1):
            merged=content[i].get('bullets',[])+content[i+1].get('bullets',[])
            if ('reference' in content[i]['title'].lower() or 'reference' in content[i+1]['title'].lower()):continue
            if len(merged)<=6 and max((len(x) for x in merged),default=0)<=205:candidates.append((len(merged),i))
        if not candidates:raise RulesConflict(f'{len(content)+1+counted_app} source-supported slides required, but maximum is {profile["max_slides"]}. Increase cap, approve a different appendix policy, or revise content.')
        _,i=min(candidates);content[i:i+2]=[_combine(content[i],content[i+1])]
    # R6_EDITORIAL_CONSERVATIVE_SPARSE_COMPACTION
    # Avoid a lone bullet on a mostly empty content slide where a neighboring
    # source-supported text slide can accommodate it. Preserve all exact
    # citation excerpts and both section names. This is NOT invented filler.
    i=0
    while i < len(content) and not profile.get('r9_approved_sections') and not profile.get('complete_source_mode'):
        current=content[i]
        if (len(current.get('bullets',[])) != 1
            or current.get('layout') not in ('bullets',None)
            or current.get('exhibit_id')
            or 'reference' in str(current.get('title','')).lower()):
            i+=1
            continue
        # Prefer the following section; otherwise use the preceding section.
        neighbors=[i+1,i-1]
        merged=False
        for j in neighbors:
            if not 0 <= j < len(content):
                continue
            other=content[j]
            # R6_MAJOR_SECTION_BOUNDARY: protect independent thesis/article
            # chapters even when the preceding slide contains only one claim.
            def _major_chapter(slide):
                name=str(slide.get('title') or '').strip().lower()
                for label,terms in {
                    'introduction': ('introduction','background'),
                    'problem': ('research problem','problem statement'),
                    'objectives': ('objectives','research questions'),
                    'literature': ('literature','research gap'),
                    'methodology': ('methodology','research approach','methods'),
                    'results': ('results','findings','evaluation'),
                    'discussion': ('discussion','interpretation'),
                    'conclusion': ('conclusion','recommendations'),
                }.items():
                    if name in terms:return label
                return None
            major_a=_major_chapter(current)
            major_b=_major_chapter(other)
            if major_a and major_b and major_a != major_b:
                continue
            if (other.get('layout') not in ('bullets',None)
                or other.get('exhibit_id')
                or 'reference' in str(other.get('title','')).lower()):
                continue
            combined_bullets=(current.get('bullets',[])+other.get('bullets',[]))
            if not (2 <= len(combined_bullets) <= 5):
                continue
            if sum(len(str(x)) for x in combined_bullets)>530:
                continue
            lo,hi=sorted((i,j))
            content[lo:hi+1]=[_combine(content[lo],content[hi])]
            result.setdefault('planning_warnings',[]).append(
                'Related source sections with a sparse one-bullet layout were '
                'combined without dropping their original evidence.')
            i=max(0,lo-1)
            merged=True
            break
        if not merged:
            # Do not invent missing research statements to force a bullet count.
            result.setdefault('planning_warnings',[]).append(
                'A one-bullet slide remains because the manuscript did not '
                'provide a compatible, readable neighboring evidence section.')
            i+=1
    actual_physical=1+len(content)+app
    if (not profile.get('r43_budget') and profile.get('r9_approved_sections') and profile.get('exact_slide_count')
        and profile.get('strict_slide_limit') and profile.get('target_slides')
        and actual_physical != int(profile['target_slides'])):
        raise RulesConflict('Approved narrative does not match the mandatory exact slide count; revise the outline or slide policy.')
    if profile.get('exact_slide_count',False) and profile.get('strict_slide_limit',False) and target and actual_physical!=target:
        raise RulesConflict(f'Cannot achieve exactly {target} physical slides with the selected evidence and appendix policy: projected {actual_physical}. Choose the concise 25-slide preset for a preferred target, or choose complete source-evidence mode. Exact compliance requires a generated and inspected {target}-slide presentation.')
    if target and actual_physical!=target:
        result.setdefault('planning_warnings',[]).append(f'Requested approximately {target} slides; generated {actual_physical} source-supported slides including appendix.')
    if advisory and actual_physical>int(profile['max_slides']):
        result.setdefault('planning_warnings',[]).append(
            f'Advisory slide maximum {profile["max_slides"]} exceeded by {actual_physical}; '
            'all original source exhibits retained without squeezing research content.'
        )
    result.setdefault('planning_warnings',[]).extend(profile.get('quality_first_warnings',[]))
    # Do not treat None, empty strings, or literal 'None' as headings.
    missing={str(x).strip() for x in result.get('missing_sections',[])
             if x is not None and str(x).strip() and str(x).strip().lower()!='none'}
    for required in (profile.get('required_sections') or []):
        if required is None or not str(required).strip() or str(required).strip().lower()=='none':
            continue
        required=str(required).strip()
        if not any(required.lower() in s['title'].lower() for s in content):missing.add(required)
    result['missing_sections']=list(sorted(missing))
    if any(str(req).strip() in missing for req in (profile.get('required_sections') or []) if req is not None):
        missing_required=[str(req).strip() for req in (profile.get('required_sections') or []) if req is not None and str(req).strip() in missing]
        mandatory=set(profile.get('institution_required_sections',[]))
        if not profile.get('quality_first') or any(req in mandatory for req in missing_required):
            raise RulesConflict('Required institutional section not present in document: '+', '.join(missing_required))
        result.setdefault('planning_warnings',[]).append(
            'Requested sections not found as source-supported headings: '+', '.join(missing_required)+
            '. No invented research sections were added.'
        )
    q=float(profile.get('q_and_a_minutes',0));available=float(profile['minutes'])-q
    talk_budget=max(.2,available-0.45)
    per=talk_budget/max(1,len(content))
    from .speaker_notes import narrate_slide, note_audit
    for slide in content:
        slide['estimated_minutes']=round(per,2)
        slide['speaker_notes']=slide.get('complete_source_notes') or narrate_slide(slide,doc,max_words=min(420,max(100,int(per*145))))
    # After slide split/merge, recompute IEEE markers from *actual* slide content.
    # Do not carry a marker onto an adjacent slide whose text never cited it.
    if profile.get('citation_style')=='IEEE':
        from .citations import NUM_CITATION
        for slide in content:
            if slide.get('layout')=='references':continue
            actual=[]
            for bullet in slide.get('bullets',[]):
                for m in NUM_CITATION.finditer(str(bullet)):
                    token='['+m.group(1)+']'
                    if token not in actual:actual.append(token)
            slide['ieee_citation_markers']=actual
    result['speaker_note_audit']=note_audit(content,profile)
    result['time_budget']={'total_minutes':profile['minutes'],'q_and_a_minutes':q,
                           'presentation_minutes':available,'cover_minutes':0.45,
                           'content_slide_minutes':round(per,2), 'appendix_default_minutes':0}
    result['estimated_physical_slides']=actual_physical
    result['table_exhibit_budget']=exhibit_budget
    # R6_SOURCE_TO_SLIDE_OUTLINE: no paraphrase, no fabricated claims.
    result['source_to_slide_outline']=[
        {'slide':i+2,'title':str(s.get('title') or ''),
         'bullet_count':len(s.get('bullets') or []),
         'source_sections':list(dict.fromkeys(str(c.get('section') or '')
             for c in (s.get('citations') or []) if c.get('section'))),
         'source_pages':list(dict.fromkeys(c.get('page')
             for c in (s.get('citations') or []) if c.get('page') is not None))}
        for i,s in enumerate(content)]
    result['source_section_headings']=[str(s.get('heading') or '')
        for s in (doc.get('sections') or []) if str(s.get('heading') or '').strip()]
    result['unrepresented_source_headings']=[heading for heading in result['source_section_headings']
        if heading not in {section for item in result['source_to_slide_outline']
                           for section in item['source_sections']}]
    # Unrepresented headings are review evidence, not a blanket rejection:
    # many source subsections are intentionally omitted from an oral defense.
    return result

def _references_from_source(doc):
    from .r7_g8_reference_bridge import recovered_reference_items
    g8_source_records = recovered_reference_items(doc)
    if g8_source_records:
        return g8_source_records
    refs=[]
    for src in doc.get('sections',[]):
        from .r9_outline import is_reference_heading
        if not is_reference_heading(src['heading']):continue
        for line in src['text'].splitlines():
            excerpt=normalize_space(line)
            if not excerpt:continue
            if len(excerpt)>205:
                raise RulesConflict('A source reference exceeds the safe slide line length; review the original reference format or use a template designed for long bibliography entries.')
            refs.append((excerpt,src))
    return refs

def _append_reference_slides(plan,doc,profile):
    if profile.get('citation_style')=='IEEE':
        from .citations import prepare_ieee_plan
        return prepare_ieee_plan(plan,doc,profile)
    if not profile.get('include_references',False):return plan
    ref_items=_references_from_source(doc)
    if not ref_items:
        plan.setdefault('planning_warnings',[]).append('No source bibliography detected; references omitted rather than invented.')
        return plan
    for start in range(0,len(ref_items),5):
        chosen=ref_items[start:start+5]
        plan['slides'].append({'title':'References' if start==0 else 'References (continued)',
            'layout':'bullets','r9_reference_slide':True,'bullets':[x for x,_ in chosen],
            'citations':[{'section':s['heading'],'page':s.get('page'),'exact_excerpt':x} for x,s in chosen],
            'speaker_notes':''})
    return plan

def plan_for_request(doc,profile):
    kind=profile.get('kind','thesis')
    if profile.get('complete_source_mode') or profile.get('r43_budget'):
        from .r9_complete_integrity import complete_plan
        plan=complete_plan(doc,profile)
    elif profile.get('r9_approved_sections'):
        plan=_make_plan_for_topics(doc,profile,profile['r9_approved_sections'])
    elif kind=='custom':
        plan=_make_plan_for_topics(doc,profile,profile.get('custom_sections',[]))
    elif kind=='article' and profile.get('academic_quality_mode'):
        # The article preset previously bypassed the evidence selector because
        # it used core.build_rule_plan, unlike conference and report presets.
        from .core import ACADEMIC_KINDS
        plan=_make_plan_for_topics(doc,profile,ACADEMIC_KINDS['article'])
    elif kind in EXTRA_KINDS:
        plan=_make_plan_for_topics(doc,profile,EXTRA_KINDS[kind])
    else:
        plan=build_rule_plan(doc,profile)
    if profile.get('r9_approved_sections') and plan.get('missing_sections'):
        raise RulesConflict('APPROVED_OUTLINE_EVIDENCE_MISSING: '+', '.join(plan['missing_sections'])+' — update source or remove unsupported sections from the approved outline')
    plan=_append_reference_slides(plan,doc,profile)
    return fit_plan_to_slides(plan,doc,profile)

# R6 SOURCE DEPTH — staged source-grounded expansion

_r6_original_plan_for_request = plan_for_request

def plan_for_request(doc,profile):
    from .r6_source_depth import expand_grounded
    accepted = _r6_original_plan_for_request(doc,profile)
    if profile.get('r43_budget') or profile.get('complete_source_mode') or profile.get("r9_approved_sections"):
        # Approved GPT/user narrative is authoritative; never append unrelated source slides.
        return accepted
    return expand_grounded(accepted,doc,profile)
