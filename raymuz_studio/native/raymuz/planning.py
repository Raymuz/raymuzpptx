"""Academic plan adjustment for requested paper type, slide count and speaking time.
No fabricated slide filler; all text must be supported by source manuscript excerpts.
"""
from __future__ import annotations
from copy import deepcopy
from .core import build_rule_plan, best_sections, split_sentences, normalize_space
from .requirements import RulesConflict

EXTRA_KINDS={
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
        sources=best_sections(doc,topic)
        bullets=[];citations=[]
        if profile.get('academic_quality_mode'):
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
                           'speaker_notes':'','academic_quality_evidence':bool(profile.get('academic_quality_mode'))})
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
    # Linked table continuation pages always count; optional exemption affects
    # ONLY appendix pages, never in-place table continuation slides.
    counted_app=exhibit_budget['linked_table_continuations'] + (
        0 if profile.get('appendix_exempt_from_limit',False)
        else exhibit_budget['appendix_slides'])
    advisory=profile.get('slide_limit_policy')=='advisory' and profile.get('quality_first')
    # An advisory limit must not force removal of source-backed tables, near-illegible
    # typography, or cross-topic merging. Institutional/exact limits remain hard.
    ceiling=400 if advisory else int(profile['max_slides'])
    max_content=ceiling-1-counted_app
    if max_content<0:
        raise RulesConflict(f'Too many source exhibits ({app}) for the permitted presentation size; no data removed.')
    target=profile.get('target_slides')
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
    while len(content)>max_content:
        candidates=[]
        for i in range(len(content)-1):
            merged=content[i].get('bullets',[])+content[i+1].get('bullets',[])
            if ('reference' in content[i]['title'].lower() or 'reference' in content[i+1]['title'].lower()):continue
            if len(merged)<=6 and max((len(x) for x in merged),default=0)<=205:candidates.append((len(merged),i))
        if not candidates:raise RulesConflict(f'{len(content)+1+counted_app} source-supported slides required, but maximum is {profile["max_slides"]}. Increase cap, approve a different appendix policy, or revise content.')
        _,i=min(candidates);content[i:i+2]=[_combine(content[i],content[i+1])]
    actual_physical=1+len(content)+app
    if profile.get('exact_slide_count',False) and target and actual_physical!=target:
        raise RulesConflict(f'Cannot achieve exactly {target} physical slides with the selected evidence and appendix policy: projected {actual_physical}. Choose the concise 25-slide preset for a preferred target, or choose complete source-evidence mode. Exact compliance requires a generated and inspected {target}-slide presentation.')
    if target and actual_physical!=target:
        result.setdefault('planning_warnings',[]).append(f'Requested approximately {target} slides; generated {actual_physical} source-supported slides including appendix.')
    if advisory and actual_physical>int(profile['max_slides']):
        result.setdefault('planning_warnings',[]).append(
            f'Advisory slide maximum {profile["max_slides"]} exceeded by {actual_physical}; '
            'all original source exhibits retained without squeezing research content.'
        )
    result.setdefault('planning_warnings',[]).extend(profile.get('quality_first_warnings',[]))
    missing=set(result.get('missing_sections',[]))
    for required in profile.get('required_sections',[]):
        if not any(required.lower() in s['title'].lower() for s in content):missing.add(required)
    result['missing_sections']=list(sorted(missing))
    if profile.get('required_sections') and any(req in missing for req in profile['required_sections']):
        missing_required=[req for req in profile['required_sections'] if req in missing]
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
        slide['speaker_notes']=narrate_slide(slide,doc,max_words=min(420,max(100,int(per*145))))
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
    return result

def _references_from_source(doc):
    refs=[]
    for src in doc.get('sections',[]):
        if 'reference' not in src['heading'].lower() and 'bibliograph' not in src['heading'].lower():continue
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
    if not ref_items:raise RulesConflict('References slide requested, but no references or bibliography section was detected. Do not invent citations.')
    for start in range(0,len(ref_items),5):
        chosen=ref_items[start:start+5]
        plan['slides'].append({'title':'References' if start==0 else 'References (continued)',
            'layout':'bullets','bullets':[x for x,_ in chosen],
            'citations':[{'section':s['heading'],'page':s.get('page'),'exact_excerpt':x} for x,s in chosen],
            'speaker_notes':''})
    return plan

def plan_for_request(doc,profile):
    kind=profile.get('kind','thesis')
    if kind=='custom':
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
    plan=_append_reference_slides(plan,doc,profile)
    return fit_plan_to_slides(plan,doc,profile)
