"""Expand an accepted presentation outline only with exact manuscript-supported passages.
This operates AFTER existing source, citation, institution, and exhibit planning.
No AI inference and no manufactured slide content. It never enforces an advisory target as a minimum.
"""
from __future__ import annotations
import re, math
from copy import deepcopy

def _sentences(value):
    raw=re.split(r'(?<=[.!?])\s+|\n+',str(value or ''))
    return [' '.join(s.split()) for s in raw if len(s.split())>=8 and 45<=len(' '.join(s.split()))<=230]

def expand_grounded(plan, doc, profile):
    result=deepcopy(plan)
    original=result.get('slides',[])
    if not original:return result
    mode='strict' if profile.get('slide_limit_policy')=='hard' else ('preferred' if profile.get('target_slides') else 'adaptive')
    minutes=max(1,float(profile.get('minutes') or 20)-float(profile.get('q_and_a_minutes') or 0))
    # Speaker-time budget is a ceiling on useful presentation density, NOT a mandate to fill slides.
    duration_ceiling=max(4,int(math.ceil(minutes/1.35)))
    preferred=profile.get('target_slides')
    aim=min(duration_ceiling,max(1,int(preferred))) if preferred else duration_ceiling
    # Physical cover and any mandatory source exhibits have already been accounted for by the original planner.
    noncontent=max(1,int(result.get('estimated_physical_slides',1+len(original)))-len(original))
    allowed=max(0,aim-noncontent)
    if mode=='strict':
        allowed=min(allowed,max(0,int(profile['max_slides'])-noncontent))
    # Give users a clear audit of *why* a target might not be met.
    if allowed<=len(original):
        result['r6_depth_audit']={'mode':mode,'requested_target':preferred,'existing_content':len(original),
            'expanded_content':len(original),'reason':'No additional source-supported slides required by selected policy'}
        return result
    remaining=allowed-len(original)
    used={str(c.get('exact_excerpt','')).casefold() for s in original for c in s.get('citations',[]) if c.get('exact_excerpt')}
    slide_titles={str(s.get('title','')).casefold() for s in original}
    supplements=[]
    # Prefer expansion of individual document sections that already have a cited connection to a slide.
    for source in doc.get('sections',[]):
        heading=str(source.get('heading') or '').strip()
        if not heading or any(w in heading.casefold() for w in ('reference','bibliograph','appendix','table of contents')):
            continue
        source_text=str(source.get('text') or '')
        potential=[]
        for sentence in _sentences(source_text):
            key=sentence.casefold()
            if key not in used and key not in {x.casefold() for x in potential}:
                potential.append(sentence)
        # Never make a one-bullet slide just to inflate the count.
        groups=[]
        while len(potential)>=2:
            size= min(4,len(potential))
            if len(potential)-size==1:size-=1
            if size<2:break
            groups.append(potential[:size]);potential=potential[size:]
        for group in groups:
            if not remaining:break
            title=f'{heading} — Evidence and detail'
            slide={'title':title,'layout':'bullets','bullets':list(group),
                'citations':[{'section':heading,'page':source.get('page'),'exact_excerpt':x} for x in group],
                'speaker_notes':'','academic_quality_evidence':bool(profile.get('academic_quality_mode'))}
            supplements.append((heading,slide))
            used.update(s.casefold() for s in group)
            remaining-=1
        if not remaining:break
    # Place continuation slides next to their natural sections, NOT in an unsorted appendix.
    assembled=list(original)
    for heading,slide in supplements:
        key=heading.casefold()
        positions=[i for i,s in enumerate(assembled) if key in str(s.get('title','')).casefold()]
        if positions:assembled.insert(positions[-1]+1,slide)
        else:assembled.append(slide)
    if supplements:
        from .speaker_notes import narrate_slide,note_audit
        for s in assembled:
            if not s.get('speaker_notes'):
                s['speaker_notes']=narrate_slide(s,doc,max_words=220)
        result['speaker_note_audit']=note_audit(assembled,profile)
    result['slides']=assembled
    result['estimated_physical_slides']=noncontent+len(assembled)
    result['r6_depth_audit']={'mode':mode,'requested_target':preferred,'duration_minutes':minutes,
        'existing_content':len(original),'additional_source_grounded_slides':len(supplements),
        'expanded_content':len(assembled),'estimated_physical_slides':noncontent+len(assembled),
        'target_met':bool(preferred and noncontent+len(assembled)==int(preferred)),
        'source_padded':False}
    if preferred and noncontent+len(assembled)<int(preferred):
        result.setdefault('planning_warnings',[]).append(
            f'Preferred target {preferred}: {noncontent+len(assembled)} slides supported by available passages, '
            'section structure, and duration. The target is not an exact-count requirement.')
    return result
