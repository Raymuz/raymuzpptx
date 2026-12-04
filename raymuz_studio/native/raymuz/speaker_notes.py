"""Evidence-grounded, presenter-readable speaker notes.

The baseline is deterministic and extractive: it DOES NOT invent facts to match a
requested speaking duration. A fine-tuned narrator can be connected later only
with its own citation-grounding and note-quality acceptance gates.
"""
from __future__ import annotations
import re
from .core import normalize_space, split_sentences

_INSTRUCTION_PREFIXES = (
    'explain ', 'introduce ', 'verify ', 'review ', 'continue this ',
    'check ', 'original manuscript exhibit ', 'estimated speaking time:',
    'source verification required', 'original bibliography entries transcribed'
)


def is_instructional(text):
    """Reject old implementation's presenter commands, not source quotations."""
    bits = [x.strip().casefold() for x in re.split(r'[\n]+', str(text or '')) if x.strip()]
    return any(any(x.startswith(p) for p in _INSTRUCTION_PREFIXES) for x in bits)


def _sentence(text):
    text = normalize_space(text)
    if not text: return ''
    if text[-1] not in '.?!': text += '.'
    return text


def _uniq(seq):
    seen=set(); result=[]
    for s in seq:
        s=_sentence(s)
        if not s or s.casefold() in seen: continue
        seen.add(s.casefold());result.append(s)
    return result


def cover_narrative(profile, doc=None):
    title = normalize_space(profile.get('title') or (doc or {}).get('title') or 'my academic work')
    author = normalize_space(profile.get('author'))
    inst = normalize_space(profile.get('institution'))
    if author:
        base=f'Hello. My name is {author}, and today I am presenting {title}.'
    else:
        base=f'Hello. Today I am presenting {title}.'
    if inst and inst.casefold() not in {'demo university (fictional)', 'institution not specified'}:
        base += f' This presentation is prepared for {inst}.'
    return base


_OPENINGS = (
    ('introduction', 'I will begin by setting out the context for this work.'),
    ('research problem', 'The problem at the center of this research is the following.'),
    ('research question', 'The research question guiding this work is as follows.'),
    ('research gap', 'The gap addressed by this research is as follows.'),
    ('methodology', 'I will now describe the method used in this work.'),
    ('research approach', 'I will now describe the research approach.'),
    ('results', 'Turning to the results, these are the findings reported in the manuscript.'),
    ('discussion', 'The discussion brings together the following points from the research.'),
    ('original contribution', 'The original contribution of this work is described as follows.'),
    ('conclusion', 'To conclude, I will summarize the main points established in this work.'),
    ('references', 'The references shown here are reproduced from the source document.'),
)


def _section_sentences(slide, doc):
    """Use cited source sections, never unrelated manuscript chapters."""
    citations=slide.get('citations') or []
    byheading={}
    for section in (doc or {}).get('sections',[]):
        byheading.setdefault(str(section.get('heading','')),[]).append(section)
    extras=[]
    for c in citations:
        for source in byheading.get(str(c.get('section','')),[]):
            source_text=source.get('text') or ''
            for s in split_sentences(source_text):
                extras.append(s)
    return _uniq(extras)


def narrate_slide(slide, doc=None, max_words=240):
    """Build a short, coherent spoken narrative using only cited/source text.

    `max_words` prevents runaway scripts. It is a ceiling, NOT a requirement:
    when the source is short, no padding or made-up explanations are added.
    """
    title = normalize_space(slide.get('title','')).casefold()
    opening=next((phrase for key,phrase in _OPENINGS if key in title),
                 'I will now turn to this part of the presentation.')
    if slide.get('academic_quality_evidence'):
        from .narration_quality import vetted_speech
        return vetted_speech(slide, doc, max_words, opening)
    bullets = _uniq(slide.get('bullets') or [])
    cited = _uniq(c.get('exact_excerpt') for c in slide.get('citations',[]))
    # Retain exact source assertions before adding any extra relevant section text.
    extras=_section_sentences(slide, doc)
    if slide.get('academic_quality_evidence'):
        # Selected claims remain the anchor; do not reintroduce PDF publisher
        # notices from the surrounding section into the spoken narrative.
        from .academic_relevance import boilerplate_hits, evidence_score
        extras=[e for e in extras if not boilerplate_hits(e) and
                evidence_score(slide.get('title',''),e)>=2]
    material=_uniq(bullets+cited+extras)
    paragraphs=[opening]
    used=0
    for sentence in material:
        count=len(sentence.split())
        if used and used+count>max_words:break
        if count>max_words and not used:
            # Do not truncate a factual sentence mid-assertion.
            paragraphs.append(sentence);used+=count;break
        paragraphs.append(sentence);used+=count
    if not material:
        # This is deliberately noncommittal, not a fabricated factual assertion.
        paragraphs=[f'This slide covers {normalize_space(slide.get("title") or "the next topic")}.']
    diagram=slide.get('diagram') or {}
    if diagram.get('mode')=='evidence' and diagram.get('type')=='workflow':
        nodes=diagram.get('nodes') or []
        ordered=[];usedids=set(); nmap={str(n.get('id')):str(n.get('label')) for n in nodes}
        edges=diagram.get('edges') or []
        if edges:
            first=str(edges[0].get('from'))
            if first in nmap:ordered.append(nmap[first]);usedids.add(first)
            for e in edges:
                end=str(e.get('to'))
                if end in nmap and end not in usedids:ordered.append(nmap[end]);usedids.add(end)
        if len(ordered)>=2:
            paragraphs.append('The workflow shown on this slide moves from '+', through '.join(ordered[:-1])+', and finishes with '+ordered[-1]+'.')
    return ' '.join(paragraphs).strip()


def exhibit_narrative(exhibit, rows=None):
    """Source-grounded exhibit speech; ignore display-only empty columns.

    Source tables may retain blank native PPTX columns to prove round-trip
    fidelity. Do not read those blanks out as column names in presenter notes.
    """
    from .narration_quality import natural_exhibit_note
    if not rows or normalize_space(exhibit.get('caption')):
        return natural_exhibit_note(exhibit,rows)
    identity=normalize_space(exhibit.get('id','this exhibit'))
    if rows:
        header=[normalize_space(x) for x in rows[0]]
        effective=[(i,name) for i,name in enumerate(header) if name]
        intro=f'This appendix presents {identity}, a table from the manuscript.'
        labels=[name for _,name in effective]
        if len(labels)>1:
            intro+=' The displayed columns are '+(', '.join(labels[:-1])+' and '+labels[-1] if len(labels)>1 else labels[0])+'.'
        samples=[]
        for row in rows[1:4]:
            if not row or not normalize_space(row[0]):
                continue
            variable=normalize_space(row[0])
            measures=[]
            for i,name in effective[1:]:
                if i<len(row) and normalize_space(row[i]):
                    measures.append(f'{name} is {normalize_space(row[i])}')
            if measures:
                samples.append(f'For {variable}, '+', and '.join(measures)+'.')
        return ' '.join([intro]+samples)
    section=normalize_space(exhibit.get('section'))
    phrase=f'This appendix shows {identity}, a figure taken from the manuscript.'
    if section and 'unresolved' not in section.casefold():phrase+=f' It appears in the {section} section.'
    return phrase


def note_audit(slides, profile):
    """Store duration shortfalls in a report, never in spoken PPTX notes."""
    speech_rate=130
    records=[]
    for i,item in enumerate(slides,2):
        note=str(item.get('speaker_notes',''))
        words=len(note.split())
        allocated=float(item.get('estimated_minutes') or 0)
        approx=round(words/speech_rate,2)
        is_reference=bool(re.match(r'^references(?:\b|\s|\()',str(item.get('title','')),re.I))
        records.append({'slide_number':i,'words':words,
                        'approx_spoken_minutes':approx,
                        'allocated_minutes':allocated,
                        'short_for_allocated_time':bool(not is_reference and allocated and approx < allocated*.65),
                        'reference_slide_not_allocated_full_content_timing':is_reference,
                        'instructional_language':is_instructional(note)})
    from .narration_quality import quality_flags
    for item,record in zip(slides,records):
        record['quality_flags']=quality_flags(item.get('speaker_notes',''))
    total_spoken=round(sum(x['approx_spoken_minutes'] for x in records),2)
    planned=max(0.,float(profile.get('minutes') or 0)-float(profile.get('q_and_a_minutes') or 0)-.45)
    return {'method':'extractive_narrative_baseline','estimated_wpm':speech_rate,
            'slides':records,'short_for_timing':[x['slide_number'] for x in records if x['short_for_allocated_time']],
            'instructional_slides':[x['slide_number'] for x in records if x['instructional_language']],
            'estimated_total_content_spoken_minutes':total_spoken,
            'target_content_speaking_minutes':round(planned,2),
            'estimated_time_coverage_ratio':round(total_spoken/planned,3) if planned else None,
            'quality_flagged_slides':[x['slide_number'] for x in records if x.get('quality_flags')],
            'spoken_notes_review_required':True}
