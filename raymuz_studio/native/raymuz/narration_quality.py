"""Conservative, source-grounded narration for academic Raymuz slides.

The text selected for display is the sole claim source. Full manuscript sections
are NOT appended to academic speaker notes, because PDF layouts can interleave
research text and publication front matter. Source inventory is never edited.
"""
from __future__ import annotations
import re
from .core import normalize_space
from .academic_relevance import boilerplate_hits, evidence_score
from . import academic_relevance as _source_relevance

# Use the native implementation when available. Otherwise use the later,
# conservative display-only implementation locally within narration_quality.
# Neither fallback changes extracted source content or source citation records.
_COLLISION_PATTERNS = (
    r'\bstudents?\s+(?:improvement|development)\s+grant\b',
    r'\bgrant\s*\([^)]{2,20}\)\s+from\s+the\s+office\b',
    r'\bonline\s+supplemental\s+access\s+article\s+distributed\b',
    r'\bstudy\s+first\s+improve\s+data\s+literacy\s+education\s*:\s*evidence\s+from\b',
    r'\b(?:source|reference)\s+page\s+(?:header|footer)\b',
)


def extraction_collision_flags(value):
    native = getattr(_source_relevance, 'extraction_collision_flags', None)
    if callable(native):
        return native(value)
    return [pattern for pattern in _COLLISION_PATTERNS
            if re.search(pattern, normalize_space(value), re.I)]


def display_source_excerpt(value):
    native = getattr(_source_relevance, 'display_source_excerpt', None)
    if callable(native):
        return native(value)
    source = normalize_space(value)
    edits = []
    protected = {
        'pre', 'post', 'co', 'non', 'double', 'within', 'self', 'real',
        'time', 'cost', 'source', 'student', 'data', 'evidence', 'control',
        'web', 'multi', 'cross', 'high', 'low', 'online', 'in', 'intra',
        'inter', 'under', 'over'
    }
    suffixes = ('tion', 'tions', 'sion', 'sions', 'ment', 'ments',
                'eracy', 'ductory', 'ence', 'ences', 'tory', 'tories',
                'ity', 'ities', 'ing', 'ently')
    def repair(match):
        left, right = match.group(1), match.group(2)
        if left.lower() in protected:
            return match.group(0)
        if any(right.startswith(suffix) for suffix in suffixes):
            joined = left + right
            edits.append({'source': match.group(0), 'display': joined,
                          'reason': 'VISIBLE_PDF_LINEWRAP_HYPHEN'})
            return joined
        return match.group(0)
    fixed = re.sub(r'\b([A-Za-z]{3,})-\s+([a-z]{2,})\b', repair, source)
    # Conservative additions for unambiguous PDF line-wrap vocabulary.
    # Preserve the exact source in citations and log every display-only edit.
    verified_common_pairs = {'com- mon':'common', 'pro- vide':'provide',
                             'con- cepts':'concepts'}
    # Match only confirmed PDF line-wrap pairs seen on the real article. This
    # changes presentation text only, never archived exact_excerpt or citations.
    verified_common_pairs.update({
        'ful- fill': 'fulfill',
        'empiri- cal': 'empirical',
        'compli- ance': 'compliance',
        'spe- cific': 'specific',
    })
    for broken,whole in verified_common_pairs.items():
        pattern=re.compile(r'\b'+re.escape(broken).replace(r'\ ',r'\s+')+r'\b',re.I)
        for old in pattern.findall(fixed):
            edits.append({'source':old,'display':whole,
                          'reason':'CONSERVATIVE_PDF_WORD_WRAP_DISPLAY_ONLY'})
        fixed=pattern.sub(whole,fixed)
    return fixed, edits


META_RE = re.compile(r'(?i)(?:\bOPEN\s+ACCESS\b|\bCitation\s*:\s*[^.]+|\bFunding\s*:\s*|\bCopyright\s*:\s*|\bcompeting\s+interests\s*:)')
EXHIBIT_HEADING = re.compile(r'(?i)^\s*(?:(?:Fig(?:ure)?|Table)\s*\d+\b|Plot\s+shows\b|Coefficient\s+plot\b)')
SPLIT_WORDS = {
    'con- tent':'content', 'mod- ules':'modules', 'empiri- cal':'empirical',
    'Mathemat- ics':'Mathematics', 'com- pliance':'compliance',
    'under- represented':'underrepresented', 'differ- ential':'differential',
    'stu- dents':'students'
}

def clean_spoken_excerpt(source):
    """Display-only cleanup; never mutates source exact_excerpt or citation."""
    value,_=display_source_excerpt(source)
    for broken,fixed in SPLIT_WORDS.items():
        value=re.sub(re.escape(broken),fixed,value,flags=re.I)
    value=re.sub(r'\bthat\s+that\b','that',value,flags=re.I)
    return normalize_space(value)

def unsuitable_for_speech(source):
    text=normalize_space(source)
    short_uninformative=(len(text.split())<5 and not re.search(r'\b\d+(?:\.\d+)?\b',text))
    return bool(boilerplate_hits(text) or extraction_collision_flags(text) or META_RE.search(text)
                or EXHIBIT_HEADING.search(text) or short_uninformative)

def vetted_speech(slide, doc, max_words, opening):
    """Restrict academic notes to slide-selected claims; rank for topic relevance.

    Never append section-wide spillover, derive missing numerical results, or
    inflate notes to meet a timing target. Flagging inadequate source excerpts
    remains the quality audit's responsibility.
    """
    title=normalize_space(slide.get('title',''))
    # Display bullets were produced from source citations before rendering.
    candidates=list(slide.get('bullets') or [])
    if not candidates:
        candidates=[c.get('exact_excerpt','') for c in slide.get('citations',[])]
    accepted=[];seen=set()
    for order,raw in enumerate(candidates):
        raw=normalize_space(raw)
        if not raw or unsuitable_for_speech(raw):continue
        clean=clean_spoken_excerpt(raw)
        if unsuitable_for_speech(clean):continue
        key=clean.casefold()
        if key in seen:continue
        seen.add(key)
        accepted.append((evidence_score(title,clean),order,clean))
    # For an introduction, prevent technical grading/control details from
    # obscuring the actual study context where higher-scoring material exists.
    accepted.sort(key=lambda x:(-x[0],x[1]))
    budget=max(25,int(max_words or 240))
    chosen=[];total=0
    for score,order,text in accepted:
        words=len(text.split())
        if chosen and total+words>budget:continue
        if not chosen and words>budget:
            # Don't split or truncate a factual claim mid-statement.
            chosen.append((order,text));break
        chosen.append((order,text));total+=words
        if len(chosen)>=4:break
    if not chosen:
        return ('The source material for this slide requires editorial review before it can be presented accurately.')
    if not opening or opening=='I will now turn to this part of the presentation.':
        opening='The manuscript presents the following evidence.'
    # Relevance determines which statements are included; restore the original
    # slide order for natural spoken progression. Each claim is a full sentence.
    chosen.sort(key=lambda pair: pair[0])
    sentences=[text if text.endswith(('.', '?', '!')) else text+'.' for _,text in chosen]
    return ' '.join([opening]+sentences)

def natural_exhibit_note(exhibit, rows=None):
    caption=clean_spoken_excerpt(exhibit.get('caption') or '')
    match=re.match(r'(?i)^\s*(Table|Fig(?:ure)?)\s*(\d+)',caption)
    label=(('Table ' if match.group(1).lower()=='table' else 'Figure ')+match.group(2)) if match else None
    if rows:
        intro=(label or 'This table')+' presents data from the manuscript.'
        header=[normalize_space(c) for c in rows[0]] if rows else []
        used=[(i,lab) for i,lab in enumerate(header) if lab]
        if not used:return intro
        col={lab.casefold():i for i,lab in used}
        label_i=col.get('variable',0)
        n_i=col.get('n')
        pct_i=col.get('percentage',col.get('perc.'))
        mean_i=col.get('mean')
        data=list(rows[1:])
        if pct_i is not None:
            intro += ' The columns are Variable, N and Percentage.'
            # Keep categorical facts scoped to the header that introduced them.
            # A split table may have multiple groups, e.g. 'Completed one quiz'
            # followed by 'URM Status'. Never relabel the first group's values
            # with the second group's heading.
            groups=[]
            current=None
            for row in data:
                name=normalize_space(row[label_i]) if label_i<len(row) else ''
                pct=normalize_space(row[pct_i]) if pct_i<len(row) else ''
                count=normalize_space(row[n_i]) if n_i is not None and n_i<len(row) else ''
                if not name: continue
                if not pct:
                    current={'name': name, 'facts': []}
                    groups.append(current)
                else:
                    if current is None:
                        current={'name': 'Reported categories', 'facts': []}
                        groups.append(current)
                    current['facts'].append((name,count,pct))
            fragments=[]
            for group in groups:
                if not group['facts']:continue
                labels=[]
                for label,count,pct in group['facts'][:3]:
                    if count:
                        labels.append(f'{count} in the {label} category ({pct})')
                    else:
                        labels.append(f'{label}: {pct}')
                fragments.append('For '+group['name']+', the table reports '+ ' and '.join(labels)+'.')
                if len(fragments)>=2:break
            if fragments:
                return intro+' '+' '.join(fragments)
        if mean_i is not None:
            facts=[]
            for row in data:
                if len(row)<=max(label_i,mean_i):continue
                name=normalize_space(row[label_i]);mean=normalize_space(row[mean_i])
                if name and mean:
                    n=normalize_space(row[n_i]) if n_i is not None and n_i<len(row) else ''
                    facts.append(f'For {name}, the mean is {mean}'+(f' across {n} observations' if n else '')+'.')
            if facts:return intro+' '+' '.join(facts[:2])
        # Generic fallback for non-Table-3 tables: verified, nonblank native cells.
        facts=[]
        for row in data[:2]:
            if not row:continue
            key=normalize_space(row[0]); vals=[]
            for i,lab in used[1:]:
                if i<len(row) and normalize_space(row[i]):vals.append(f'{lab}: {normalize_space(row[i])}')
            if key and vals:facts.append(f'{key}: '+', '.join(vals)+'.')
        return ' '.join([intro]+facts)
    section=normalize_space(exhibit.get('section') or '')
    if label:
        if caption and len(caption.split())>3:
            return f'{label} is presented with the source caption: {caption}.'
        return f'{label} is reproduced from the manuscript'+(f' {section} section.' if section else '.')
    return 'This research figure is reproduced from the manuscript'+(f' {section} section.' if section else '.')


def quality_flags(text):
    result=[]
    text=str(text or '')
    if META_RE.search(text) or boilerplate_hits(text):result.append('PUBLICATION_METADATA_IN_SPOKEN_SCRIPT')
    if extraction_collision_flags(text):result.append('PDF_COLUMN_COLLISION_IN_SPOKEN_SCRIPT')
    if re.search(r'\b[A-Za-z]{3,}-\s+[a-z]{3,}\b',text):result.append('VISIBLE_PDF_LINEWRAP_IN_SPOKEN_SCRIPT')
    if re.search(r'\b(?:TABLE|FIGURE)_\d{3}\b',text):result.append('INTERNAL_EXHIBIT_ID_SPOKEN')
    return result
