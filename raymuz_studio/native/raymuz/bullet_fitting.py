"""Source-faithful bullet segmentation for non-AI PowerPoint rendering.

Does not summarize, replace, or drop the original manuscript assertions.
Every emitted segment is an unmodified sequence of source words; full excerpts
remain in the citations and the speaker-note evidence channel.
"""
from __future__ import annotations
from copy import deepcopy
from .core import normalize_space

MAX_CHARS=205
MAX_ROWS=5

class BulletFitConflict(ValueError):
    pass


def split_long_bullet(sentence, max_chars=MAX_CHARS):
    raw=normalize_space(sentence)
    if not raw: return []
    if len(raw)<=max_chars:return [raw]
    tokens=raw.split(' ')
    if any(len(word)>max_chars for word in tokens):
        raise BulletFitConflict('Cannot split a source token longer than the slide limit without altering it; review the manuscript')
    # Prefer a complete clause to arbitrary line breaks whenever possible.
    chunks=[];remaining=tokens
    while remaining:
        consumed=[];size=0
        for word in remaining:
            n=len(word)+(1 if consumed else 0)
            if size+n>max_chars:break
            consumed.append(word);size+=n
        if not consumed:raise BulletFitConflict('No valid word boundary for source-preserving split')
        if len(consumed)<len(remaining):
            punctuation=[i+1 for i,w in enumerate(consumed) if w.rstrip('\"\'()[]').endswith(('.',',',';',':','?','!','—'))]
            preferred=[j for j in punctuation if j>=max(1,len(consumed)//2)]
            if preferred:consumed=consumed[:preferred[-1]]
        chunks.append(' '.join(consumed))
        remaining=remaining[len(consumed):]
    if ' '.join(chunks)!=raw:
        raise BulletFitConflict('Internal source preservation test failed')
    return chunks


def _academic_chunks(bullets, max_chars=340, max_rows=4, max_total=700):
    """Balance complete, source-attributed claims without breaking sentences."""
    for item in bullets:
        if len(normalize_space(item))>max_chars:
            raise BulletFitConflict(
                'ACADEMIC_SOURCE_CLAIM_OVERFLOW_HOLD: whole claim must be reflowed or editorially summarized from the source')
    n=len(bullets)
    if not n:return []
    # Minimal number of slides, then balanced visual load. No empty filler,
    # no forced target count and no mid-sentence continuation.
    dp={n:(0,0,[])}
    for i in range(n-1,-1,-1):
        options=[]
        for j in range(i+1,min(n,i+max_rows)+1):
            size=sum(len(normalize_space(b)) for b in bullets[i:j])
            if size>max_total and j>i+1:break
            if size>max_total:continue
            tail=dp.get(j)
            if not tail:continue
            pages=1+tail[0]
            singleton=(j-i==1 and n>1)
            penalty=tail[1]+(220 if singleton else 0)+abs(size-480)//6
            options.append((pages,penalty,[(i,j)]+tail[2]))
        if not options:
            raise BulletFitConflict('ACADEMIC_LAYOUT_HOLD: no supported complete-claim layout')
        dp[i]=min(options,key=lambda x:(x[0],x[1]))
    return dp[0][2]


def fit_bullets_to_slides(slides, max_chars=MAX_CHARS, max_rows=MAX_ROWS, academic_quality=False):
    """Expand oversized source excerpts and split busy content slides.

    Keeps exact_excerpt in evidence links; does not format IEEE reference slides
    or modify diagram-only content. Structured warnings mandate human review.
    """
    result=[];warnings=[]
    for position,original in enumerate(slides,1):
        slide=deepcopy(original)
        if slide.get('layout') in ('references','diagram') or not slide.get('bullets'):
            result.append(slide);continue
        original_bullets=list(slide.get('bullets',[]))
        cites=list(slide.get('citations',[]))
        if academic_quality and slide.get('academic_quality_evidence'):
            original_bullets=[normalize_space(b) for b in original_bullets if normalize_space(b)]
            chunks=_academic_chunks(original_bullets)
            for ci,(start,end) in enumerate(chunks):
                chunk=deepcopy(slide)
                chunk['bullets']=original_bullets[start:end]
                if cites:chunk['citations']=deepcopy(cites[start:end])
                if len(chunks)>1:
                    chunk['title']=f"{slide.get('title','Section')} ({ci+1}/{len(chunks)})"
                    chunk['speaker_notes']=''
                result.append(chunk)
            if len(chunks)>1:
                warnings.append({'slide_title':slide.get('title',''),
                                 'reason':'ADAPTIVE_COMPLETE_CLAIM_PAGINATION',
                                 'parts':len(chunks),'review_required':True})
            continue
        if slide.get('source_sentence_rows'):
            result.append(slide);continue
        fragments=[];sources=[]
        for idx,bullet in enumerate(original_bullets):
            from .r9_flow import pieces as split_claim
            pieces=split_claim(bullet,max(340,max_chars))
            if len(pieces)>1:
                warnings.append({'slide_title':slide.get('title',''),
                                 'bullet_index':idx+1,
                                 'original_characters':len(normalize_space(bullet)),
                                 'pieces':len(pieces),
                                 'review_required':True,
                                 'reason':'SOURCE_EXCERPT_SPLIT_FOR_SLIDE_LAYOUT'})
            for part in pieces:
                fragments.append(part)
                # Preserve full original source evidence; never assert that a
                # fragment is an independent research finding.
                sources.append(deepcopy(cites[idx]) if idx<len(cites) else None)
        if not fragments:
            result.append(slide);continue
        total=(len(fragments)+max_rows-1)//max_rows
        for chunk_index,start in enumerate(range(0,len(fragments),max_rows)):
            chunk=deepcopy(slide)
            chunk['bullets']=fragments[start:start+max_rows]
            if cites:
                chunk['citations']=[v for v in sources[start:start+max_rows] if v is not None]
            if total>1:
                chunk['title']=f"{slide.get('title','Section')} ({chunk_index+1}/{total})"
                chunk['speaker_notes']=''
            result.append(chunk)
    return result,warnings
