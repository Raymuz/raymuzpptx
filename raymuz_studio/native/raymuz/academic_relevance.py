"""Quality-first, evidence-preserving selection from extracted manuscript passages.

This is not an LLM and never rewrites or invents scientific statements. Selection
is a reversible choice of exact source excerpts. Rejected candidates are audited.
"""
from __future__ import annotations
import re
from .core import split_sentences, normalize_space

# These patterns are *publication-administration* indicators, not manuscript bans.
# Research about copyright or research ethics can override by having no unrelated
# publication boilerplate; final audit retains every original candidate.
BOILERPLATE = (
    r'creative\s+commons\s+(?:attribution|license)',
    r'copyright\s*(?:©|\(c\)|\d{4}|notice:|the\s+authors)',
    r'competing\s+interests',
    r'(?:received|accepted|published)\s*[:\-]?\s*(?:\w+\s+)?\d{1,2}[^.]{0,40}(?:\d{4})?',
    r'funders\s+had\s+no\s+role',r'authors?\s+(?:have\s+)?declared',
    r'corresponding\s+author',r'editor\s*:',r'journal\.pone',
    r'www\.[^\s]+',r'https?://[^\s]+',r'open\s+access\s+article',
    r'(?:approval\s+of\s+the\s+institutional\s+review\s+board|\bIRB\s+protocol\b)',
    r'protocol\s*(?:#|number)\s*\d',
    r'permission\s+to\s+(?:use|reproduce|distribute)',
    r'license\s+(?:which|permits|under|to)',r'competing\s+interest',
    r'(?:vice\s+chancellor|academic\s+affairs\s+office)'
)
TOPIC_TERMS = {
    'Introduction':('study','research','background','context','education','motivation','objective'),
    'Research problem':('problem','challenge','gap','lack','limited','unknown','barrier','need','difficulty','improve'),
    'Research approach':('study','method','design','experiment','random','assigned','data','student','sample','survey','analysis','measure','instrument'),
    'Results':('find','found','result','increase','decrease','effect','significant','estimate','score','grade','outcome','improve','comparison','percent','mean'),
    'Discussion':('suggest','indicate','implication','benefit','explain','discuss','finding','effect','interpretation'),
    'Contribution':('contribution','novel','new','improve','develop','propose','introduce','demonstrate','show','provide'),
    'Conclusion':('conclude','overall','find','finding','suggest','result','improve','demonstrate','implication'),
}
EVIDENCE_CUES=('we find','we found','we show','we demonstrate','we estimate','the results',
               'our results','our findings','the study','this study','we introduce',
               'significantly','increased','decreased','compared with','control group',
               'randomly assigned','pre-registered','sample','effect','outcome')

def boilerplate_hits(text: str):
    return [pattern for pattern in BOILERPLATE if re.search(pattern,str(text),re.I)]

def evidence_score(topic, passage, heading=''):
    """Rank source assertions, never invent them; penalize likely page-layout noise."""
    text=normalize_space(passage);lower=text.casefold()
    tokens=text.split()
    matches=boilerplate_hits(text)
    if not text or len(tokens)<5:return -999
    score=0
    if 9<=len(tokens)<=42: score+=4
    elif 5<=len(tokens)<=65: score+=1
    else:score-=4
    score+=sum(3 for term in TOPIC_TERMS.get(topic,()) if re.search(r'\b'+re.escape(term),lower))
    score+=min(8,sum(2 for cue in EVIDENCE_CUES if cue in lower))
    score+=4 if (topic=='Results' and re.search(r'\b\d+(?:\.\d+)?\s*(?:%|percent|percentage\s+points|standard\s+deviations?)\b',lower)) else 0
    if heading.casefold() in ('results','findings','discussion','methods','methodology','conclusion','introduction'):
        if any(w in heading.casefold() for w in (topic.lower(),topic.lower().split(' ')[0])):score+=4
    if 'references' in heading.casefold() or 'bibliography' in heading.casefold():score-=40
    if re.match(r'(?i)^(?:and\b|or\b|but\b|\d{1,2}\s*/\s*\d{1,2})',text):score-=3
    # Strongly discourage mixing publisher front matter with research claims.
    score-=18*len(matches)
    return score

def evidence_integrity_flags(value):
    """Conservative source passage triage, not a content rewriting engine."""
    raw=normalize_space(value)
    flags=[]
    if not raw:return ['EMPTY']
    if re.match(r'^[a-z]',raw):flags.append('LOWERCASE_ORPHAN_START')
    # Missing sentence terminator is a review hold for academic slides. A source
    # footnote/abbreviation may legitimately be exempted by human review.
    if len(raw.split())>=8 and not re.search(r'[.!?][\]"\u2019\u201d)]*$',raw):
        flags.append('INCOMPLETE_SOURCE_STATEMENT')
    if re.search(r'(?i)(?:\bOPEN\s+ACCESS\b|\bCopyright\s+(?:©|\d{4}|\(c\))|'
                 r'\bFunding\s*:|\bCompeting\s+interests\s*:|'
                 r'\barticle\s+(?:is\s+)?distributed\s+under\s+the\s+terms\b)',raw):
        flags.append('PUBLISHER_FRONT_MATTER')
    # Require both an administrative grant phrase AND a research sentence
    # to flag likely column merging. Grants can themselves be research topics.
    if (re.search(r'(?i)\b[A-Z][a-z]+\s+Grant\b.{0,95}\bOffice\b',raw)
        and re.search(r'(?i)\b(?:students?|learning|exam|experiment)\b',raw)):
        flags.append('POSSIBLE_COLUMN_COLLISION')
    return flags


def select_academic_evidence(topic, sources, seen=None, limit=4):
    """Select exact, attributable sentences and return a full decision ledger.

    When nothing credible survives, report an empty section rather than populate
    it with licensing or publication metadata. Source inventory remains untouched.
    """
    seen=seen if seen is not None else set()
    proposals=[]
    for sindex,source in enumerate(sources):
        heading=str(source.get('heading') or '')
        passages=source.get('passages') or [source.get('text','')]
        excerpts=[]
        for passage in passages:
            excerpts.extend(split_sentences(passage) or [normalize_space(passage)])
        for idx,excerpt in enumerate(excerpts):
            val=normalize_space(excerpt)
            if not val:continue
            marker=val.casefold()
            score=evidence_score(topic,val,heading)
            flags=evidence_integrity_flags(val)
            reason=('PUBLICATION_OR_ADMINISTRATIVE_METADATA' if boilerplate_hits(val)
                    else 'SOURCE_INTEGRITY_REVIEW_'+','.join(flags) if flags
                    else 'LOW_ACADEMIC_RELEVANCE' if score<2 else 'SOURCE_EVIDENCE')
            proposals.append({'topic':topic,'heading':heading,'page':source.get('page'),
                              'source_index':sindex,'sentence_index':idx,
                              'exact_excerpt':val,'score':score,'reason':reason,
                              'already_used':marker in seen,'integrity_flags':flags})
    ordered=sorted(proposals,key=lambda v:(-v['score'],v['source_index'],v['sentence_index']))
    chosen=[]
    for item in ordered:
        if len(chosen)>=limit:break
        if (item['score']<2 or item['already_used'] or item['integrity_flags']
                or boilerplate_hits(item['exact_excerpt'])):continue
        marker=item['exact_excerpt'].casefold()
        if marker in seen:continue
        seen.add(marker)
        chosen.append(item)
    audit={'topic':topic,'selected_count':len(chosen),'candidates_considered':len(proposals),
           'selected':[{'section':x['heading'],'page':x['page'],'exact_excerpt':x['exact_excerpt'],
                        'score':x['score']} for x in chosen],
           'excluded':[{'section':x['heading'],'page':x['page'],'exact_excerpt':x['exact_excerpt'],
                        'score':x['score'],'reason':x['reason']} for x in proposals
                       if x not in chosen]}
    return chosen,audit
