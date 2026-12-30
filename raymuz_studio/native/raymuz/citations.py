"""Raymuz IEEE publication style: source-backed numbering and provenance.

No remote bibliography lookups and no fabricated metadata. Unstructured source entries
are numbered but retained verbatim and reported for human bibliographic review.
"""
from __future__ import annotations
import re
from copy import deepcopy

REF_HEADING = re.compile(r'^(?:\d+(?:\.\d+)*\.?\s+)?(references|reference list|bibliography|works cited|literature cited)(?:\s*\(.*\))?\s*:?$', re.I)
REF_PREFIX = re.compile(r'^\s*(?:\[(\d+)\]|(\d+)[.)])\s*')
NUM_CITATION = re.compile(r'(?<!\w)\[(\d{1,4})\](?!\w)')
SAFE_DOI = re.compile(r'^10\.\d{4,9}/\S+$',re.I)

class CitationConflict(ValueError):
    pass


def source_bibliography(doc):
    """Return source bibliography without inventing metadata or external verification."""
    entries=[]; used=set()
    for i,raw in enumerate(doc.get('references',[]) or []):
        if not isinstance(raw,dict):
            raise CitationConflict('Structured bibliography entries must be dictionaries')
        n=raw.get('original_number')
        if n is not None and (not str(n).isdigit() or int(n)<1):
            raise CitationConflict('Invalid supplied original_number')
        entries.append({'source_number':int(n) if n is not None else None,
                        'raw':raw.get('raw',''),'metadata':deepcopy(raw),
                        'section':raw.get('section','References'),
                        'original_full_line':raw.get('raw',''),
                        'provenance':'supplied_document_metadata'})
    if entries: return entries
    # Reuse the existing source-PDF bibliography bridge before attempting the
    # less reliable raw extracted-section line parser. Only a complete,
    # consecutive numbered bibliography with nonempty source text is accepted.
    # Source file identity must match the manuscript inventory's checksum.
    source_path = doc.get('source_path')
    source_digest = doc.get('source_sha256')
    if source_path and source_digest:
        from pathlib import Path as _SourcePath
        import hashlib as _hashlib
        _pdf = _SourcePath(source_path)
        if _pdf.is_file() and _pdf.suffix.lower() == '.pdf':
            _h = _hashlib.sha256()
            with _pdf.open('rb') as _fh:
                for _chunk in iter(lambda: _fh.read(1024 * 1024), b''):
                    _h.update(_chunk)
            if _h.hexdigest() == str(source_digest):
                from raymuz_markflow.bibliography_bridge import recover_pdf_bibliography
                _recovered, _audit = recover_pdf_bibliography(_pdf)
                _nums = [r.get('original_number') for r in _recovered]
                _complete = bool(_recovered) and _nums == list(range(1, len(_nums) + 1))
                _complete = _complete and bool(_audit.get('number_sequence_complete'))
                _complete = _complete and all(str(r.get('raw', '')).strip() for r in _recovered)
                if _complete:
                    return [{'source_number':r['original_number'],
                             'raw':r['raw'], 'metadata':{},
                             'section':r.get('section', 'References'),
                             'original_full_line':r['raw'],
                             'page':r.get('source_page', r.get('page')),
                             'provenance':'verbatim_source_pdf_bibliography'}
                            for r in _recovered]
    for sec in doc.get('sections',[]):
        if not REF_HEADING.fullmatch(str(sec.get('heading','')).strip()):continue
        for line in sec.get('text','').splitlines():
            full=' '.join(line.split())
            if not full:continue
            match=REF_PREFIX.match(full)
            n=int(next((v for v in match.groups() if v),0)) if match else None
            raw=full[match.end():].strip() if match else full
            if n in used and n is not None:
                raise CitationConflict('Repeated original bibliography number '+str(n))
            if n is not None:used.add(n)
            entries.append({'source_number':n,'raw':raw,'metadata':{},
                            'section':sec.get('heading','References'),
                            'original_full_line':full,'page':sec.get('page'),
                            'provenance':'source_bibliography_text'})
    return entries


def _names(authors):
    if not isinstance(authors,list) or not authors:
        raise CitationConflict('Structured IEEE entry requires a list of author names')
    cleaned=[]
    for a in authors:
        if not isinstance(a,str) or not a.strip() or len(a)>120:
            raise CitationConflict('Invalid author name')
        cleaned.append(a.strip())
    if len(cleaned)==1:return cleaned[0]
    return ', '.join(cleaned[:-1])+', and '+cleaned[-1]


def format_ieee_reference(entry):
    """Format a *verified structured* entry, or retain unstructured source text.

    Returns (body without number, validation_status). Formatting journal, conference,
    book and web records needs required fields; absent fields create a review hold.
    """
    md=entry.get('metadata') or {}
    if not md.get('type'):
        raw=str(entry.get('raw','')).strip()
        if not raw:raise CitationConflict('Bibliography entry has no content')
        return raw, 'SOURCE_TEXT_UNVERIFIED'
    ty=str(md['type']).strip().lower()
    if ty not in {'journal','conference','book','web'}:
        raise CitationConflict('Unsupported structured IEEE source type: '+ty)
    authors=_names(md.get('authors')) if ty!='web' or md.get('authors') else str(md.get('organization','')).strip()
    title=str(md.get('title','')).strip();year=str(md.get('year','')).strip()
    if not title or not year or not re.fullmatch(r'\d{4}',year):
        raise CitationConflict('Structured citation missing title or four-digit year')
    if not authors:raise CitationConflict('Structured IEEE reference missing author/organization')
    doi=str(md.get('doi','')).strip()
    if doi and not SAFE_DOI.fullmatch(doi):raise CitationConflict('Invalid DOI string')
    if ty=='journal':
        venue=str(md.get('journal','')).strip()
        if not venue:raise CitationConflict('Journal article missing journal name')
        pieces=[f'{authors}, “{title},” {venue}']
        for k,label in [('volume','vol.'),('issue','no.'),('pages','pp.')]:
            if md.get(k):pieces.append(f"{label} {md[k]}")
        pieces.append(year)
        result=', '.join(pieces)+'.'
    elif ty=='conference':
        conf=str(md.get('conference','')).strip()
        if not conf:raise CitationConflict('Conference entry missing conference title')
        result=f'{authors}, “{title},” in {conf}, {year}.'
    elif ty=='book':
        publisher=str(md.get('publisher','')).strip()
        if not publisher:raise CitationConflict('Book entry missing publisher')
        result=f'{authors}, {title}. {publisher}, {year}.'
    else:
        url=str(md.get('url','')).strip()
        if not url.startswith(('https://','http://')):raise CitationConflict('Web reference requires valid http(s) URL')
        result=f'{authors}, “{title},” {year}. [Online]. Available: {url}.'
    if doi:result+=f' doi: {doi}.'
    return result,'STRUCTURED_FORMATTED_METADATA_NOT_EXTERNALLY_VERIFIED'


def _appearance_order(plan):
    order=[]
    for slide in plan.get('slides',[]):
        for value in [*slide.get('bullets',[]), *(c.get('exact_excerpt','') for c in slide.get('citations',[]))]:
            for match in NUM_CITATION.finditer(str(value)):
                n=int(match.group(1))
                if n not in order:order.append(n)
    return order


def prepare_ieee_plan(plan,doc,profile):
    """Add IEEE reference slides and consistent first-use numbering.

    Only explicit source citation markers can establish the link to a source.
    Unlinked bibliography is shown as such, with a non-submission-ready warning.
    """
    plan=deepcopy(plan)
    references=source_bibliography(doc)
    if not references:
        # Missing bibliography is a compliance warning, not a rendering failure.
        # Never invent sources or place unverified IEEE reference slides.
        message = ('No bibliography was detected in the uploaded manuscript; '
                   'IEEE reference slides were omitted. Add source references '
                   'and verify claim-to-source links before academic submission.')
        issues = ['NO_SOURCE_BIBLIOGRAPHY', 'IEEE_REFERENCE_SLIDES_OMITTED']
        plan['citation_manifest'] = {
            'style': 'IEEE', 'references': [], 'issues': issues,
            'external_citations_linked': 0, 'source_reference_count': 0,
            'unlinked_source_reference_count': 0,
            'source_documents_not_externally_verified': True,
            'reference_slides_requested': bool(profile.get('include_references')),
            'publication_ready': False,
            'warning': message,
        }
        plan.setdefault('citation_warnings', []).append(message)
        return plan
    lookup={r['source_number']:r for r in references if r['source_number'] is not None}
    order=_appearance_order(plan)
    dangling=[n for n in order if n not in lookup]
    linked=[lookup[n] for n in order if n in lookup]
    if not order or not linked:
        chosen=references
        issues=['NO_VERIFIED_LINK_BETWEEN_SLIDE_CLAIMS_AND_BIBLIOGRAPHY']
    else:
        chosen=linked
        issues=[]
        if dangling:issues.append('UNRESOLVED_SOURCE_CITATIONS: '+','.join(map(str,dangling)))
    if any(r.get('source_number') is None for r in chosen):
        issues.append('UNNUMBERED_SOURCE_ENTRIES_REQUIRE_MANUAL_LINKING')
    mapping={r['source_number']:i for i,r in enumerate(chosen,1) if r['source_number'] is not None}
    for slide in plan['slides']:
        markers=[]
        def remap(m):
            original=int(m.group(1))
            if original in mapping:
                new=f'[{mapping[original]}]'
                if new not in markers:markers.append(new)
                return new
            return m.group(0)
        slide['bullets']=[NUM_CITATION.sub(remap,str(s)) for s in slide.get('bullets',[])]
        slide['ieee_citation_markers']=markers
    records=[]
    for i,ref in enumerate(chosen,1):
        text,status=format_ieee_reference(ref)
        records.append({'number':i,'source_number':ref['source_number'],
                        'display':f'[{i}] {text}','format_status':status,
                        'source_section':ref['section'],
                        'original_full_line':ref.get('original_full_line',''),
                        'source_page':ref.get('page')})
        if status!='STRUCTURED_FORMATTED_METADATA_NOT_EXTERNALLY_VERIFIED':
            if 'UNSTRUCTURED_BIBLIOGRAPHY_REQUIRES_FORMAT_REVIEW' not in issues:
                issues.append('UNSTRUCTURED_BIBLIOGRAPHY_REQUIRES_FORMAT_REVIEW')
    if profile.get('include_references'):
        for start in range(0,len(records),3):
            chunk=records[start:start+3]
            plan['slides'].append({'title':'References' if start==0 else 'References (continued)',
                'layout':'references',
                'reference_entries':[x['display'] for x in chunk],
                'bullets':[x['display'] for x in chunk],
                'citations':[], 'speaker_notes':'', 'source_reference_numbers':[x['source_number'] for x in chunk]})
    plan['citation_manifest']={'style':'IEEE','authority':profile.get('citation_authority','institution'),
        'references':records,'issues':issues, 'external_citations_linked':len(linked),
        'source_reference_count':len(references),
        'citation_number_map':{str(k):v for k,v in mapping.items()},
        'unlinked_source_reference_count':len(references)-len(linked) if linked else len(references),
        'source_documents_not_externally_verified':True}
    return plan


def source_exhibit_public_label(kind, ex):
    """Choose the manuscript's actual table/figure numbering when available.

    PDF extraction indices may differ from source figure numbers because logos,
    repeated images, and QA page previews are separate inventory assets.
    """
    caption=str(ex.get('source_caption') or ex.get('caption') or '').strip()
    pref = r'table' if kind=='table' else r'fig(?:ure)?\.?'
    match=re.match(r'(?i)^\s*'+pref+r'\s*(\d+)\b',caption)
    if match:
        ordinal=int(match.group(1))
    else:
        iid=re.search(r'(\d+)$',str(ex.get('id','')))
        ordinal=int(iid.group(1)) if iid else 0
    if kind=='table':
        def roman(n):
            result=''
            for i,t in ((1000,'M'),(900,'CM'),(500,'D'),(400,'CD'),(100,'C'),(90,'XC'),(50,'L'),(40,'XL'),(10,'X'),(9,'IX'),(5,'V'),(4,'IV'),(1,'I')):
                while n>=i:
                    result+=t;n-=i
            return result
        return f'TABLE {roman(ordinal)}' if ordinal else 'TABLE'
    return f'Fig. {ordinal}' if ordinal else 'Figure'


def source_exhibit_caption_body(kind, ex):
    """Strip the redundant original Fig./Table number, never source content."""
    caption=str(ex.get('source_caption') or ex.get('caption') or '').strip()
    if not caption:return ''
    prefix = r'table' if kind=='table' else r'fig(?:ure)?\.?'
    return re.sub(r'(?i)^\s*'+prefix+r'\s*\d+\s*[.\-:]*\s*','',caption).strip()


def source_exhibit_caption(kind,ex,plan,profile):
    """Source provenance for source table/figure, avoiding invented external citations."""
    if kind=='table' and not profile.get('cite_tables',False):return ''
    if kind=='figure' and not profile.get('cite_figures',False):return ''
    ident=str(ex.get('id','unknown'))
    num=re.search(r'(\d+)$',ident)
    ordinal=int(num.group(1)) if num else None
    def roman(n):
        output=''
        for number,letter in ((1000,'M'),(900,'CM'),(500,'D'),(400,'CD'),(100,'C'),(90,'XC'),(50,'L'),(40,'XL'),(10,'X'),(9,'IX'),(5,'V'),(4,'IV'),(1,'I')):
            count,n=divmod(n,number)
            output+=letter*count
        return output
    label=(f'TABLE {roman(ordinal)}' if kind=='table' else f'Fig. {ordinal}') if ordinal else ident
    if profile.get('academic_quality_mode'):
        caption=source_exhibit_caption_body(kind,ex)
        label=source_exhibit_public_label(kind,ex)
        # Only verbatim source headings are eligible as a descriptive caption.
        # Keep the internal exhibit ID and review instructions in QA metadata.
        origin=(f'{label} — {caption[:115]}' if caption else label)
        origin+=' — Source: uploaded manuscript'
    else:
        origin=f'{label} — Source: uploaded manuscript ({ident})'
    if ex.get('page'):origin+=f', p. {ex["page"]}'
    elif ex.get('section') and not str(ex['section']).startswith('Unresolved'):
        origin+=f', {ex["section"]}'
    if ex.get('caption') and not profile.get('academic_quality_mode'):
        origin+=f' · Original caption: {str(ex["caption"])[:100]}'
    external=ex.get('source_ref_number')
    mapping=(plan.get('citation_manifest') or {}).get('citation_number_map',{})
    if external is not None and str(external) in mapping:
        origin+=f' [{mapping[str(external)]}]'
    elif external is not None:
        origin+=' · external citation unresolved'
    if not profile.get('academic_quality_mode') and (ex.get('review_required') or ex.get('page_preview_only')):
        origin+=' · verify source placement'
    return origin
