"""Bind verified original-DOCX bibliography paragraphs to the native evidence inventory.

Only activates when a DOCX source is supplied to the current generation request.
Never suppresses a validator or creates new scholarly content.
"""
from contextvars import ContextVar
from pathlib import Path
from .raymuz_reference_recovery import recover
_SOURCE = ContextVar('raymuz_g8_bibliography_source', default=None)

def with_reference_source(native_generate, manuscript):
    def call(*args, **kwargs):
        path = manuscript
        if isinstance(path,dict):
            path = path.get('name') or path.get('path')
        path = Path(str(path)) if path else None
        ctx = _SOURCE.set(path if path and path.is_file() and path.suffix.lower()=='.docx' else None)
        try:
            return native_generate(*args, **kwargs)
        finally:
            _SOURCE.reset(ctx)
    return call

def _normalized(text):
    return ' '.join(str(text or '').split()).casefold()

def recovered_reference_items(doc=None):
    """Return (verbatim citation, native source-section) pairs.

    The original heading is a Normal Word paragraph in the acceptance manuscript,
    and therefore omitted from native doc['sections']. The previous implementation
    emitted citations pointing to this *absent* heading, making validate_plan fail.
    Create the **source-backed** section in the per-invocation parsed document only
    when the original DOCX heading and records were independently recovered.
    This does not modify the Word file or bypass validation.
    """
    path = _SOURCE.get()
    if not path:
        return []
    records = recover(path)
    if not records:
        return []
    if not isinstance(doc,dict) or not isinstance(doc.get('sections'),list):
        raise RuntimeError('G8_REFERENCE_EVIDENCE_DOC_SECTIONS_UNAVAILABLE')
    headings={r['source_heading'] for r in records}
    if len(headings)!=1:
        raise RuntimeError('G8_REFERENCE_HEADING_AMBIGUOUS')
    heading=next(iter(headings))
    entries=[r['citation_text'] for r in records]
    sections=doc['sections']
    # Prefer a native section only if it actually contains every exact source citation.
    existing=next((section for section in sections
        if _normalized(section.get('heading'))==_normalized(heading)
        and all(_normalized(t) in _normalized(section.get('text')) for t in entries)),None)
    if existing is None:
        # Refuse a duplicate heading with conflicting text instead of masking drift.
        if any(_normalized(s.get('heading'))==_normalized(heading) for s in sections):
            raise RuntimeError('G8_REFERENCE_HEADING_ALREADY_PRESENT_WITH_DIFFERENT_EVIDENCE')
        # Every character of the records comes from the original Word document.
        # Metadata records that this is a recovered section, not authored content.
        existing={
            'heading':heading,
            'text':'\n'.join(entries),
            'page':None,
            'source_kind':'original_docx_annotated_bibliography',
            'source_file':path.name,
            'source_paragraph_indices':[r['paragraph_index'] for r in records],
            'g8_recovered_source_section':True,
        }
        sections.append(existing)
    return [(r['citation_text'],{
        'heading':existing['heading'],
        'page':existing.get('page'),
        'source_paragraph_index':r['paragraph_index'],
        'source_kind':'original_docx_annotated_bibliography',
    }) for r in records]
