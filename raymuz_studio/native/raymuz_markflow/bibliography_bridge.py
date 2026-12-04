"""Recover a source PDF's bibliography without fabricating or verifying citations.

This is an additive, audit-only intermediary for Raymuz's existing IEEE
formatter. It never edits the source, never changes source reference numbers,
and never treats page-footers as bibliographic entries.
"""
from __future__ import annotations
import re
from pathlib import Path

HEADING = re.compile(r'^\s*(?:references|reference list|bibliography|works cited)\s*$', re.I)
NUMBER = re.compile(r'^\s*(\d{1,3})\s*[.)]\s*(.*)$')
PAGE_RANGE_END = re.compile(r'(?P<start>\d{1,5})\s*[\u2012\u2013\u2014\u2212-]\s*$')
FOOTER = re.compile(r'^(?:PLOS ONE(?:\s*\|.*)?|December \d{1,2}, \d{4}|https?://doi\.org/10\.1371/journal\.pone\.|\d{1,3}\s*/\s*\d{1,3}|Supplemental online resources improve data literacy education)$', re.I)


def recover_pdf_bibliography(source):
    """Return (records, audit); each record carries source text and page.

    Requires a distinct bibliography heading followed by numbered entries.
    Multiline text is joined for display, but source page/entry numbers persist.
    No invented authors, journal names, DOIs, or dates.
    """
    import pymupdf
    p=Path(source)
    if not p.is_file() or p.suffix.lower()!='.pdf':return [],{'status':'NO_SOURCE_PDF','entries_detected':0,'number_sequence_complete':False,'source_pages':[]}
    doc=pymupdf.open(str(p))
    active=False; entries=[];cur=None;pages=set();line_count=0
    joined_numeric_page_range_continuations=[]
    def finish():
        nonlocal cur
        if cur and cur['raw'].strip():
            cur['raw']=' '.join(cur['raw'].split())
            entries.append(cur)
        cur=None
    for ix,page in enumerate(doc,1):
        for line in (page.get_text('text',sort=True) or '').splitlines():
            text=' '.join(line.strip().split())
            if not text:continue
            if not active:
                if HEADING.fullmatch(text):active=True
                continue
            if FOOTER.fullmatch(text) or re.fullmatch(r'\d{1,3}\s*/\s*\d{1,3}',text):continue
            m=NUMBER.match(text)
            if m:
                n=int(m.group(1)); body=m.group(2)
                # A wrapped reference page range such as '29:171–' followed
                # by '173. https://doi.org/...' is a continuation, not ref 173.
                # Require an immediately preceding numeric range beginning,
                # plausible ascending pages, and an out-of-sequence number.
                # Genuine gaps/reordered references remain visible in audits.
                range_match=PAGE_RANGE_END.search(cur['raw']) if cur else None
                is_page_continuation=bool(
                    cur and range_match
                    and n != cur['original_number'] + 1
                    and int(range_match.group('start')) <= n
                    and n - int(range_match.group('start')) <= 100
                )
                if is_page_continuation:
                    cur['raw']=cur['raw'].rstrip()+text
                    cur.setdefault('source_lines',[]).append(text)
                    joined_numeric_page_range_continuations.append({
                        'reference_number':cur['original_number'],
                        'page_range_start':int(range_match.group('start')),
                        'page_range_end':n,
                        'pdf_page':ix,
                        'original_source_line':text,
                        'decision':'PAGE_RANGE_CONTINUATION_NOT_NEW_REFERENCE'
                    })
                    pages.add(ix)
                    continue
                if not entries and cur is None and n!=1:
                    # An isolated page number or a numbered caption does not
                    # establish the beginning of a bibliography.
                    continue
                if cur is not None and n!=cur['original_number']+1:
                    # Reject corrupt sequence *as an entry*, but record it.
                    # Never rewrite an original reference number.
                    finish()
                else:
                    finish()
                cur={'original_number':n,'raw':body,'source_lines':[text],
                     'section':'References','page':ix,
                     'source_page':ix,'source_type':'verbatim_pdf_bibliography',
                     'bibliography_text_verified_externally':False}
                pages.add(ix)
            elif cur is not None:
                # Exclude unrelated short headings following the bibliography.
                if HEADING.fullmatch(text):continue
                if text.startswith(('PLOS ONE','©','http://doi.org/10.1371/journal.pone.')):continue
                cur['raw']+=' '+text
                cur.setdefault('source_lines',[]).append(text)
                pages.add(ix)
            line_count+=1
    finish();doc.close()
    numbers=[r['original_number'] for r in entries]
    expected=list(range(1,max(numbers)+1)) if numbers else []
    complete=bool(numbers) and numbers==expected
    audit={'status':'NUMBERED_BIBLIOGRAPHY_RECOVERED' if entries else 'NO_NUMBERED_BIBLIOGRAPHY_FOUND',
           'entries_detected':len(entries),'number_sequence_complete':complete,
           'source_pages':sorted(pages),'source_numbers':numbers,
           'missing_numbers':sorted(set(expected)-set(numbers)),
           'review_required':True, 'citation_metadata_independently_verified':False,
           'source_document_modified':False,
           'joined_numeric_page_range_continuations':joined_numeric_page_range_continuations}
    return entries,audit


def bibliography_audit(doc):
    existing=doc.get('references') or []
    if existing:
        numbers=[x.get('original_number') for x in existing]
        return {'references':existing,'entries_detected':len(existing),
           'number_sequence_complete':all(isinstance(n,int) and n==i+1 for i,n in enumerate(numbers)),
           'source_pages':sorted({x.get('page') for x in existing if x.get('page')}),
           'status':'EXISTING_STRUCTURED_REFERENCES_PRESERVED','review_required':True}
    entries, audit=recover_pdf_bibliography(doc.get('source_path',''))
    return dict(audit,references=entries)
