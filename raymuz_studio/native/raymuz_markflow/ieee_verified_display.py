"""Optional publisher-verified IEEE display overlay for selected MarkFlow citations.

Only modifies the in-memory presentation plan, never manuscript inventory or
original bibliography records. Its publisher metadata ledger is a small, audited
source of facts, NOT a general auto-citation inference engine.
"""
from __future__ import annotations
from copy import deepcopy
import json
import re
import unicodedata
from pathlib import Path

LEDGER = Path(__file__).with_name('IEEE_PUBLISHER_VERIFIED_METADATA.json')


def normalize(text):
    """Readable normalized value; not the permissive identity key."""
    text=unicodedata.normalize('NFKC',str(text or '')).casefold()
    return ' '.join(re.findall(r'[a-z0-9]+',text))


def compact_source_identity(text):
    """Join alphabetic tokens to tolerate OCR/PDF wrap boundaries.

    E.g. the PLOS PDF's 'Mathemat- ics' and the publisher's 'Mathematics'
    compare equally. No letters are added, dropped or inferred; only
    whitespace and punctuation are ignored for the identity comparison.
    Independent author, title, year and DOI checks still apply.
    """
    return ''.join(re.findall(r'[a-z0-9]+',unicodedata.normalize('NFKC',str(text or '')).casefold()))


def source_match_diagnostic(raw, entry):
    """Explain acceptance/rejection of a publisher ledger identity."""
    text=compact_source_identity(raw)
    missing=[phrase for phrase in entry['source_match_phrases']
             if compact_source_identity(phrase) not in text]
    # A full, explicit DOI present in the source is authoritative evidence.
    # Do not enrich on a conflicting DOI. Missing DOI is not fabricated: the
    # source still needs to match all independent authors/title/year anchors.
    doi_candidates=re.findall(r'10\.\d{4,9}/[a-z0-9.\-_/]+',str(raw),re.I)
    expected=compact_source_identity(entry['doi'])
    doi_disagrees=bool(doi_candidates) and expected not in [
        compact_source_identity(item.rstrip('.,;')) for item in doi_candidates]
    return {
        'matched':bool(text) and not missing and not doi_disagrees,
        'missing_source_identity_phrases':missing,
        'source_doi_candidates':doi_candidates,
        'publisher_doi_disagrees':doi_disagrees,
        'source_identity_method':'INDEPENDENT_AUTHOR_TITLE_YEAR_ANCHORS_COMPACT_PDF_WRAP',
        'source_raw_excerpt':str(raw or '')[:1200],
    }


def matches_source(raw, entry):
    return source_match_diagnostic(raw,entry)['matched']


def format_verified(entry):
    authors = [a.strip() for a in entry['authors']]
    if not all(authors) or len(authors) < 2:
        raise ValueError('Publisher metadata authors incomplete')
    names = ', '.join(authors[:-1]) + ', and ' + authors[-1]
    return (f'{names}, “{entry["title"]},” {entry["journal_short"]}, '
            f'vol. {entry["volume"]}, no. {entry["issue"]}, '
            f'Art. no. {entry["article_number"]}, {entry["year"]}, '
            f'doi: {entry["doi"]}.')


def apply_verified_ieee_displays(plan, doc, ledger_path=LEDGER):
    """Return plan copy and attribution audit. Leaves non-matches unmodified."""
    plan = deepcopy(plan)
    selected = plan.get('citation_manifest', {}).get('references', [])
    source = {int(r['original_number']): r for r in doc.get('references', [])
              if str(r.get('original_number', '')).isdigit()}
    mapping = plan.get('citation_manifest', {}).get('citation_number_map', {})
    entries = json.loads(Path(ledger_path).read_text(encoding='utf-8'))['verified_references']
    updates = {}
    audit = {'version':'M1_IEEE_VERIFIED_DISPLAY_1',
             'selected_reference_count':len(selected),
             'publisher_verified_selected':[],
             'selected_still_verbatim':[],
             'unselected_source_entries_unchanged':True,
             'source_bibliography_modified':False,
             'citation_number_map_modified':False,
             'requires_human_layout_review':True,
             'ledger_path':str(ledger_path)}
    for ref in selected:
        srcnum = ref.get('source_number')
        displaynum = ref.get('number')
        if not isinstance(srcnum,int) or not isinstance(displaynum,int) or str(mapping.get(str(srcnum))) != str(displaynum):
            audit['selected_still_verbatim'].append({'source_number':srcnum,'reason':'NUMBER_MAPPING_UNVERIFIED'})
            continue
        raw=(source.get(srcnum) or {}).get('raw', '')
        attempted=[{'publisher_url':e['publisher_url'],
                    **source_match_diagnostic(raw,e)} for e in entries]
        matched = next((e for e, a in zip(entries,attempted) if a['matched']),None)
        if matched is None:
            audit['selected_still_verbatim'].append({
                'source_number':srcnum,'reason':'NO_MATCHED_PUBLISHER_RECORD',
                'match_diagnostics':attempted})
            continue
        old=ref['display']
        new=f'[{displaynum}] {format_verified(matched)}'
        ref['display']=new
        ref['format_status']='PUBLISHER_VERIFIED_METADATA_EXACT_SOURCE_MATCH'
        ref['publisher_verification_url']=matched['publisher_url']
        ref['publisher_doi']=matched['doi']
        updates[old]=new
        audit['publisher_verified_selected'].append({
            'source_number':srcnum,'slide_number':displaynum,
            'original_reference_text':raw,
            'old_display':old,'new_display':new,
            'publisher_url':matched['publisher_url'],
            'doi':matched['doi'],
            'source_identity_check':'AUTHOR_TITLE_YEAR_PDF_WRAP_TOLERANT_AND_DOI_WHEN_PRESENT'})
    for slide in plan.get('slides', []):
        if slide.get('layout') != 'references':
            continue
        for key in ('reference_entries','bullets'):
            slide[key]=[updates.get(line,line) for line in slide.get(key, [])]
    audit['rendered_citation_updates']=len(updates)
    # The source may contain many uncited bibliography entries. Those are an
    # inventory, not a slide-formatting obligation. Keep the distinction in QA.
    if updates and not audit['selected_still_verbatim']:
        manifest=plan.get('citation_manifest') or {}
        nonblocking={'PARTIAL_SOURCE_BIBLIOGRAPHY_SHOWN__ONLY_EXPLICITLY_CITED_REFERENCES',
                     'UNSTRUCTURED_BIBLIOGRAPHY_REQUIRES_FORMAT_REVIEW'}
        issues=manifest.get('issues') or []
        moved=[i for i in issues if i in nonblocking]
        manifest['issues']=[i for i in issues if i not in nonblocking]
        manifest['nonblocking_source_inventory_advisories']=list(dict.fromkeys(
            (manifest.get('nonblocking_source_inventory_advisories') or [])+moved))
        audit['nonblocking_source_inventory_advisories']=moved
    audit['status'] = 'SELECTED_REFERENCES_PUBLISHER_VERIFIED' if updates and not audit['selected_still_verbatim'] else (
        'PARTIAL_PUBLISHER_VERIFICATION' if updates else 'NO_MATCHED_SOURCE_ENTRIES')
    return plan,audit
