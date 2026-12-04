"""Read-only academic, numerical and source-figure acceptance analysis."""
from __future__ import annotations
from pathlib import Path
from dataclasses import asdict
from collections import Counter
import re

WORD_RE=re.compile(r"\b[\w'-]+\b",re.UNICODE)

def slide_notes(slide):
    return slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ''

def actual_text_shapes(slide):
    return [s.text for s in slide.shapes if s.has_text_frame]

def actual_table_rows(slide):
    return [[[cell.text.strip() for cell in row.cells] for row in shape.table.rows]
            for shape in slide.shapes if shape.has_table]

def slides_with_title(deck, title):
    return [(i,s) for i,s in enumerate(deck.slides,1)
            if any(title.casefold() in t.casefold() for t in actual_text_shapes(s))]

def table_iii_semantic_validation(deck):
    from .evidence_contract import SourceRef,table_from_rows,scoped_categorical_statistics,check_table_iii_statistics
    found=slides_with_title(deck,'Appendix — TABLE III (part 2/2)')
    result={'slide_matches':len(found),'data_pass':False,'notes_pass':False,'issues':[]}
    if len(found)!=1:
        result['issues'].append('TABLE_III_CONTINUATION_TITLE_MISSING_OR_DUPLICATED')
        return result
    n,slide=found[0];tables=actual_table_rows(slide)
    if len(tables)!=1:
        result['issues'].append('EXPECTED_ONE_TABLE_III_CONTINUATION_TABLE')
        return result
    src=SourceRef(source_sha256='UNATTESTED_DECK_CELL_SOURCE',extractor='pptx_existing_table')
    table=table_from_rows('TABLE_003',tables[0],src)
    stats,warnings=scoped_categorical_statistics(table)
    checks=check_table_iii_statistics(stats)
    result.update(slide=n,statistics=[asdict(x) for x in stats],checks=checks,warnings=warnings)
    result['data_pass']=all(checks.values())
    notes=slide_notes(slide)
    # This check assesses relationship as well as facts; it does not depend on shape order.
    quiz=re.search(r'For Completed ≥ one quiz[^.]*?73 in the Yes category\s*\(51%\)[^.]*?70 in the No category\s*\(49%\)',notes,re.I|re.S)
    urm=re.search(r'For URM Status[^.]*?92 in the Not URM category\s*\(70\.2%\)[^.]*?39 in the URM category\s*\(29\.8%\)',notes,re.I|re.S)
    wrong=re.search(r'For URM Status[^.]*?73 in the Yes category',notes,re.I|re.S)
    result['notes_pass']=bool(quiz and urm and not wrong)
    if not result['notes_pass']:result['issues'].append('TABLE_III_NOTES_GROUP_ATTRIBUTION_HOLD')
    if not result['data_pass']:result['issues'].append('TABLE_III_STRUCTURED_VALUES_HOLD')
    return result

def presentation_audit(deck, *, requested_minutes=20, wpm=130):
    rows=[];all_notes=[]
    for i,slide in enumerate(deck.slides,1):
        shapes=actual_text_shapes(slide)
        notes=slide_notes(slide)
        words=len(WORD_RE.findall(notes))
        all_notes.append(notes)
        rows.append({'slide':i,'title':next((x for x in shapes if x.strip()),''),
                     'words':words,'minutes_at_wpm':round(words/wpm,2),
                     'native_tables':len(actual_table_rows(slide)),
                     'native_images':sum(getattr(s,'shape_type',None)==13 for s in slide.shapes),
                     'notes':notes})
    total=sum(x['words'] for x in rows)
    return {'slides':len(rows),'speaker_note_words':total,
            'estimated_minutes_at_wpm':round(total/wpm,2),
            'requested_minutes':requested_minutes,
            'narration_shortfall_minutes':round(max(0,requested_minutes-total/wpm),2),
            'narration_duration_review_required':total/wpm < requested_minutes*.8,
            'note_flags':[{'slide':x['slide'],'flag':'VERY_SHORT_EXHIBIT_NARRATION'}
                          for x in rows if x['words']<25 and x['native_tables']+x['native_images']>0],
            'per_slide':rows}

def figure_inventory_policy(figures):
    """Conservative classification: uncertain figures never become scientific exhibits."""
    grouped={'verified_captioned':[],'page_previews':[],'unverified':[]}
    for f in figures:
        ident=str(f.get('id') or f.get('asset_path') or '')
        caption=str(f.get('caption') or '').strip()
        if ident.startswith('PAGE_REVIEW_') or 'page_review_' in ident.casefold():
            grouped['page_previews'].append(ident)
        elif caption and re.search(r'(?i)\b(?:figure|fig\.)\s*\d+',caption):
            grouped['verified_captioned'].append(ident)
        else:grouped['unverified'].append(ident)
    return grouped
