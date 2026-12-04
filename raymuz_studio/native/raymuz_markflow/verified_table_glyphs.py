"""Publisher-verified source-only table glyph display mappings.

M1/source-only: preserve original PDF and extracted manifest byte-for-byte.
PLOS ONE DOI 10.1371/journal.pone.0315318, Table 3, original rows:
  "Viewed ≥ one page" and "Completed ≥ one quiz".
Never guess or globally map XML/PDF control U+0015 to ≥ in other documents.
"""
from __future__ import annotations
from copy import deepcopy

PLOS_SOURCE_SHA256 = '039691319eaf37667f792d479c9dbe74ff9b550e234e8f0ccee30b50db8b4290'
PROVENANCE = 'https://journals.plos.org/plosone/article?id=10.1371/journal.pone.0315318'
VERIFIED_ROWS = (
    (6, 'Viewed \x15 one page', 'Viewed ≥ one page'),
    (9, 'Completed \x15 one quiz', 'Completed ≥ one quiz'),
)

def apply_verified_table_glyphs(doc: dict) -> tuple[dict, dict]:
    """Return presentation-only copy plus immutable-source audit.

    For the accepted PLOS source, any unexpected row position or text fails
    closed. For unrelated manuscripts, return a copy with no substitutions.
    """
    edited = deepcopy(doc)
    original_sha = str(doc.get('source_sha256', ''))
    audit = {
        'version': 'M1_VERIFIED_SOURCE_GLYPH_DISPLAY_1',
        'source_sha256': original_sha,
        'source_manuscript_mutated': False,
        'extracted_manifest_mutated': False,
        'scope': 'IN_MEMORY_PRESENTATION_DISPLAY_ONLY',
        'source_proof': PROVENANCE,
        'source_table': 'Table 3 — Summary statistics',
        'mapping_entries': [],
    }
    if original_sha != PLOS_SOURCE_SHA256:
        audit['status'] = 'NO_SOURCE_SPECIFIC_VERIFIED_MAPPING'
        return edited, audit
    matches = [t for t in edited.get('tables', []) if t.get('id') == 'TABLE_003']
    if len(matches) != 1:
        raise ValueError('Verified PLOS glyph mapping HOLD: expected exactly one TABLE_003')
    table = matches[0]
    for row_index, before, after in VERIFIED_ROWS:
        rows = table.get('rows', [])
        if row_index >= len(rows) or not rows[row_index] or str(rows[row_index][0]) != before:
            got = str(rows[row_index][0]) if row_index < len(rows) and rows[row_index] else '<absent>'
            raise ValueError('Verified PLOS glyph mapping HOLD: unexpected TABLE_003 row '
                             f'{row_index}: {got!r} vs verified {before!r}')
    for row_index, before, after in VERIFIED_ROWS:
        table['rows'][row_index][0] = after
        audit['mapping_entries'].append({
            'table_id':'TABLE_003', 'source_row':row_index, 'source_column':0,
            'original_value':before, 'display_value':after,
            'verified_symbol':'≥', 'original_source_preserved':True,
            'source_table_cell_presentation_verified':False,
        })
    audit['status'] = 'TWO_PUBLISHED_TABLE_3_GLYPHS_VERIFIED_FOR_DISPLAY'
    return edited, audit
