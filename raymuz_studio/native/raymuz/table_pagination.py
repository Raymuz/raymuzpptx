"""Raymuz deterministic source-table pagination.

Never summarize, truncate, or drop manuscript table cells. A band may repeat
source column 0 as a row identifier, and a page repeats the original header.
Each emitted cell is traceable to its original (row, column) position.
"""
from __future__ import annotations
from dataclasses import dataclass
import math

MAX_COLUMNS = 8
MAX_ROWS_WITH_HEADER = 9
MIN_COL_WIDTH_IN = 1.1


class TablePaginationConflict(ValueError):
    pass


@dataclass(frozen=True)
class TableSegment:
    rows: tuple[tuple[str, ...], ...]
    source_rows: tuple[int, ...]         # zero based, including source header at 0
    source_columns: tuple[int, ...]      # zero based
    page: int
    total_pages: int
    band: int
    total_bands: int


def _source_matrix(rows):
    if not isinstance(rows, (list, tuple)) or not rows:
        raise TablePaginationConflict('Source table is empty or invalid')
    if not isinstance(rows[0], (list, tuple)) or not rows[0]:
        raise TablePaginationConflict('Source table header is empty')
    if any(not isinstance(row, (list, tuple)) for row in rows):
        raise TablePaginationConflict('Source table contains a non-row value')
    ncols = max(len(row) for row in rows)
    if ncols > 200 or len(rows) > 2000:
        raise TablePaginationConflict('Table requires separate review: exceeds 200 columns or 2000 rows')
    return [tuple(str(row[col] if col < len(row) else '') for col in range(ncols)) for row in rows]


def effective_columns(width_inches):
    if width_inches <= 0:
        raise TablePaginationConflict('Invalid PowerPoint table width')
    return max(1, min(MAX_COLUMNS, math.floor(width_inches / MIN_COL_WIDTH_IN)))


def paginate_table(rows, width_inches=11.0):
    original = _source_matrix(rows)
    ncols = len(original[0]); nrows = len(original)
    maxcols = effective_columns(width_inches)
    if ncols <= maxcols:
        bands = [tuple(range(ncols))]
    elif maxcols < 2:
        raise TablePaginationConflict('Insufficient slide width for wide table and its identifier column')
    else:
        # Repeat column 0 so the rows remain identifiable in horizontal bands.
        bands = [tuple(range(maxcols))]
        rest = list(range(maxcols, ncols))
        bands.extend(tuple([0] + rest[i:i+maxcols-1]) for i in range(0, len(rest), maxcols-1))
    if nrows == 1:
        groups = [tuple([0])]
    else:
        groups = [tuple([0] + list(range(i, min(i + MAX_ROWS_WITH_HEADER - 1, nrows))))
                  for i in range(1, nrows, MAX_ROWS_WITH_HEADER - 1)]
    pending = []
    # Group pages by source row range; all column bands for the same rows stay adjacent.
    for row_ids in groups:
        for ib, columns in enumerate(bands, 1):
            matrix = tuple(tuple(original[r][c] for c in columns) for r in row_ids)
            pending.append((matrix, row_ids, columns, ib))
    total = len(pending)
    return [TableSegment(matrix, row_ids, columns, idx, total, band, len(bands))
            for idx, (matrix, row_ids, columns, band) in enumerate(pending, 1)]


def paginate_expected_cells(rows, segments):
    """Raise when any non-repeated source cell would be silently omitted."""
    original = _source_matrix(rows)
    expected = {(ri, ci, text) for ri, row in enumerate(original) for ci, text in enumerate(row)}
    actual = {(ri, ci, segment.rows[rpos][cpos])
              for segment in segments
              for rpos, ri in enumerate(segment.source_rows)
              for cpos, ci in enumerate(segment.source_columns)}
    if not expected.issubset(actual):
        missing = expected - actual
        raise TablePaginationConflict(f'{len(missing)} source table cells were not preserved')
    return {'source_rows': len(original), 'source_columns': len(original[0]),
            'source_cells': len(expected), 'covered_source_cells': len(expected),
            'pages': len(segments),
            'long_cells_for_visual_review': sum(len(text)>90 for row in original for text in row),
            'max_cell_characters': max((len(text) for row in original for text in row),default=0),
            'repeated_identifier_column': len(segments) > 1 and any(s.total_bands > 1 for s in segments)}


def estimated_table_pages(rows, aspect_ratio='16:9'):
    # Minimum content widths of Raymuz supplied styles, rounded down for safety.
    width = 7.9 if aspect_ratio == '4:3' else 11.15
    return len(paginate_table(rows, width))
