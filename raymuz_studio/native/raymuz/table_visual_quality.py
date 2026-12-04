"""Source-grounded, presentation-only adaptive table design.

Never edits extracted table cells or the source document. Insertion of any
editorial panel is optional and all values are traceable to source cells.
"""
from __future__ import annotations
from math import ceil


def semantic_table_role(rows):
    """Classify a *display segment* conservatively using visible source cells."""
    data = [[str(c).strip() for c in row] for row in rows]
    has_categorical_header = any(len(r) >= 3 and r[0].casefold()=='variable'
        and r[1].casefold()=='n' and r[2].casefold() in {'perc.','percent','percentage','%'}
        for r in data[1:])
    continuous = any(any(x for x in row[3:]) for row in data[1:])
    categorical_words = any(any(term in row[0].casefold() for term in ('viewed ≥', 'completed ≥','urm status', 'not urm'))
        for row in data[1:] if row)
    if continuous and has_categorical_header:
        return 'mixed'
    if has_categorical_header or (not continuous and categorical_words):
        return 'categorical'
    if continuous:
        return 'continuous'
    return 'other'


def semantic_panel_heading(role):
    return {'mixed':'Summary statistics and categorical measures',
            'categorical':'Categorical measures — counts and percentages',
            'continuous':'Summary statistics'}.get(role,'')


def adaptive_column_widths(rows,total_width):
    """Allocate extra width to descriptive labels while keeping source column count.

    Empty columns are not hidden: their original source headers and cells remain
    in the editable native PowerPoint matrix for exact round-trip verification.
    """
    ncols = max(len(row) for row in rows)
    if not ncols:return []
    if ncols == 1:return [float(total_width)]
    data=[[str(row[j]) if j<len(row) else '' for j in range(ncols)] for row in rows]
    role=semantic_table_role(rows)
    if (role=='categorical' and ncols>3
        and data[0][:3]==['Variable','N','Percentage']
        and all(not any(r[col].strip() for r in data) for col in range(3,ncols))):
        # Native source remains seven columns wide, but the four completely
        # empty columns are narrow instead of occupying visual table space.
        # LibreOffice expands near-zero native columns. Give the preserved
        # empty columns a stable, narrow width, then visually mask only them.
        weights=[2.4,1.0,1.5]+[.001]*(ncols-3)
        unit=float(total_width)/sum(weights)
        return [unit*w for w in weights]
    # Wider first column is especially important for variable/measure names.
    label_weight=2.05 if ncols>=6 else 1.50
    weights=[label_weight]
    for col in range(1,ncols):
        max_len=max((len(r[col]) for r in data[1:]),default=0)
        weight=1.0 + min(0.7,max_len/40)
        if role=='categorical' and col >= 3 and not any(r[col].strip() for r in data[1:]):
            weight=.82  # still readable source header and retained native cell
        weights.append(weight)
    unit=float(total_width)/sum(weights)
    return [unit*w for w in weights]


def complete_source_caption(kind,ex,plan,profile):
    """Retain the entire source-supported caption with provenance.

    The legacy implementation used caption[:115], losing manuscript meaning.
    This replacement is used in quality-first mode only.
    """
    from .citations import source_exhibit_caption,source_exhibit_public_label,source_exhibit_caption_body
    if not profile.get('academic_quality_mode'):
        return source_exhibit_caption(kind,ex,plan,profile)
    if kind=='table' and not profile.get('cite_tables'):return ''
    if kind=='figure' and not profile.get('cite_figures'):return ''
    public=source_exhibit_public_label(kind,ex)
    body=source_exhibit_caption_body(kind,ex)
    out=public+(' — '+body if body else '')
    out+=' — Source: uploaded manuscript'
    if ex.get('page'):
        out+=f', p. {ex["page"]}'
    elif ex.get('section') and not str(ex['section']).startswith('Unresolved'):
        out+=f', {ex["section"]}'
    external=ex.get('source_ref_number')
    mapping=(plan.get('citation_manifest') or {}).get('citation_number_map',{})
    if external is not None and str(external) in mapping:
        out+=f' [{mapping[str(external)]}]'
    elif external is not None:
        out+=' · external citation unresolved'
    return out


def caption_layout(caption,width,height):
    """Estimate a bottom-caption box; never truncate source text."""
    length=len(str(caption))
    font=10.5 if length<=320 else 9.5
    chars_per_line=max(45,int(width*15*(10.5/font)))
    lines=max(1,ceil(length/chars_per_line))
    required=.21*lines+.18
    # Within available slide height, allow up to 1.35 in before footer.
    caption_height=min(1.35,max(.48,required))
    footer_top=height-.48
    caption_y=footer_top-.15-caption_height
    return dict(y=caption_y,height=caption_height,size=font,estimated_lines=lines,
                likely_overflow=required>caption_height)


def grounded_table3_highlights(table):
    """Optional four-card view from original Table 3 cells only.

    This is *descriptive*, not a new treatment-effect estimate. Rows and source
    coordinates are recorded for every fact. If source structure differs, omit.
    """
    rows=table.get('rows') or []
    if len(rows)<10 or len(rows[0])<3:return []
    facts=[]
    for i,row in enumerate(rows):
        name=str(row[0]).casefold().strip() if row else ''
        if name=='exam question score' and len(row)>=3:
            facts.append({'label':'Mean exam question score','value':str(row[2]),
                          'detail':f'N = {row[1]}','source_row':i,'source_cols':[0,1,2]})
        elif name=='page views' and len(row)>=3:
            facts.append({'label':'Mean pages viewed','value':str(row[2]),
                          'detail':f'N = {row[1]}','source_row':i,'source_cols':[0,1,2]})
        elif ('viewed ≥ one page' in name or 'viewed \x15 one page' in name) and i+1<len(rows):
            nxt=rows[i+1]
            if str(nxt[0]).casefold()=='yes' and len(nxt)>2:
                facts.append({'label':'Viewed ≥ one page','value':str(nxt[2]),
                              'detail':f'{nxt[1]} of {row[1]} students',
                              'source_row':i+1,'source_cols':[0,1,2], 'group_header_row':i})
        elif ('completed ≥ one quiz' in name or 'completed \x15 one quiz' in name) and i+1<len(rows):
            nxt=rows[i+1]
            if str(nxt[0]).casefold()=='yes' and len(nxt)>2:
                facts.append({'label':'Completed ≥ one quiz','value':str(nxt[2]),
                              'detail':f'{nxt[1]} of {row[1]} students',
                              'source_row':i+1,'source_cols':[0,1,2], 'group_header_row':i})
    # No invented data. A sparse/ambiguous table should not generate a summary.
    return facts[:4] if len(facts)>=3 else []



def semantic_continuation_display(source_rows, part):
    """Return source-grounded display rows for a categorical continuation.

    Only a *repeated copy* of the numeric header may be replaced, and only if
    the original table has an explicit internal `Variable | N | Perc.` heading.
    The original numeric header is still shown verbatim on its first slide;
    all nonheader cells remain identical and individually verifiable.
    """
    original = [[str(c) for c in row] for row in source_rows]
    rows = tuple(tuple(str(c) for c in r) for r in part.rows)
    if part.page <= 1 or len(rows)<2 or len(rows[0])<3 or not original:
        return rows, None
    if not part.source_rows or part.source_rows[0] != 0:
        return rows, None
    if len(original[0]) < 3 or original[0][2].strip().casefold() != 'mean':
        return rows, None
    category_positions=[i for i,r in enumerate(original[1:],1)
        if len(r)>2 and r[0].strip().casefold()=='variable'
        and r[1].strip().casefold()=='n'
        and r[2].strip().casefold() in {'perc.','percent','percentage','%'}]
    if len(category_positions)!=1:
        return rows, None
    header_source=category_positions[0]
    if min(part.source_rows[1:]) <= header_source:
        return rows, None
    if any(any(str(original[ri][ci]).strip() for ci in range(3,len(original[ri])))
           for ri in part.source_rows[1:]):
        return rows, None
    cols=part.source_columns
    if cols[:3] != (0,1,2) or len(cols)!=len(rows[0]):
        return rows, None
    # Percentage is the unabbreviated editorial rendering of the source's Perc.
    adapted_header=('Variable','N','Percentage')+tuple('' for _ in cols[3:])
    updated=(adapted_header,)+rows[1:]
    audit={'status':'SOURCE_GROUNDED_CATEGORICAL_CONTINUATION',
           'page':part.page, 'source_header_row':header_source,
           'replaced_repeated_numeric_header':list(rows[0]),
           'display_header':list(adapted_header),
           'canonical_numeric_header_still_on_first_page':True,
           'nonheader_cells_unchanged':True}
    return updated,audit
