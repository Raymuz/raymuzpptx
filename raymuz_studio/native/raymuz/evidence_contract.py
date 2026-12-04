"""Additive, immutable source-evidence contract for M1.

No invented statistics or inferred caption associations. Importing has no side effects.
"""
from __future__ import annotations
from dataclasses import dataclass, asdict
from typing import Optional
import hashlib, json, re
from pathlib import Path

@dataclass(frozen=True)
class SourceRef:
    source_sha256: str
    page: Optional[int] = None
    bbox: Optional[tuple[float,float,float,float]] = None
    text_span: Optional[tuple[int,int]] = None
    extractor: str = 'markflow'
    confidence: Optional[float] = None

@dataclass(frozen=True)
class EvidenceCell:
    text: str
    row: int
    col: int
    row_span: int = 1
    col_span: int = 1
    role: Optional[str] = None
    header_path: tuple[str,...] = ()
    source: Optional[SourceRef] = None

@dataclass(frozen=True)
class EvidenceTable:
    id: str
    label: Optional[str]
    caption: Optional[str]
    cells: tuple[EvidenceCell,...]
    footnotes: tuple[str,...]
    source: SourceRef
    continued_from: Optional[str] = None
    continued_to: Optional[str] = None

@dataclass(frozen=True)
class EvidenceFigure:
    id: str
    label: Optional[str]
    caption: Optional[str]
    asset_path: str
    media_type: str
    source: SourceRef
    cited_by_paragraph_ids: tuple[str,...] = ()

@dataclass(frozen=True)
class EvidenceClaim:
    id: str
    proposition: str
    evidence_ids: tuple[str,...]
    statistic_ids: tuple[str,...]
    source: SourceRef

@dataclass(frozen=True)
class EvidenceStatistic:
    id: str
    table_id: str
    group: str
    category: str
    count: str
    percentage: str
    denominator: str
    source: SourceRef


def digest_file(path):
    h=hashlib.sha256()
    with Path(path).open('rb') as stream:
        for block in iter(lambda:stream.read(1048576), b''):h.update(block)
    return h.hexdigest()


def table_from_rows(table_id, rows, source_ref, *, caption=None, footnotes=(), label=None):
    """Convert already-extracted rows without changing or guessing their values.

    Spans are left at 1 because a rectangular text array does not prove merging.
    A header path is deliberately blank unless a separate extractor verifies it.
    """
    cells=tuple(EvidenceCell(str(value or ''), ri,ci, role=('column_header' if ri==0 else 'data'),source=source_ref)
                for ri,row in enumerate(rows) for ci,value in enumerate(row))
    return EvidenceTable(str(table_id),label,caption,cells,tuple(map(str,footnotes)),source_ref)


def table_rows(table):
    if not table.cells:return []
    width=max(c.col for c in table.cells)+1
    height=max(c.row for c in table.cells)+1
    rows=[['']*width for _ in range(height)]
    for c in table.cells:rows[c.row][c.col]=c.text
    return rows


def scoped_categorical_statistics(table):
    """Extract only verified group-scoped count/percentage rows from a table.

    No inference if required header or group cells are absent. Preserve source text.
    """
    rows=table_rows(table)
    if not rows:return (), ['EMPTY_TABLE']
    header=[x.strip().casefold() for x in rows[0]]
    def index_of(*values):
        return next((i for i,v in enumerate(header) if v in values),None)
    label_i=index_of('variable','category','measure')
    n_i=index_of('n','count')
    percentage_i=index_of('percentage','perc.','percent','%')
    if any(i is None for i in (label_i,n_i,percentage_i)):
        return (), ['UNRECOGNIZED_CATEGORICAL_HEADER']
    group=None;denominator='';stats=[];warnings=[]
    for row in rows[1:]:
        name=row[label_i].strip()
        if not name:continue
        pct=row[percentage_i].strip()
        count=row[n_i].strip()
        if not pct:
            group=name;denominator=count
            continue
        if not group:
            warnings.append('CATEGORY_WITHOUT_GROUP:'+name)
            continue
        sid=f'{table.id}:row:{len(stats)+1}'
        stats.append(EvidenceStatistic(sid,table.id,group,name,count,pct,denominator,table.source))
    return tuple(stats),warnings


def check_table_iii_statistics(stats):
    """Semantic truthset grounded in verified M1 Table III values.

    This M1-specific contract must not silently be applied to other manuscripts.
    """
    expected={
        ('Completed ≥ one quiz','Yes'):('73','51%','143'),
        ('Completed ≥ one quiz','No'):('70','49%','143'),
        ('URM Status','Not URM'):('92','70.2%','131'),
        ('URM Status','URM'):('39','29.8%','131'),
    }
    actual={(x.group,x.category):(x.count,x.percentage,x.denominator) for x in stats}
    return {f'{group}/{category}':actual.get((group,category))==value for (group,category),value in expected.items()}


def save_evidence_ledger(path, *, source_sha256, tables=(), figures=(), claims=(), statistics=(), warnings=()):
    payload={'schema':'raymuz.evidence.v1','source_sha256':source_sha256,
             'tables':[asdict(t) for t in tables],
             'figures':[asdict(f) for f in figures],
             'claims':[asdict(c) for c in claims],
             'statistics':[asdict(s) for s in statistics],
             'warnings':list(warnings),'ready_to_submit':False}
    path=Path(path);path.parent.mkdir(parents=True,exist_ok=True)
    path.write_text(json.dumps(payload,indent=2,ensure_ascii=False),encoding='utf-8')
    return payload
