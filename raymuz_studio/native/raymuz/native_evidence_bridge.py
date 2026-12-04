"""Native MarkFlow evidence capture and PowerPoint quality audit.

Always an additive audit. Source tables, figure assets and narration are never
rewritten. Unknown cell-level coordinates are explicitly left unknown.
"""
from __future__ import annotations
from dataclasses import asdict
from pathlib import Path
import hashlib, json, re
from .evidence_contract import (SourceRef, EvidenceFigure, table_from_rows,
    save_evidence_ledger, scoped_categorical_statistics)


def _sha(path):
    h=hashlib.sha256()
    with Path(path).open('rb') as f:
        for chunk in iter(lambda:f.read(1048576), b''):h.update(chunk)
    return h.hexdigest()


def capture_native_inventory(doc, output):
    """Capture authoritative MarkFlow inventory before planner/renderer.

    Page provenance attested at table/figure level only when source exposes it;
    cell bounding boxes and hierarchical header paths are not fabricated.
    """
    output=Path(output);output.mkdir(parents=True,exist_ok=True)
    source=doc.get('source_path')
    sha=doc.get('source_sha256')
    if not sha or (source and (_sha(source)!=sha)):
        raise ValueError('NATIVE_EVIDENCE_SOURCE_SHA_MISMATCH')
    tables=[];figures=[];issues=[];stat=[];table_integrity=[]
    for t in doc.get('tables', []):
        source_ref=SourceRef(sha,page=t.get('page') if isinstance(t.get('page'),int) else None,
                             extractor='markflow_verified_inventory')
        rows=t.get('rows',[])
        if not isinstance(rows,list) or any(not isinstance(r,list) for r in rows):
            issues.append('INVALID_SOURCE_ROWS:'+str(t.get('id')));continue
        # Roundtrip copies exact source strings. Do not make source-data corrections.
        table=table_from_rows(str(t.get('id','UNKNOWN')),rows,source_ref,
            caption=t.get('source_caption') or t.get('caption'),label=t.get('label'),
            footnotes=t.get('footnotes') or ())
        tables.append(table)
        check=[[c.text for c in table.cells if c.row==ri] for ri in range(len(rows))]
        ok=check==[[str(v or '') for v in r] for r in rows]
        table_integrity.append({'id':table.id,'roundtrip':ok,'source_page':source_ref.page,
             'cells':len(table.cells),'cell_bbox_attested':False})
        if not ok:issues.append('SOURCE_TABLE_ROUNDTRIP:'+table.id)
        # Extract only when canonical table has recognized grouping structure.
        st,warnings=scoped_categorical_statistics(table)
        if not warnings:stat.extend(st)
    statuses={'research_figure':[],'caption_linked_review_required':[],'page_review_preview':[],'unverified':[]}
    for f in doc.get('figures',[]):
        ident=str(f.get('id') or '')
        asset=f.get('path') or f.get('asset_path')
        if not asset or not Path(asset).is_file():
            issues.append('FIGURE_ASSET_MISSING:'+ident);continue
        if f.get('source_sha256') and _sha(asset)!=f['source_sha256']:
            issues.append('FIGURE_SHA_MISMATCH:'+ident);continue
        caption=str(f.get('source_caption') or f.get('caption') or '').strip()
        if ident.startswith('PAGE_REVIEW_'):
            category='page_review_preview'
        elif (not f.get('source_equation') and
              re.search(r'\b(?:fig(?:ure)?\.?\s*\d+)\b',caption,re.I)):
            category='caption_linked_review_required' if f.get('review_required',True) else 'research_figure'
        else:category='unverified'
        statuses[category].append(ident)
        figures.append(EvidenceFigure(ident,f.get('label'),caption or None,str(asset),
          Path(asset).suffix.lstrip('.').lower() or 'unknown',
          SourceRef(sha,page=f.get('page') if isinstance(f.get('page'),int) else None,
            extractor='markflow_verified_inventory'),()))
    ledger=save_evidence_ledger(output/'NATIVE_SOURCE_EVIDENCE_LEDGER.json',
       source_sha256=sha,tables=tables,figures=figures,statistics=stat,warnings=issues)
    audit={'source_sha256':sha,'table_count':len(tables),
      'table_cell_count':sum(len(x.cells) for x in tables),'table_source_roundtrip':all(x['roundtrip'] for x in table_integrity),
      'tables':table_integrity,'figures_by_status':statuses,
      'cell_bbox_provenance_status':'NOT_ATTESTED_BY_MARKFLOW_INVENTORY',
      'header_path_provenance_status':'NOT_ATTESTED_BY_MARKFLOW_INVENTORY',
      'blocking_integrity_issues':issues,'ready_to_submit':False}
    (output/'NATIVE_SOURCE_EVIDENCE_AUDIT.json').write_text(json.dumps(audit,indent=2,ensure_ascii=False),encoding='utf8')
    if issues:raise ValueError('NATIVE_EVIDENCE_INVENTORY_INVALID:'+str(issues[:3]))
    return audit


def audit_native_presentation(deck,output,source_audit):
    """Native end-of-render audit, always separate from the presentation itself."""
    from .academic_quality_gate import presentation_audit, table_iii_semantic_validation
    output=Path(output)
    narration=presentation_audit(deck)
    table3=table_iii_semantic_validation(deck) if any(
      'TABLE III' in s.text.upper() for slide in deck.slides for s in slide.shapes if s.has_text_frame
    ) else {'applicable':False}
    source_table_verified=bool(source_audit.get('table_source_roundtrip'))
    issues=[]
    if not source_table_verified:issues.append('SOURCE_TABLE_ROUNDTRIP')
    if table3.get('applicable',True) and not (table3['data_pass'] and table3['notes_pass']):
        issues.append('TABLE_III_GROUP_STATISTICAL_ATTRIBUTION')
    if narration['narration_duration_review_required']:
        issues.append('NARRATION_DURATION_REVIEW')
    report={'schema':'raymuz.native.evidence.v1','native_integration_executed':True,
        'source_table_roundtrip':source_table_verified,'table_iii':table3,
        'narration':{'speaker_note_words':narration['speaker_note_words'],
          'estimated_minutes':narration['estimated_minutes_at_wpm'],
          'requested_minutes':narration['requested_minutes'],
          'short_exhibit_notes':narration['note_flags']},
        'academic_holds':issues,
        'source_cell_bbox_provenance_verified':False,
        'native_renderer_redesigned':False,
        'native_narration_expansion_implemented':False,
        'microsoft_powerpoint_visual_approved':False,
        'ready_to_submit':False,'production_modified':False}
    (output/'NATIVE_PRESENTATION_EVIDENCE_AUDIT.json').write_text(json.dumps(report,indent=2,ensure_ascii=False),encoding='utf8')
    return report
