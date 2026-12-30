"""Presentation/evidence separation; preserves full manuscript inventory."""
from __future__ import annotations
from copy import deepcopy
from pathlib import Path
import hashlib, json, zipfile


def prepare_presentation_evidence(source_doc, reviewed_doc, profile, work, manuscript_path):
    work=Path(work)
    out=work/'output';out.mkdir(parents=True,exist_ok=True)
    src=Path(manuscript_path)
    original_tables=list(source_doc.get('tables',[]))
    original_figures=list(source_doc.get('figures',[]))
    # The preset controls prose density. Keep the source exhibits in both decks.
    presentation_doc=deepcopy(reviewed_doc)
    presentation_doc['tables']=deepcopy(original_tables)
    # PDF extraction review-only full-page bitmaps are not necessarily original figures.
    presentation_doc['figures']=deepcopy([f for f in original_figures if not str(f.get('id','')).startswith('PAGE_REVIEW_')])
    profile['include_all_exhibits']=True
    chosen=presentation_doc['tables']+presentation_doc['figures']
    audit={'policy':'COMPLETE_SOURCE_PRESENTATION' if profile.get('complete_source_mode') else 'CONCISE_WITH_SOURCE_EXHIBITS','original_tables':len(original_tables),
           'original_figures':len(original_figures),'tables_in_deck':len(presentation_doc['tables']),
           'figures_in_deck':len(presentation_doc['figures']),'evidence_preserved':True,
           'source_exhibit_ids':[str(x.get('id')) for x in original_tables+original_figures],
           'in_deck_exhibit_ids':[str(x.get('id')) for x in chosen],
           'review_only_ids':[str(x.get('id')) for x in original_figures if str(x.get('id','')).startswith('PAGE_REVIEW_')]}
    inventory={'source_sha256':hashlib.sha256(src.read_bytes()).hexdigest(),
               'source_filename':src.name,'source_document':source_doc,'presentation_evidence_audit':audit}
    zpath=out/'Raymuz_Complete_Source_Evidence.zip'
    # Zip entries are fixed, not derived from untrusted filenames.
    with zipfile.ZipFile(zpath,'w',zipfile.ZIP_DEFLATED) as z:
        z.write(src,'original_manuscript'+src.suffix.lower())
        z.writestr('source_inventory.json',json.dumps(inventory,indent=2,ensure_ascii=False,default=str))
        for i,fig in enumerate(original_figures,1):
            path=Path(str(fig.get('path') or ''))
            if path.is_file() and path.is_file():
                z.write(path,f'figures/{i:04d}'+path.suffix.lower())
    with zipfile.ZipFile(zpath) as z:
        assert z.testzip() is None
        assert any(n.startswith('original_manuscript') for n in z.namelist())
        check=json.loads(z.read('source_inventory.json'))
        assert len(check['source_document'].get('tables',[]))==len(original_tables)
        assert len(check['source_document'].get('figures',[]))==len(original_figures)
    audit['archive_path']=str(zpath)
    (out/'SOURCE_EVIDENCE_POLICY.json').write_text(json.dumps(audit,indent=2),encoding='utf8')
    return presentation_doc,audit
