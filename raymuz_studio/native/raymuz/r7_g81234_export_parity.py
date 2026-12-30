"""G8.12.34 final-artifact preview/export reconciliation.

Read-only with respect to original PPTX and PDF. Regenerates previews from the
exact final PDF, writes an audit, and rebinds the output contract before download.
Does not claim semantic equivalence or citation authenticity.
"""
from __future__ import annotations
import hashlib, json, os, re, shutil, tempfile, unicodedata
from pathlib import Path
from pptx import Presentation


def _path(value):
    if isinstance(value, dict):
        value=value.get('path') or value.get('name')
    return Path(os.fspath(value)) if value else None


def _sha(p):
    h=hashlib.sha256()
    with open(p,'rb') as f:
        for block in iter(lambda:f.read(1024*1024),b''):h.update(block)
    return h.hexdigest()


def _norm(s):
    return re.sub(r'\s+',' ',unicodedata.normalize('NFKC',str(s or '')).casefold()).strip()


def _slide_strings(slide):
    out=[]
    for shape in slide.shapes:
        if getattr(shape,'has_text_frame',False) and shape.text.strip():
            out.extend([p.text.strip() for p in shape.text_frame.paragraphs if p.text.strip()])
        if getattr(shape,'has_table',False):
            for row in shape.table.rows:
                for cell in row.cells:
                    if cell.text.strip():out.append(cell.text.strip())
    return out


def _metadata_report(output, audit, path):
    prev=_path(output.get('quality_report_path'))
    original={}
    if prev and prev.is_file():
        try:
            loaded=json.loads(prev.read_text(encoding='utf8'))
            if isinstance(loaded,dict):original=loaded
        except (OSError,ValueError):pass
    original.update({
        'actual_slides':audit['pptx_slides'],
        'pdf_page_count':audit['pdf_pages'],
        'preview_paths':audit['preview_paths'],
        'final_export_parity':{k:v for k,v in audit.items() if k!='preview_paths'},
        'pptx_path':audit['pptx_path'],'pdf_path':audit['pdf_path'],
    })
    dest=path/'final_quality_report.json'
    dest.write_text(json.dumps(original,indent=2,default=str,ensure_ascii=False),encoding='utf8')
    return dest


def finalize_export_parity(output, *, preview_scale=1.5, require_pdf=True):
    """Reconcile the FINAL files (after all mutation/figure bridges).

    Strong checks: readable saved PPTX/PDF; exact count/order; preview pixel bytes
    generated from each PDF page, hashes and paths; no missing preview. Text
    coverage is diagnostic, not falsely claimed as certified semantic identity.
    """
    if not isinstance(output,dict):raise TypeError('FINAL_OUTPUT_NOT_MAPPING')
    pptx=_path(output.get('pptx_path'))
    pdf=_path(output.get('pdf_path'))
    if not pptx or not pptx.is_file():raise RuntimeError('FINAL_PARITY_PPTX_MISSING')
    if not pdf or not pdf.is_file():
        if require_pdf:raise RuntimeError('FINAL_PARITY_PDF_MISSING')
        return output
    if pptx.resolve()==pdf.resolve():raise RuntimeError('FINAL_PARITY_INVALID_ARTIFACT_PATHS')
    pres=Presentation(str(pptx));slide_count=len(pres.slides)
    if slide_count<1:raise RuntimeError('FINAL_PARITY_EMPTY_PRESENTATION')
    try:import pymupdf as fitz
    except ImportError:import fitz
    with fitz.open(str(pdf)) as doc:
        if len(doc)!=slide_count:
            raise RuntimeError('FINAL_PARITY_PAGE_COUNT_MISMATCH:pptx=%s,pdf=%s'%(slide_count,len(doc)))
        before_pptx,before_pdf=_sha(pptx),_sha(pdf)
        missing_text=[];pdf_text=[]
        for i,(slide,page) in enumerate(zip(pres.slides,doc),1):
            text=_norm(page.get_text(sort=True));pdf_text.append(text)
            for line in _slide_strings(slide):
                n=_norm(line)
                if len(n)>30 and n not in text and len(missing_text)<100:
                    missing_text.append({'slide':i,'text':line[:160]})
        root=pptx.parent/('G81234_PARITY_'+before_pdf[:16]);root.mkdir(parents=True,exist_ok=True)
        staging=Path(tempfile.mkdtemp(prefix='g81234_previews_',dir=root))
        try:
            previews=[];image_hashes=[]
            for i,page in enumerate(doc,1):
                path=staging/f'slide_{i:04d}.png'
                page.get_pixmap(matrix=fitz.Matrix(preview_scale,preview_scale),alpha=False).save(str(path))
                if not path.is_file() or path.stat().st_size<200:
                    raise RuntimeError('FINAL_PARITY_PREVIEW_MISSING:'+str(i))
                previews.append(path);image_hashes.append(_sha(path))
            if _sha(pptx)!=before_pptx or _sha(pdf)!=before_pdf:
                raise RuntimeError('FINAL_PARITY_ARTIFACT_CHANGED_DURING_RENDER')
            final_dir=root/'previews'
            if final_dir.exists():shutil.rmtree(final_dir)
            os.replace(staging,final_dir)
            paths=[str(final_dir/p.name) for p in previews]
        finally:
            if staging.exists():shutil.rmtree(staging)
    if len(paths)!=slide_count or any(not Path(p).is_file() for p in paths):
        raise RuntimeError('FINAL_PARITY_PREVIEW_COUNT_OR_FILE_HOLD')
    if [_sha(Path(p)) for p in paths]!=image_hashes:
        raise RuntimeError('FINAL_PARITY_PREVIEW_HASH_HOLD')
    audit={
        'decision':'FINAL_PPTX_PDF_PREVIEW_PARITY_PASS__TEXT_COVERAGE_REVIEW_SEPARATE',
        'pptx_path':str(pptx),'pdf_path':str(pdf),
        'pptx_sha256':before_pptx,'pdf_sha256':before_pdf,
        'pptx_slides':slide_count,'pdf_pages':slide_count,
        'preview_count':len(paths),'preview_paths':paths,
        'preview_sha256':image_hashes,
        'pptx_text_not_contiguous_in_pdf':missing_text,
        'text_coverage_certified':not bool(missing_text),
        'visual_equivalence_certified':False,
        'reference_truth_certified':False,
    }
    outdir=Path(paths[0]).parent.parent
    receipt_path=outdir/'FINAL_PARITY_AUDIT.json'
    receipt_path.write_text(json.dumps(audit,indent=2,ensure_ascii=False),encoding='utf8')
    # Only return a fully reconciled output after all checks succeed.
    output['actual_slides']=slide_count
    output['pdf_page_count']=slide_count
    output['preview_paths']=paths
    output['final_export_parity_path']=str(receipt_path)
    output['final_export_parity_decision']=audit['decision']
    output['quality_report_path']=str(_metadata_report(output,audit,outdir))
    return output
