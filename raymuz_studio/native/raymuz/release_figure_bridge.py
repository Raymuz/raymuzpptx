"""Guarded integration of the verified V4.2 figure proof into the Studio callback.

This is deliberately *not* a generic figure-layout engine. Other manuscripts
keep their original outputs; the bridge records not_applicable and must not
claim figure-placement acceptance for arbitrary papers.
"""
from __future__ import annotations
import hashlib, json, shutil, subprocess
from pathlib import Path
from .figure_narration_v42 import integrate_verified_figures

SOURCE_SHA = "039691319eaf37667f792d479c9dbe74ff9b550e234e8f0ccee30b50db8b4290"

def _sha(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()

def apply_verified_figure_bridge(output, manuscript):
    """Update successful Studio output only for the exact verified source.

    Raises for a failed eligible proof, so the callback cannot silently serve
    the original known-defective figure placement and claim success.
    """
    if not isinstance(output, dict):
        raise TypeError('Raymuz build output must be a mapping')
    source=Path(str(manuscript))
    if not source.is_file() or _sha(source)!=SOURCE_SHA:
        output['figure_bridge']={'status':'not_applicable',
              'reason':'V4.2 proof limited to the verified research fixture; generic source figure review unchanged'}
        return output
    job=Path(output['job_dir'])
    inventory=job/'ingestion/manuscript_inventory.json'
    if not inventory.is_file():
        raise RuntimeError('V42_ELIGIBLE_INVENTORY_MISSING')
    data=json.loads(inventory.read_text(encoding='utf-8'))
    data['source_path']=str(source)
    data['source_sha256']=SOURCE_SHA
    figures={f.get('id'):f for f in data.get('figures',[]) if isinstance(f,dict)}
    for ident,page in [('FIGURE_002',4),('FIGURE_008',11)]:
        record=figures.get(ident)
        if not record or int(record.get('page',-1))!=page:
            raise RuntimeError('V42_ELIGIBLE_FIGURE_PROVENANCE_MISSING:'+ident)
        asset=job/'ingestion/exhibits'/f'{ident}.png'
        if not asset.is_file() or not record.get('source_sha256') or _sha(asset)!=record['source_sha256']:
            raise RuntimeError('V42_ELIGIBLE_FIGURE_BYTES_MISMATCH:'+ident)
        if record.get('source_xref') is None:
            raise RuntimeError('V42_ELIGIBLE_FIGURE_XREF_MISSING:'+ident)
        record['path']=str(asset)

    original=Path(output['pptx_path'])
    if not original.is_file():
        raise RuntimeError('V42_ELIGIBLE_PPTX_MISSING')
    root=job/'output'/'v42_figure_bridge'
    if root.exists():
        raise RuntimeError('V42_FIGURE_BRIDGE_OUTPUT_ALREADY_EXISTS')
    root.mkdir(parents=True)
    corrected=root/(original.stem+'_figures_integrated.pptx')
    shutil.copy2(original,corrected)
    evidence=integrate_verified_figures(corrected,data,root,source_pdf=source)
    if len(evidence.get('records',[]))!=2 or not all(r.get('embedded_image_unchanged') and r.get('full_caption_source_verified') for r in evidence['records']):
        raise RuntimeError('V42_FIGURE_BRIDGE_PROVENANCE_HOLD')

    # Regenerate PDF from the *corrected* PowerPoint. Never return a stale PDF.
    pdf_dir=root/'pdf';pdf_dir.mkdir()
    lo=shutil.which('libreoffice') or shutil.which('soffice')
    if not lo: raise RuntimeError('V42_FIGURE_BRIDGE_LIBREOFFICE_MISSING')
    cmd=[lo,'-env:UserInstallation=file:///tmp/raymuz_v42_bridge_lo',
         '--headless','--convert-to','pdf','--outdir',str(pdf_dir),str(corrected)]
    result=subprocess.run(cmd,capture_output=True,text=True,timeout=180)
    corrected_pdf=pdf_dir/(corrected.stem+'.pdf')
    if result.returncode or not corrected_pdf.is_file():
        raise RuntimeError('V42_FIGURE_BRIDGE_PDF_HOLD:'+result.stderr[-400:])
    import pymupdf
    from pptx import Presentation
    deck=Presentation(str(corrected))
    previews=[]
    render_dir=root/'previews';render_dir.mkdir()
    with pymupdf.open(corrected_pdf) as pdf:
        if len(pdf)!=len(deck.slides):
            raise RuntimeError('V42_FIGURE_BRIDGE_PDF_SLIDE_PARITY_HOLD')
        for i,page in enumerate(pdf):
            path=render_dir/f'slide_{i+1:03d}.png'
            page.get_pixmap(matrix=pymupdf.Matrix(1.2,1.2),alpha=False).save(str(path))
            previews.append(str(path))
    original_output={'pptx_path':output.get('pptx_path'), 'pdf_path':output.get('pdf_path'),
                     'quality_report_path':output.get('quality_report_path')}
    output['pptx_path']=str(corrected)
    output['pdf_path']=str(corrected_pdf)
    output['pptx_download_path']=str(corrected)
    output['pdf_download_path']=str(corrected_pdf)
    output['preview_paths']=previews
    output['figure_bridge']={'status':'applied_verified_fixture',
                            'original_outputs_unchanged':True,
                            'source_sha256':SOURCE_SHA,
                            'corrected_figure_count':2,
                            'figure_audit':str(root/'V42_FIGURE_NARRATION_AUDIT.json'),
                            'academic_certified':False,
                            'previous_output_paths':original_output}
    # Reflect successful post-processing in a *new* quality report, preserving the original.
    quality_path=root/'studio_quality_report_integrated.json'
    original_q=Path(original_output['quality_report_path']) if original_output['quality_report_path'] else None
    if original_q is not None and original_q.is_file():
        quality=json.loads(original_q.read_text(encoding='utf-8'))
    else:
        quality={}
    quality.update({'pptx_path':str(corrected), 'pdf_path':str(corrected_pdf),
                    'preview_paths':previews,'figure_bridge':output['figure_bridge'],
                    'academic_certified':False})
    quality_path.write_text(json.dumps(quality,indent=2,default=str),encoding='utf-8')
    output['quality_report_path']=str(quality_path)
    return output
