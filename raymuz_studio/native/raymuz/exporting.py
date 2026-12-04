"""Headless LibreOffice PPTX->PDF export and slide thumbnails.
The PDF is obtained from the final generated PPTX, never separately reconstructed.
"""
from __future__ import annotations
from pathlib import Path
import json, subprocess, tempfile, shutil

def pdf_capability():
    binary=shutil.which('libreoffice') or shutil.which('soffice')
    return {'available':bool(binary),'converter':binary or None,
            'message':'LibreOffice detected' if binary else 'PDF conversion requires LibreOffice/soffice (install in Colab before export)'}

def convert_pptx_to_pdf(pptx_path,out_dir=None,timeout=180):
    src=Path(pptx_path).resolve()
    if not src.is_file() or src.suffix.lower()!='.pptx':raise ValueError('A completed PPTX is required for PDF export')
    bin_=pdf_capability()['converter']
    if not bin_:raise RuntimeError('PDF export unavailable: LibreOffice/soffice not installed. PPTX can still be downloaded.')
    folder=Path(out_dir or src.parent);folder.mkdir(parents=True,exist_ok=True)
    with tempfile.TemporaryDirectory(prefix='raymuz_lo_') as temp:
        profile=(Path(temp)/'userprofile').as_uri()
        cmd=[bin_,f'-env:UserInstallation={profile}','--headless','--convert-to','pdf:impress_pdf_Export','--outdir',str(folder),str(src)]
        proc=subprocess.run(cmd,text=True,capture_output=True,timeout=timeout,check=False)
        expected=folder/(src.stem+'.pdf')
        if proc.returncode or not expected.exists() or expected.stat().st_size<1000:
            raise RuntimeError('LibreOffice PDF conversion failed: '+(proc.stderr or proc.stdout or 'unknown')[-500:])
    import fitz
    with fitz.open(str(expected)) as d:
        if d.page_count<1:raise RuntimeError('Exported PDF contains no pages')
        page_count=d.page_count
    from pptx import Presentation
    ppt_count=len(Presentation(str(src)).slides)
    if page_count!=ppt_count:raise RuntimeError(f'PDF page count {page_count} != PPTX slide count {ppt_count}')
    return {'pdf_path':str(expected),'pdf_pages':page_count,'converter':'libreoffice-impress'}

def render_pdf_preview(pdf_path,folder,max_pages=8,dpi=120):
    import fitz
    dest=Path(folder);dest.mkdir(parents=True,exist_ok=True)
    pages=[]
    with fitz.open(str(pdf_path)) as pdf:
        for i in range(min(len(pdf),max_pages)):
            p=dest/f'slide_{i+1:03d}.png'
            pix=pdf[i].get_pixmap(matrix=fitz.Matrix(dpi/72,dpi/72),alpha=False)
            pix.save(str(p));pages.append(str(p))
    return pages
