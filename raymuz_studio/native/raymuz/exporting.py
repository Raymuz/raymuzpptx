"""Raymuz PDF exporter: validated PPTX -> isolated LibreOffice PDF -> page parity.

Export is staged and committed only after verification. Original PPTX is never edited.
"""
from __future__ import annotations
from pathlib import Path
import json, subprocess, tempfile, shutil, zipfile, os


def pdf_capability():
    binary=shutil.which('libreoffice') or shutil.which('soffice')
    return {'available':bool(binary),'converter':binary or None,
            'message':'LibreOffice detected' if binary else 'PDF conversion requires LibreOffice/soffice (install in Colab before export)'}


def _validated_pptx(source):
    from pptx import Presentation
    if not source.is_file() or source.suffix.lower()!='.pptx':
        raise ValueError('A completed PPTX is required for PDF export')
    if not zipfile.is_zipfile(source):
        raise RuntimeError('PPTX_OOXML_INVALID: not a ZIP document')
    with zipfile.ZipFile(source) as z:
        corrupt=z.testzip()
        if corrupt:
            raise RuntimeError('PPTX_OOXML_CORRUPT_PART: '+corrupt)
        required={'[Content_Types].xml','ppt/presentation.xml'}
        absent=required-set(z.namelist())
        if absent:
            raise RuntimeError('PPTX_OOXML_MISSING_PARTS: '+','.join(sorted(absent)))
    try:
        count=len(Presentation(str(source)).slides)
    except Exception as exc:
        raise RuntimeError('PPTX_OOXML_PARSER_FAILED: '+str(exc)) from exc
    if count<1:
        raise RuntimeError('PPTX_NO_SLIDES')
    return count


def _lo_clean_env():
    # Jupyter/Colab may inject incompatible UNO, Java, or shared-library paths.
    # Only sanitize the LibreOffice child process, never the application runtime.
    env=os.environ.copy()
    for key in ('UNO_PATH','URE_BOOTSTRAP','SAL_USE_VCLPLUGIN','LD_LIBRARY_PATH','LD_PRELOAD'):
        env.pop(key,None)
    env['SAL_USE_VCLPLUGIN']='svp'
    return env


def convert_pptx_to_pdf(pptx_path,out_dir=None,timeout=180):
    import fitz
    src=Path(pptx_path).resolve(strict=True)
    count=_validated_pptx(src)
    binary=pdf_capability()['converter']
    if not binary:
        raise RuntimeError('PDF export unavailable: LibreOffice/soffice not installed. PPTX can still be downloaded.')
    folder=Path(out_dir or src.parent).resolve();folder.mkdir(parents=True,exist_ok=True)
    expected=folder/(src.stem+'.pdf')
    diagnostics=[]
    # This is an actual clean re-run, not a conversion of a previous partial output.
    # Attempt 1 preserves the normal filename. Attempt 2 uses a short, ASCII-only
    # location and a fresh isolated user profile, avoiding path/lock problems.
    with tempfile.TemporaryDirectory(prefix='raymuz_verified_export_') as scratch:
        temp=Path(scratch)
        for attempt in (1,2):
            work=temp/f'attempt_{attempt}';work.mkdir()
            safe=work/('source.pptx' if attempt==2 else src.name)
            shutil.copyfile(src,safe)
            profile=(work/'profile').as_uri()
            rendered=work/'rendered';rendered.mkdir()
            command=[binary,'-env:UserInstallation='+profile,'--headless','--convert-to',
                     'pdf:impress_pdf_Export','--outdir',str(rendered),str(safe)]
            item={'attempt':attempt,'source_name':safe.name,'source_bytes':safe.stat().st_size}
            try:
                result=subprocess.run(command,text=True,capture_output=True,timeout=timeout,
                                      check=False,cwd=str(work),env=_lo_clean_env())
                item.update(returncode=result.returncode,stdout=result.stdout[-1000:],stderr=result.stderr[-1000:])
                candidate=rendered/(safe.stem+'.pdf')
                if result.returncode!=0 or not candidate.is_file() or candidate.stat().st_size<1000:
                    item['status']='LIBREOFFICE_DID_NOT_RENDER';diagnostics.append(item);continue
                with fitz.open(str(candidate)) as pdf:
                    pages=pdf.page_count
                if pages!=count:
                    item.update(status='PAGE_PARITY_FAILED',pages=pages,expected=count);diagnostics.append(item);continue
                # Only commit after successful rendering and PPTX/PDF count parity.
                staged=folder/(src.stem+'.pdf.raymuz_incoming')
                shutil.copyfile(candidate,staged)
                os.replace(staged,expected)
                return {'pdf_path':str(expected),'pdf_pages':pages,'converter':'libreoffice-impress',
                        'attempts':attempt,'source_pptx_verified':True}
            except subprocess.TimeoutExpired:
                item['status']='LIBREOFFICE_TIMEOUT';diagnostics.append(item)
            except Exception as exc:
                item.update(status='CONVERSION_VALIDATION_ERROR',error=f'{type(exc).__name__}: {exc}')
                diagnostics.append(item)
    raise RuntimeError('PDF_EXPORT_FAILED_AFTER_TWO_ISOLATED_ATTEMPTS: '+json.dumps(diagnostics,ensure_ascii=False)[-3000:])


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
