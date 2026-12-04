"""Raymuz MarkFlow-style loss-aware, local source extraction.

No third-party MarkFlow service is contacted. JSON is authoritative; Markdown is
review-oriented. Uncertain mathematical transcription is never certified exact.
"""
from __future__ import annotations
import copy, hashlib, json, re, shutil, subprocess, tempfile
from pathlib import Path

FORMAT_VERSION = 'raymuz-markflow-1'
MATH_SIGNAL = re.compile(r'[=≈≃≤≥≠∑∫√∞±×÷∂∇∈∉∪∩∝∑∏^]|\\(?:frac|sum|int|sqrt|alpha|beta|gamma|theta)\b')
MATH_VARIABLE = re.compile(r'\b(?:[A-Za-z]\s*[=<>]\s*[A-Za-z0-9]|[A-Za-z][₀-₉⁰-⁹¹²³⁴⁵⁶⁷⁸⁹])')

def _sha(path):
    h=hashlib.sha256()
    with open(path,'rb') as f:
        for chunk in iter(lambda:f.read(1024*1024),b''):h.update(chunk)
    return h.hexdigest()

def _safe(s):
    return str(s or '').replace('|','\\|').replace('\n',' ').strip()

def _pdf_math_line_classification(raw):
    """Conservatively separate display equations from prose with inline statistics.

    This is a triage heuristic, NOT an exhaustive mathematical parser. A rejected
    line remains verbatim in the source manuscript and review inventory.
    """
    raw=str(raw or '').strip()
    if (len(raw)<3 or len(raw)>140 or not MATH_SIGNAL.search(raw)
        or not MATH_VARIABLE.search(raw)):
        return False,'NO_DISPLAY_EQUATION_SIGNAL'
    if raw.count('=')>5 or raw.count(' ')>20:
        return False,'DENSE_TEXT_NOT_DISPLAY_EQUATION'
    prose_words=re.findall(r'\b[A-Za-z]{4,}\b',raw)
    if len(prose_words)>=2:
        return False,'PROSE_WITH_INLINE_STATISTICS'
    if re.search(r'[.!?]\s+[A-Z][a-z]{2,}',raw):
        return False,'MULTI_SENTENCE_PROSE'
    if len(raw)>75 and len(raw.split())>9:
        return False,'LONG_PROSE_LINE'
    return True,'DISPLAY_EQUATION_CANDIDATE_SOURCE_VISUAL_ONLY'


def _table_caption_classification(line):
    """Recognize caption headings; do not treat prose 'Table 4 shows...' as missing."""
    line=str(line or '').strip()
    if not re.match(r'^Table\s+\d+\b',line,re.I):
        return 'NOT_TABLE_HEADING'
    if re.match(r'^Table\s+\d+\s*(?:[.:]|[-\u2014\u2013])\s*\S+',line,re.I):
        return 'NUMBERED_TABLE_CAPTION'
    return 'TABLE_REFERENCE_OR_AMBIGUOUS_HEADING'

def _pdf_math(path, out, review_candidates=None):
    import pymupdf
    found=[];warnings=[];doc=pymupdf.open(str(path))
    directory=out/'assets'/'equations';directory.mkdir(parents=True,exist_ok=True)
    for pi,page in enumerate(doc):
        blocks=page.get_text('dict').get('blocks',[])
        for block in blocks:
            if block.get('type')!=0:continue
            for line in block.get('lines',[]):
                spans=line.get('spans') or []
                raw=''.join(span.get('text','') for span in spans).strip()
                # Strict equation candidate, not a sentence containing a citation, a
                # bibliographic URL, or a mathematical word like "sum".
                display,reason=_pdf_math_line_classification(raw)
                if not display:
                    # A prose sentence containing F = 425.8 is not a distinct
                    # slide equation. Keep an audit record of possible math,
                    # without duplicating a fragment as a formula slide.
                    if (review_candidates is not None and raw and len(raw)<=240
                        and MATH_SIGNAL.search(raw) and MATH_VARIABLE.search(raw)):
                        review_candidates.append({'page':pi+1,'source_text':raw,
                            'bbox':[round(v,2) for v in line['bbox']],
                            'reason':reason,'preserved_in_source':True,
                            'not_embedded_as_equation':True})
                    continue
                box=pymupdf.Rect(line['bbox'])
                if box.is_empty:continue
                clipped=pymupdf.Rect(max(0,box.x0-5),max(0,box.y0-5),
                    min(page.rect.width,box.x1+5),min(page.rect.height,box.y1+5))
                if clipped.is_empty:continue
                n=len(found)+1;id_=f'EQUATION_{n:03d}'
                pic=directory/f'{id_}.png'
                page.get_pixmap(matrix=pymupdf.Matrix(6,6),clip=clipped,alpha=False).save(str(pic))
                found.append({'id':id_,'page':pi+1,'bbox':[round(x,2) for x in box],
                    'original_text':raw,'latex':None,'latex_verified':False,
                    'visual_path':str(pic),'visual_sha256':_sha(pic),
                    'source_render_method':'original_pdf_crop',
                    'source_equation_crop_verified':True,'review_required':True})
    doc.close()
    if not found:warnings.append('PDF math not proven absent: scanned/vector/complex formula detection may require manual or specialized parser review')
    return found,warnings

def _render_docx_math(omml_node, output_dir, equation_id):
    """Use LibreOffice on an isolated single-formula DOCX; never transcribe OMML."""
    from docx import Document
    from lxml import etree
    from copy import deepcopy
    import pymupdf
    lo=shutil.which('libreoffice')
    if not lo:return None,'LibreOffice unavailable: original OMML retained without visual render'
    with tempfile.TemporaryDirectory(prefix='raymuz_omml_') as tmp:
        path=Path(tmp)
        doc=Document();p=doc.add_paragraph();p._p.append(deepcopy(omml_node))
        src=path/'equation.docx';doc.save(src)
        cmd=[lo,'-env:UserInstallation=file://'+str(path/'lo-profile'),'--headless','--convert-to','pdf','--outdir',str(path),str(src)]
        result=subprocess.run(cmd,capture_output=True,text=True,timeout=35)
        pdf=path/'equation.pdf'
        if result.returncode or not pdf.is_file():return None,'Isolated OMML rendering failed; source XML preserved'
        view=pymupdf.open(str(pdf));page=view[0]
        rects=[pymupdf.Rect(b[:4]) for b in page.get_text('blocks') if len(b)>4 and str(b[4]).strip()]
        # A blank or converted-error page is not a valid formula image.
        if not rects:
            view.close();return None,'OMML rendered page has no identifiable text; review original'
        bounds=rects[0]
        for r in rects[1:]:bounds |= r
        bounds=pymupdf.Rect(max(0,bounds.x0-10),max(0,bounds.y0-10),
            min(page.rect.width,bounds.x1+10),min(page.rect.height,bounds.y1+10))
        dest=output_dir/f'{equation_id}.png'
        page.get_pixmap(matrix=pymupdf.Matrix(6,6),clip=bounds,alpha=False).save(str(dest))
        view.close()
        return dest,None

def _omml_to_mathtext(node):
    """Convert only a verified subset of native OMML structure to mathtext.

    Never flatten unsupported structured equations: that would change their
    meaning. The original Office Math XML always remains authoritative.
    """
    math_ns='http://schemas.openxmlformats.org/officeDocument/2006/math'
    def name(element):
        if element.tag.startswith('{'+math_ns+'}'):
            return element.tag.split('}',1)[1]
        return None
    def meaningful_children(element):
        return [child for child in element if name(child) not in
                ('rPr','ctrlPr','fPr','sSupPr','sSubPr','sSubSupPr',
                 'radPr','dPr','naryPr','accPr','limLowPr','limUppPr',
                 'phantPr','boxPr','groupChrPr','argPr')]
    def one(n,tag):
        vals=[v for v in n if name(v)==tag]
        if len(vals)!=1:raise ValueError('Unsupported or missing '+tag+' in native OMML')
        return vals[0]
    def children(n):return ''.join(convert(ch) for ch in meaningful_children(n))
    def convert(n):
        tag=name(n)
        if tag in ('oMath','oMathPara','e','num','den','sub','sup','deg','fName','lim'):
            return children(n)
        if tag=='r':
            txt=''.join(''.join(t.itertext()) for t in n if name(t)=='t')
            # Do not reinterpret control tokens or unsupported text as TeX.
            if any(ch in txt for ch in '\r\n\t'):
                raise ValueError('Multiline source math run needs original-layout review')
            # A TeX-sensitive token embedded in literal OMML text is not safe
            # for this deliberately narrow fallback renderer.
            if any(ch in txt for ch in '{}\\$%&#_~^'):
                raise ValueError('Source math run requires native OMML renderer')
            return txt.replace('−','-').replace('×',r'\times ').replace('÷',r'\div ')
        if tag=='f':
            return r'\frac{' + children(one(n,'num')) + '}{' + children(one(n,'den')) + '}'
        if tag=='sSup':
            return '{'+children(one(n,'e'))+'}^{'+children(one(n,'sup'))+'}'
        if tag=='sSub':
            return '{'+children(one(n,'e'))+'}_{'+children(one(n,'sub'))+'}'
        if tag=='sSubSup':
            return '{'+children(one(n,'e'))+'}_{'+children(one(n,'sub'))+'}^{'+children(one(n,'sup'))+'}'
        if tag=='rad':
            v=children(one(n,'e'))
            degs=[c for c in n if name(c)=='deg']
            d=children(degs[0]) if degs else ''
            return (r'\sqrt['+d+']{'+v+'}') if d else (r'\sqrt{'+v+'}')
        raise ValueError('Unsupported native OMML element: '+str(tag))
    latex=convert(node)
    if not latex.strip():raise ValueError('Empty math structure')
    return latex


def _render_docx_math_fallback(omml_node, output_dir, equation_id):
    """Portable, narrowly supported fallback when Word/LibreOffice is absent.

    This does NOT claim pixel identity to the Word rendering. Unsupported
    structured OMML fails closed and remains available in original XML.
    """
    import matplotlib
    matplotlib.use('Agg')
    from matplotlib.figure import Figure
    from matplotlib.backends.backend_agg import FigureCanvasAgg
    from PIL import Image, ImageChops
    expression=_omml_to_mathtext(omml_node)
    # Only matplotlib's built-in mathtext is used, not an external LaTeX engine.
    fig=Figure(figsize=(max(3.2,min(12.0,len(expression)*.24+1.0)),1.6),dpi=180,
               facecolor='white')
    FigureCanvasAgg(fig)
    fig.text(.05,.50,'$'+expression+'$',fontsize=29,va='center',ha='left',color='#132a43')
    output_dir.mkdir(parents=True,exist_ok=True)
    dest=output_dir/f'{equation_id}.png'
    try:
        fig.savefig(str(dest),format='png',facecolor='white',dpi=180,
                    bbox_inches='tight',pad_inches=.16)
        img=Image.open(dest).convert('RGB')
        # Ensure a nonempty visible equation, not just a white image.
        if ImageChops.difference(img,Image.new('RGB',img.size,'white')).getbbox() is None:
            raise ValueError('Fallback rendered a blank equation')
    except Exception:
        dest.unlink(missing_ok=True)
        raise
    return dest,expression


def _docx_math(path,out):
    from docx import Document
    from docx.oxml.ns import qn
    from lxml import etree
    import pymupdf
    doc=Document(str(path));roots=[];parent=set()
    # oMathPara contains oMath children; include only the smallest math object.
    for p in doc.element.body.iter(qn('m:oMath')):
        roots.append(p)
    eqdir=out/'assets'/'equations';eqdir.mkdir(parents=True,exist_ok=True)
    results=[];warnings=[]
    for i,node in enumerate(roots,1):
        eqid=f'EQUATION_{i:03d}'
        xmlpath=eqdir/f'{eqid}.omml.xml'
        xmlpath.write_bytes(etree.tostring(node,encoding='UTF-8',xml_declaration=True))
        txt=''.join(node.itertext()).strip()
        try:img,err=_render_docx_math(node,eqdir,eqid)
        except Exception as exc:img,err=None,f'OMML visual conversion error: {type(exc).__name__}'
        fallback_expression=None
        if not img:
            native_error=err or 'Native Office Math conversion unavailable'
            try:
                img,fallback_expression=_render_docx_math_fallback(node,eqdir,eqid)
                err=(native_error+'; source-OMML mathematical layout rendered '
                     'with supported local mathtext subset; original appearance '
                     'is NOT verified and requires human formula review')
            except Exception as exc:
                img=None
                err=(native_error+'; local mathematical fallback unavailable: '
                     +str(exc)+'; preserve original OMML and review manually')
        results.append({'id':eqid,'page':None,'bbox':None,'original_text':txt,
            'original_omml_path':str(xmlpath),'original_omml_sha256':_sha(xmlpath),
            'latex':None,'latex_verified':False,
            'visual_path':str(img) if img else None,
            'visual_sha256':_sha(img) if img else None,
            'source_render_method':('source_omml_mathtext_fallback' if fallback_expression
                                    else 'isolated_libreoffice_omml' if img else None),
            'fallback_mathtext':fallback_expression,
            'mathtext_is_source_verified':False if fallback_expression else None,
            'source_equation_crop_verified':False, # Word export is not a source screenshot
            'review_required':True,'warning':err})
        if err:warnings.append(f'{eqid}: {err}')
    if not roots:warnings.append('No native DOCX OMML equations detected; embedded objects and images may contain additional formulas')
    return results,warnings

def _relocate_assets(obj,root):
    """Replace absolute inventory asset paths with manifest-relative paths."""
    if isinstance(obj,list):return [_relocate_assets(v,root) for v in obj]
    if isinstance(obj,dict):
        clean={}
        for k,v in obj.items():
            if k in ('path','visual_path','original_omml_path') and v:
                try:clean[k]=Path(v).resolve().relative_to(root.resolve()).as_posix()
                except ValueError:raise ValueError(f'Asset outside MarkFlow root: {v}')
            else:clean[k]=_relocate_assets(v,root)
        return clean
    return obj

def _resolve_assets(obj,root):
    if isinstance(obj,list):return [_resolve_assets(v,root) for v in obj]
    if isinstance(obj,dict):
        clean={}
        for k,v in obj.items():
            if k in ('path','visual_path','original_omml_path') and v:
                rel=Path(v)
                if rel.is_absolute() or '..' in rel.parts:raise ValueError('Untrusted MarkFlow asset path')
                abs_path=(root/rel).resolve()
                if not abs_path.is_relative_to(root.resolve()) or not abs_path.is_file():
                    raise ValueError('Missing or escaping MarkFlow asset')
                clean[k]=str(abs_path)
            else:clean[k]=_resolve_assets(v,root)
        return clean
    return obj

def extract_to_markflow(source,output):
    """Build a provenance-linked Markdown/JSON/assets package using existing Raymuz extraction."""
    from raymuz.core import ingest_manuscript
    source=Path(source).resolve();out=Path(output).resolve()
    if not source.is_file() or source.suffix.lower() not in ('.pdf','.docx'):
        raise ValueError('Only existing PDF or DOCX manuscript files are supported')
    if out.exists() and any(out.iterdir()):raise FileExistsError('Use a new empty MarkFlow output folder')
    out.mkdir(parents=True,exist_ok=True)
    doc=ingest_manuscript(source,out/'source_extraction')
    packaged_source=out/'source' / ('manuscript'+source.suffix.lower())
    packaged_source.parent.mkdir(parents=True,exist_ok=True)
    shutil.copy2(source,packaged_source)
    math_not_promoted=[]
    if source.suffix.lower()=='.pdf':eq,warn=_pdf_math(source,out,math_not_promoted)
    else:eq,warn=_docx_math(source,out)
    # Keep uncertain PDF statistics in the review inventory, not equation slides.
    doc['markflow_math_candidate_review']=math_not_promoted
    doc.setdefault('warnings',[]).extend(warn)
    # A visible table caption with no same-page structured table is a quality
    # HOLD, not evidence that the manuscript contains zero tables.
    missing_table_captions=[]
    table_prose_mentions=[]
    if source.suffix.lower()=='.pdf':
        import pymupdf
        pdf=pymupdf.open(str(source))
        covered_pages={t.get('page') for t in doc.get('tables',[])}
        for pi,pg in enumerate(pdf,1):
            if pi in covered_pages:continue
            for line in (pg.get_text('text') or '').splitlines():
                classification=_table_caption_classification(line)
                if classification=='NUMBERED_TABLE_CAPTION':
                    missing_table_captions.append({'page':pi,'caption':line.strip()[:180]})
                    break
                if classification=='TABLE_REFERENCE_OR_AMBIGUOUS_HEADING':
                    table_prose_mentions.append({'page':pi,'source_text':line.strip()[:180],
                        'reason':'NOT_A_VERIFIED_TABLE_CAPTION','preserved_in_source':True})
        pdf.close()
        if missing_table_captions:
            doc['warnings'].append(f'{len(missing_table_captions)} pages have table captions without recovered structured table cells; manual or specialized table parsing required')
    doc['markflow_unextracted_table_captions']=missing_table_captions
    doc['markflow_table_prose_mentions']=table_prose_mentions
    for t in doc.get('tables',[]):
        t['source_rows_sha256']=hashlib.sha256(json.dumps(t['rows'],ensure_ascii=False).encode()).hexdigest()
    doc['equations']=eq
    # Rendered equations are available as figure-like items for appendix slides,
    # without changing the true original figure inventory.
    doc['markflow_version']=FORMAT_VERSION
    source_meta={'name':source.name,'sha256':_sha(source),'original_path':str(source),
        'source_type':source.suffix.lower(),'packaged_source':'source/'+packaged_source.name,'extraction_provider':'Raymuz built-in; no external MarkFlow or OCR service'}
    persist={'format':FORMAT_VERSION,'source':source_meta,
             'inventory':_relocate_assets(doc,out)}
    manifest=out/'MARKFLOW_MANIFEST.json'
    manifest.write_text(json.dumps(persist,indent=2,ensure_ascii=False),encoding='utf-8')
    markdown=[f'# {doc.get("title") or source.stem}',
              f'<!-- Original source SHA256: {source_meta["sha256"]} -->']
    for section in doc.get('sections',[]):
        markdown.append(f'\n## {section.get("heading","Document section")}\n\n{section.get("text","")}')
    for t in doc.get('tables',[]):
        rows=t['rows'];markdown.append(f'\n### {t["id"]} — original table, page {t.get("page") or "unknown"}')
        if rows:
            cols=max(len(row) for row in rows)
            markdown.append('| '+' | '.join(_safe(x) for x in rows[0]+['']*(cols-len(rows[0])))+' |')
            markdown.append('| '+' | '.join('---' for _ in range(cols))+' |')
            for row in rows[1:]:markdown.append('| '+' | '.join(_safe(x) for x in row+['']*(cols-len(row)))+' |')
    for f in doc.get('figures',[]):
        path=Path(f['path']).resolve().relative_to(out)
        markdown.append(f'\n### {f["id"]} — source page {f.get("page") or "unknown"}\n\n![{f["id"]}]({path.as_posix()})')
    for e in eq:
        markdown.append(f'\n### {e["id"]} — source page {e.get("page") or "unknown"}')
        if e.get('visual_path'):
            rel=Path(e['visual_path']).resolve().relative_to(out)
            markdown.append(f'![Original equation visual]({rel.as_posix()})')
        markdown.append(f'\n```text\n{e.get("original_text","")}\n```\n')
        if e.get('original_omml_path'):
            rel=Path(e['original_omml_path']).resolve().relative_to(out)
            markdown.append(f'Original DOCX OMML: [{rel.name}]({rel.as_posix()})')
        markdown.append('<!-- Equation visual/transcription requires verification against original. -->')
    (out/'document.md').write_text('\n'.join(markdown),encoding='utf-8')
    report={'version':FORMAT_VERSION,'source_sha256':source_meta['sha256'],
        'sections':len(doc['sections']),'tables':len(doc['tables']),'source_table_cells':sum(sum(len(r) for r in t['rows']) for t in doc['tables']),
        'figures':len(doc['figures']),'equations_detected':len(eq),
        'equations_with_visuals':sum(bool(e.get('visual_path')) for e in eq),
        'exact_math_transcription_verified':False,'warnings':doc.get('warnings',[]),
        'unextracted_table_caption_pages':missing_table_captions,
        'math_like_prose_not_embedded_as_equations':math_not_promoted,
        'table_prose_mentions_not_flagged_as_missing':table_prose_mentions,
        'no_source_mutation':True,'ready_to_submit':False}
    (out/'MARKFLOW_EXTRACTION_REPORT.json').write_text(json.dumps(report,indent=2,ensure_ascii=False),encoding='utf-8')
    return report

def load_markflow(manifest,include_equations=True):
    manifest=Path(manifest).resolve();root=manifest.parent
    data=json.loads(manifest.read_text(encoding='utf-8'))
    if data.get('format')!=FORMAT_VERSION:raise ValueError('Unsupported MarkFlow version')
    src=(root/Path(data['source']['packaged_source'])).resolve()
    if not src.is_relative_to(root) or not src.is_file():raise ValueError('Packaged source missing')
    if not src.is_file() or _sha(src)!=data['source']['sha256']:
        raise ValueError('Original source missing or hash changed')
    doc=_resolve_assets(data['inventory'],root)
    doc['source_path']=str(src)
    if doc.get('source_sha256')!=data['source']['sha256']:
        raise ValueError('Inconsistent source inventory SHA')
    for t in doc.get('tables',[]):
        expected=hashlib.sha256(json.dumps(t['rows'],ensure_ascii=False).encode()).hexdigest()
        if t.get('source_rows_sha256')!=expected:raise ValueError('Altered table cells')
    for f in doc.get('figures',[]):
        if f.get('source_sha256') and _sha(f['path'])!=f['source_sha256']:
            raise ValueError('Original figure asset hash mismatch')
    for e in doc.get('equations',[]):
        if e.get('visual_path') and _sha(e['visual_path'])!=e['visual_sha256']:
            raise ValueError('Equation crop asset hash mismatch')
        if e.get('original_omml_path') and _sha(e['original_omml_path'])!=e['original_omml_sha256']:
            raise ValueError('Original OMML hash mismatch')
        if include_equations and e.get('visual_path'):
            # Equation source visual, not an automatically transcribed LaTeX formula.
            doc['figures'].append({'id':e['id'],'path':e['visual_path'],
                'source_sha256':e['visual_sha256'],'source_equation':True,
                'source_caption':f'Equation {int(e["id"].split("_")[-1])}',
                'source_equation_crop_verified':bool(e['source_equation_crop_verified']),
                'page':e.get('page'),'review_required':True})
    return doc
