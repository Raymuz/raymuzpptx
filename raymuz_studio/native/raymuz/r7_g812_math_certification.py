"""Evidence-based post-export mathematical fidelity acceptance.

OMML identity and embedded image bytes are checked against the source-based
placement receipts. The exported PDF must display every equation image in the
corresponding page at a readable physical size. This is an automated bitmap and
visibility audit; it is NOT an independent mathematician's semantic review.
"""
from __future__ import annotations
import hashlib, json, math
from pathlib import Path
from io import BytesIO
from PIL import Image, ImageChops, ImageOps, ImageStat
from pptx import Presentation
import fitz

EMU_PER_INCH=914400


def _hash(data): return hashlib.sha256(data).hexdigest()


def _dark_fraction(im):
    g=ImageOps.grayscale(im.convert('RGB'))
    # avoid making a blank image count as a valid mathematical symbol
    return sum(1 for v in g.resize((160, max(16, round(g.height*160/max(1,g.width))))).getdata() if v<195) / (160*max(16, round(g.height*160/max(1,g.width))))


def _ink_bbox(im):
    grey=ImageOps.grayscale(im.convert('RGB'))
    mask=grey.point(lambda x: 255 if x < 205 else 0)
    return mask.getbbox()


def _pdf_image_candidates(page):
    out=[]
    for xref,*_ in page.get_images(full=True):
        try:
            rects=page.get_image_rects(xref)
            blob=page.parent.extract_image(xref)['image']
            img=Image.open(BytesIO(blob)).convert('RGB')
            for rect in rects: out.append((rect,img,xref))
        except Exception: continue
    return out


def _similarity(original, export):
    # Compare rendered image content with a resolution-normalized bitmap.
    # Candidate is extracted from the PDF, not derived from the PPTX again.
    orig=ImageOps.grayscale(original.convert('RGB'))
    exp=ImageOps.grayscale(export.convert('RGB'))
    a=_ink_bbox(orig); b=_ink_bbox(exp)
    if not a or not b: return 0.0
    orig=orig.crop(a); exp=exp.crop(b)
    target=(min(1600,max(160,orig.width)),min(800,max(30,orig.height)))
    orig=orig.resize(target,Image.Resampling.LANCZOS)
    exp=exp.resize(target,Image.Resampling.LANCZOS)
    diff=ImageChops.difference(orig,exp)
    mae=ImageStat.Stat(diff).mean[0]
    return max(0.0,1.0-mae/255.0)


def certify(source, pptx, pdf, placement_receipt, *, threshold=0.88, minimum_height_pt=10.0):
    """Fail closed on missing source, PPTX, PDF, or placed source equation.

    placement_receipt is returned by r7_g812_fidelity.place_equations.
    Slide numbers are 1-based and shape IDs are PowerPoint's stable shape_id.
    """
    from .r7_g812_fidelity import extract
    original=extract(source)
    prs=Presentation(str(pptx))
    doc=fitz.open(str(pdf))
    errors=[]; records=[]
    if len(prs.slides)!=len(doc):errors.append('PPTX_PDF_PAGE_COUNT_MISMATCH')
    receipt_list=placement_receipt.get('receipts',[])
    placed={int(x['equation_index']):x for x in receipt_list if x.get('state')=='PLACED'}
    if len(placed)!=len(original):errors.append('PLACED_EQUATION_COUNT_MISMATCH')
    for e in original:
        i=e['index'];rr=placed.get(i)
        row={'equation_index':i,'source_omml_sha256':e['sha256'],'source_structure_sha256':e['structure_sha256']}
        if rr is None:
            row['error']='MISSING_PLACEMENT_RECEIPT';errors.append(f'EQUATION_{i}_MISSING_RECEIPT');records.append(row);continue
        slide=int(rr['slide'])-1
        if not 0<=slide<len(prs.slides) or slide>=len(doc):
            row['error']='INVALID_SLIDE_INDEX';errors.append(f'EQUATION_{i}_INVALID_SLIDE');records.append(row);continue
        if rr.get('source_omml_sha256')!=e['sha256'] or rr.get('structural_sha256')!=e['structure_sha256']:
            row['error']='SOURCE_IDENTITY_MISMATCH';errors.append(f'EQUATION_{i}_SOURCE_MISMATCH');records.append(row);continue
        shapes=[s for s in prs.slides[slide].shapes if s.shape_id==rr['shape_id']]
        if len(shapes)!=1 or not hasattr(shapes[0],'image'):
            row['error']='MISSING_IMAGE_SHAPE';errors.append(f'EQUATION_{i}_MISSING_PPTX_IMAGE');records.append(row);continue
        sh=shapes[0];imagebytes=sh.image.blob
        row['pptx_image_sha256']=_hash(imagebytes)
        if row['pptx_image_sha256']!=rr['image_sha256']:
            row['error']='PPTX_IMAGE_HASH_MISMATCH';errors.append(f'EQUATION_{i}_PPTX_BYTES');records.append(row);continue
        png=Image.open(BytesIO(imagebytes)).convert('RGB')
        sx=sh.left/EMU_PER_INCH*72;sy=sh.top/EMU_PER_INCH*72
        sw=sh.width/EMU_PER_INCH*72;sz=sh.height/EMU_PER_INCH*72
        desired=fitz.Rect(sx,sy,sx+sw,sy+sz)
        page=doc[slide]
        bounds=page.rect
        if desired.x0<0 or desired.y0<0 or desired.x1>bounds.x1+1 or desired.y1>bounds.y1+1:
            errors.append(f'EQUATION_{i}_OUTSIDE_PDF_PAGE');row['error']='IMAGE_OUTSIDE_PAGE';records.append(row);continue
        if sz<minimum_height_pt or sw<minimum_height_pt:
            errors.append(f'EQUATION_{i}_UNREADABLE_DISPLAY_SIZE');row['error']='INSUFFICIENT_PHYSICAL_SIZE';records.append(row);continue
        candidates=[]
        for rect, rendered, xref in _pdf_image_candidates(page):
            # Use intersection-over-union. A panel shadow that covers a glyph
            # is not an equation image and cannot be accepted as one.
            intersection=(rect & desired).get_area()
            ov=intersection/max(1,rect.get_area()+desired.get_area()-intersection)
            if ov>0.85:
                candidates.append((ov,rendered,xref,rect))
        if not candidates:
            errors.append(f'EQUATION_{i}_MISSING_VISIBLE_PDF_IMAGE');row['error']='NO_MATCHING_IMAGE_ON_PDF_PAGE';records.append(row);continue
        overlap,img,xref,rect=max(candidates,key=lambda z:z[0])
        similarity=_similarity(png,img)
        # Independently inspect the final composited PDF page, so an opaque
        # shape covering a correct embedded equation cannot falsely PASS.
        raster=page.get_pixmap(matrix=fitz.Matrix(2,2),alpha=False,clip=desired)
        displayed=Image.open(BytesIO(raster.tobytes('png'))).convert('RGB')
        visible_similarity=_similarity(png,displayed)
        row.update({'slide':slide+1,'shape_id':sh.shape_id,'pdf_image_xref':xref,'pdf_overlap':round(overlap,4),
            'pdf_bitmap_similarity':round(similarity,4),'pdf_visible_similarity':round(visible_similarity,4),'display_height_pt':round(sz,2),
            'pptx_image_ink_fraction':round(_dark_fraction(png),4),'pdf_image_ink_fraction':round(_dark_fraction(img),4)})
        if visible_similarity<threshold:
            errors.append(f'EQUATION_{i}_PDF_VISUAL_OCCLUSION_OR_DIVERGENCE');row['error']='PDF_PAGE_VISIBLE_MATH_DIFFERENT'
        if similarity<threshold:
            errors.append(f'EQUATION_{i}_PDF_BITMAP_DIVERGENCE');row['error']='PDF_IMAGE_NOT_VISUALLY_EQUIVALENT'
        if row['pptx_image_ink_fraction']<0.001 or row['pdf_image_ink_fraction']<0.001:
            errors.append(f'EQUATION_{i}_BLANK_RENDER');row['error']='BLANK_MATH_RENDER'
        records.append(row)
    result={'state':'PASS' if not errors else 'HOLD','source_equations':len(original),'pptx_slides':len(prs.slides),'pdf_pages':len(doc),
            'certified_pptx_pdf_equation_images':sum(1 for x in records if 'error' not in x),
            'bitmap_similarity_threshold':threshold,'errors':errors,'equations':records,
            'limitations':'Automated equation structure, bitmap and visibility equivalence, not independent human mathematical semantics.'}
    doc.close()
    return result


def assert_certified(*args,**kwargs):
    r=certify(*args,**kwargs)
    if r['state']!='PASS':raise RuntimeError('MATH_EXPORT_CERTIFICATION_HOLD:'+json.dumps(r,default=str)[:2000])
    return r
