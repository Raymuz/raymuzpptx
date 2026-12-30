"""R9 P0/P1 source-preserving planning and final artifact reconciliation."""
from __future__ import annotations
import hashlib,json,re,zipfile,tempfile,shutil
from pathlib import Path
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

def norm(v):return re.sub(r'\s+',' ',str(v or '')).strip()
def sha(v):return hashlib.sha256(v).hexdigest()

def complete_plan(doc,profile):
    from .r9_outline import is_reference_heading
    from .bullet_fitting import split_long_bullet
    from .core import split_sentences
    sections=[s for s in doc.get('sections',[]) if norm(s.get('text')) and not is_reference_heading(s.get('heading',''))]
    # Use approved topics in their approved sequence; remaining source sections
    # get independent continuations instead of being excluded by relevance.
    pending=list(enumerate(sections));ordered=[]
    for topic in profile.get('r9_approved_sections',[]):
        if not isinstance(topic,dict):continue
        names={norm(h).casefold() for h in topic.get('sources',[])}
        subset=[(i,s) for i,s in pending if norm(s.get('heading')).casefold() in names]
        for i,s in subset:
            ordered.append((i,s,topic.get('title') or s['heading']))
        pending=[(i,s) for i,s in pending if i not in {k for k,_ in subset}]
    ordered += [(i,s,s['heading']) for i,s in pending]
    slides=[]
    for i,s,title in ordered:
        rows=[]
        for para in str(s['text']).splitlines():
            full=norm(para)
            if not full:continue
            from .r9_flow import sentences,pieces,pages
            for sentence in sentences(full):
                for c in pieces(sentence):rows.append((c,full))
        from .r9_flow import pages
        for page,group in enumerate(pages(rows,profile),1):
            slides.append({'title':str(title)[:105]+(f' ({page})' if page>1 else ''),
                 'layout':'bullets','source_sentence_rows':True,'bullets':[x for x,_ in group],
                 'citations':[{'section':s['heading'],'page':s.get('page'),'exact_excerpt':x,'source_section_index':i} for x,_ in group],
                 'speaker_notes':'\n'.join(dict.fromkeys(x for x,_ in group)),
                 'complete_source_notes':'\n'.join(dict.fromkeys(x for x,_ in group)),
                 'academic_quality_evidence':False})
    return {'schema_version':'1.0','document_id':doc['document_id'],'requirements':profile,'slides':slides,'missing_sections':[],
            'source_exhibits':{'tables':[x['id'] for x in doc.get('tables',[])],'figures':[x['id'] for x in doc.get('figures',[])]},
            'generation_method':'complete_extractive_source_coverage','review_required':True,'ready_to_submit':False,
            'academic_evidence_selection_audit':[]}

def _text(s):
    return '\n'.join(x.text for x in s.shapes if x.has_text_frame)
def _notes(s):
    return s.notes_slide.notes_text_frame.text if s.has_notes_slide and s.notes_slide.notes_text_frame else ''
def _rows(prs):
    return [[norm(c.text) for c in r.cells] for s in prs.slides for x in s.shapes if x.has_table for r in x.table.rows]
def _pictures(prs):
    return {sha(x.image.blob) for s in prs.slides for x in s.shapes if x.shape_type==MSO_SHAPE_TYPE.PICTURE}
def figure_pdf_check(prs,pdf,hashes):
    import fitz
    from PIL import Image, ImageChops, ImageStat
    from io import BytesIO
    checks={}
    with fitz.open(pdf) as doc:
        for i,slide in enumerate(prs.slides):
            for shape in slide.shapes:
                if shape.shape_type!=MSO_SHAPE_TYPE.PICTURE:continue
                digest=sha(shape.image.blob)
                if digest not in hashes:continue
                page=doc[i]; rect=fitz.Rect(shape.left/prs.slide_width*page.rect.width,shape.top/prs.slide_height*page.rect.height,(shape.left+shape.width)/prs.slide_width*page.rect.width,(shape.top+shape.height)/prs.slide_height*page.rect.height)
                try:
                    original=Image.open(BytesIO(shape.image.blob)).convert('RGB').resize((240,160))
                    raster=page.get_pixmap(matrix=fitz.Matrix(2,2),clip=rect,alpha=False)
                    actual=Image.open(BytesIO(raster.tobytes('png'))).convert('RGB').resize((240,160))
                    sim=1-sum(ImageStat.Stat(ImageChops.difference(original,actual)).mean)/(3*255)
                    record={'slide':i+1,'pdf_visible_similarity':round(sim,4),'pass':sim>=0.88}
                    if digest not in checks or sim>checks[digest]['pdf_visible_similarity']:checks[digest]=record
                except Exception as exc:checks.setdefault(digest,{'slide':i+1,'pass':False,'reason':type(exc).__name__})
    return checks

def _inventory(output):
    with zipfile.ZipFile(output['source_evidence_zip']) as z:
        data=json.loads(z.read('source_inventory.json'))
        assets={name:sha(z.read(name)) for name in z.namelist() if name.startswith('figures/')}
    return data,assets


def measure_space(prs,pdf,gap,adjust=False):
    """Vertical whitespace between rendered text extents, in PDF points."""
    import fitz
    from .presentation_customization import _bullet_pairs
    goal=float(gap)*72
    if not 5.75<=goal<=32.41: raise ValueError('Bullet gap outside supported range')
    result={'goal_pt':round(goal,3),'gaps_pt':[],'changes':0,'unverified':[],'rows':[]}
    with fitz.open(pdf) as doc:
        if len(doc)!=len(prs.slides):raise RuntimeError('Bullet spacing requires synchronized PDF')
        for i,slide in enumerate(prs.slides):
            pairs=sorted(_bullet_pairs(slide),key=lambda x:x[1].top)
            if len(pairs)<2: continue
            page=doc[i]
            sx=page.rect.width/prs.slide_width
            sy=page.rect.height/prs.slide_height
            spans=[s for b in page.get_text('rawdict',flags=fitz.TEXTFLAGS_RAWDICT & ~fitz.TEXT_PRESERVE_IMAGES)['blocks']
                   for line in b.get('lines',[]) for s in line['spans'] if any(c['c'].strip() for c in s['chars'])]
            bounds=[]
            for m,t in pairs:
                lx,ty=t.left*sx,t.top*sy
                selected=[v for v in spans if lx-2<=v['origin'][0]<lx+t.width*sx and ty<=v['origin'][1]<=ty+t.height*sy+2]
                if not selected:break
                compact=lambda a: ''.join(a.split()).replace('\u00ad','').casefold()
                # A fallback font can draw a subscript as a separate run after the line.
                glyphs=[c for sp in selected for c in sp['chars'] if c['c'].strip()]
                ordered=sorted(glyphs,key=lambda c:(round(c['origin'][1]),c['origin'][0]))
                if compact(t.text) not in compact(''.join(c['c'] for c in ordered)):break
                bounds.append((min(x['bbox'][1] for x in selected),max(x['bbox'][3] for x in selected)))
            if len(bounds)!=len(pairs) or max(t.left for _,t in pairs)-min(t.left for _,t in pairs)>91440:
                result['unverified'].append(i+1)
                continue
            result['rows'].append([i+1,[[t.shape_id,m.shape_id] for m,t in pairs]])
            prev=bounds[0][1]
            shifts=[0]
            for j,(lo,hi) in enumerate(bounds[1:],1):
                result['gaps_pt'].append(round(lo-bounds[j-1][1],3))
                shift=prev+goal-lo
                shifts.append(shift)
                prev=hi+shift
            if not adjust:continue
            # Move each marker with its text. Leave captions and footers in place.
            bottom=min([page.rect.height-12]+[t.top*sy for t in slide.shapes
                if t.has_text_frame and t.text.strip() and t.top>pairs[-1][1].top])
            # A single rendered line can occupy a two-line placeholder.
            # Trim empty space only while keeping the text and its padding inside.
            trims=[]
            for j,(_,t) in enumerate(pairs[:-1]):
                room=(pairs[j+1][1].top-t.top)*sy+shifts[j+1]-shifts[j]-.35
                needed=bounds[j][1]-t.top*sy+max(1.0,t.text_frame.margin_bottom*sy)
                if room<needed:break
                trims.append(min(t.height,round(room/sy)))
            if prev>bottom-2 or len(trims)!=len(pairs)-1:
                result['unverified'].append(i+1)
                continue
            for (_,t),new_height in zip(pairs,trims):
                if new_height<t.height:
                    t.height=new_height
                    result['changes']+=1
            for (m,t),delta in zip(pairs,shifts):
                if abs(delta)>.15:
                    move=round(delta/sy)
                    m.top+=move
                    t.top+=move
                    result['changes']+=1
    result['max_error_pt']=round(max((abs(g-goal) for g in result['gaps_pt']),default=0),3)
    return result

def finalize_complete(output,source,*,complete,include_references,gap=.19,budget=None):
    """Final native PPTX/PDF content check. No synthetic export or false attestation."""
    from .r9_outline import is_reference_heading
    from .r7_g812_fidelity import place_equations,_reference_offset
    from .r7_g812_math_certification import certify
    from .r7_native_upgrade import _synchronize_pdf
    from .verification import preflight_pptx
    p=Path(output['pptx_path']);pdf=Path(output['pdf_path']); source=Path(source)
    data,assets=_inventory(output); doc=data['source_document']
    if sha(source.read_bytes())!=data.get('source_sha256'):raise RuntimeError('SOURCE_CHANGED_DURING_GENERATION')
    before=sha(p.read_bytes());prs=Presentation(p); issues=[]; modified=False
    receipt={'state':'NOT_APPLICABLE','source_equations':0,'receipts':[]}
    from .r9_source_notes import bind as bind_source_notes,verify as verify_source_notes
    # Ignore legacy draft notes when assessing omissions. No matching by partial heading.
    from .r9_flow import arrange
    from .r9_source_notes import points_of
    def represented(deck):
        return norm(' '.join(x for slide in deck.slides for x in points_of(slide)))
    if complete:
        all_points=represented(prs)
        bind_source_notes(prs,doc,source,receipt)
        for sec in doc.get('sections',[]):
            heading=norm(sec.get('heading'))
            if is_reference_heading(heading):continue
            for para in str(sec.get('text','')).splitlines():
                para=norm(para)
                if not para or para in all_points or any(para in _notes(s).splitlines() for s in prs.slides):continue
                if any(para in [norm(x.text) for x in s.shapes if x.has_text_frame] for s in prs.slides):continue
                from .r7_g8_planner import make_slide,style_from_native
                from .r7_g812_fidelity import _put_before
                from .bullet_fitting import split_long_bullet
                chunks=split_long_bullet(para,170) if len(para)>170 else [para]
                for j in range(0,len(chunks),3):
                    new=make_slide(prs,heading,chunks[j:j+3],style_from_native(prs))
                    if new is None:new=prs.slides[-1]
                    _put_before(prs,new,_reference_offset(prs))
                    modified=True
    # The native renderer handles original inline figures and editable tables;
    # do not silently duplicate nonmatching content. Report omissions.
    if source.suffix.lower()=='.docx':
        try:
            with tempfile.TemporaryDirectory(prefix='r9_math_',dir=p.parent) as t:
                receipt=place_equations(prs,source,Path(t),compact=bool(budget))
                if receipt.get('placed',0):modified=True
        except Exception as e:
            issues.append('SOURCE_EQUATION_RENDER_FAILED:'+type(e).__name__)
            # Discard partial math slides, retain prose changes via prior save only.
            # To avoid silently serving a partial mutated deck, escalate this real evidence error.
            raise RuntimeError('Complete source equation render needs repair; original manuscript remains unchanged: '+str(e)) from e
    layout_changes=arrange(prs,gap)
    modified=modified or bool(layout_changes)
    notes_proof=bind_source_notes(prs,doc,source,receipt)
    notes_proof['source_sha256']=data['source_sha256']
    if notes_proof:
        with tempfile.TemporaryDirectory(prefix='r9_p1_',dir=p.parent) as t:
            candidate=Path(t)/p.name; prs.save(candidate)
            if len(Presentation(candidate).slides)!=len(prs.slides):raise RuntimeError('FINAL_DECK_STRUCTURAL_MISMATCH')
            shutil.copy2(candidate,p)
        if modified:_synchronize_pdf(p,pdf,{})
    prs=Presentation(p)
    adjustment=measure_space(prs,pdf,gap,True)
    if adjustment['changes']:
        with tempfile.TemporaryDirectory(prefix='r9_spacing_',dir=p.parent) as temp:
            staged=Path(temp)/p.name
            staged_pdf=Path(temp)/pdf.name
            prs.save(staged)
            shutil.copy2(pdf,staged_pdf)
            _synchronize_pdf(staged,staged_pdf,{})
            final=measure_space(Presentation(staged),staged_pdf,gap)
            if final['rows']==adjustment['rows'] and final['max_error_pt']<=adjustment['max_error_pt']+.1:
                shutil.copy2(staged,p)
                shutil.copy2(staged_pdf,pdf)
    prs=Presentation(p)
    verify_source_notes(prs,notes_proof)
    spacing=measure_space(prs,pdf,gap)
    all_points=represented(prs)
    if notes_proof['duplicate_notes']:issues.append('DUPLICATE_SLIDE_NOTES')
    if complete and source.suffix.lower()=='.docx' and include_references:
        from .r7_g8_postprocess import bibliography
        bib_entries=bibliography(source)
        displayed=' '.join(norm(_text(sl)) for sl in prs.slides if norm(_text(sl)).lower().startswith(('references','bibliography')))
        from docx import Document
        if Document(source).element.xpath('.//w:sdt/w:sdtPr/w:bibliography') and any(displayed.count(x)!=1 for x in bib_entries):
            issues.append('REFERENCE_FIELD_PARITY_REVIEW')
    if spacing['unverified'] or spacing['max_error_pt']>1.0:issues.append('BULLET_SPACING_REVIEW')
    pics=_pictures(prs);table_rows=_rows(prs)
    table_ids=[]; figure_ids=[];missing_paragraphs=[]
    for table in doc.get('tables',[]):
        source_rows=[[norm(c) for c in row] for row in table.get('rows',[])]
        from collections import Counter
        required=Counter(map(tuple,source_rows))
        if required and not (required-Counter(map(tuple,table_rows))):
            table_ids.append(table['id'])
            for row in source_rows:table_rows.remove(row)
        else:issues.append('TABLE_INCOMPLETE:'+table['id'])
    # Original hashes are recorded in source inventory for DOCX. PDF path bytes
    # are independently checked from the unchanged evidence ZIP.
    figure_hashes={};
    for i,f in enumerate(doc.get('figures',[]),1):
        if str(f['id']).startswith('PAGE_REVIEW_'):continue
        expected=f.get('source_sha256')
        if not expected:
            expected=next((v for n,v in assets.items() if n.startswith(f'figures/{i:04d}.')),None)
        if expected in pics:figure_ids.append(f['id']);figure_hashes[f['id']]=expected
        else:issues.append('FIGURE_NOT_EXACT_IN_PPTX:'+f['id'])
    pdf_checks=figure_pdf_check(prs,pdf,set(figure_hashes.values()))
    figure_visual={fid:pdf_checks.get(h,{'pass':False}) for fid,h in figure_hashes.items()}
    for fid,v in figure_visual.items():
        if not v.get('pass'):issues.append('FIGURE_PDF_VISUAL_REVIEW:'+fid)
    for i,sec in enumerate(doc.get('sections',[])):
        if is_reference_heading(sec.get('heading','')):continue
        for j,para in enumerate(str(sec.get('text','')).splitlines()):
            para=norm(para)
            if para and para not in all_points and not any(para in norm(_text(s)) or para in norm(_notes(s)) for s in prs.slides):
                missing_paragraphs.append({'section':sec.get('heading'),'section_index':i,'paragraph_index':j,'sha256':sha(para.encode())})
    if complete and missing_paragraphs:issues.append('SOURCE_PARAGRAPHS_NOT_REPRESENTED')
    math={'state':'NOT_APPLICABLE'}
    if receipt.get('source_equations',0):
        math=certify(source,p,pdf,receipt)
        if math.get('state')!='PASS':issues.append('EQUATION_PDF_VISUAL_VERIFICATION_FAILED')
    policy={**output.get('evidence_packaging',{}),'tables_in_deck':len(table_ids),'figures_in_deck':len(figure_ids),
            'in_deck_exhibit_ids':table_ids+figure_ids,'evidence_preserved':not any(x.startswith(('TABLE_', 'FIGURE_', 'EQUATION_')) for x in issues),'count_basis':'FINAL_EDITABLE_PPTX_BYTES_AND_ROWS'}
    (p.parent/'SOURCE_EVIDENCE_POLICY.json').write_text(json.dumps(policy,indent=2,ensure_ascii=False))
    output['evidence_packaging']=policy
    report={'decision':'PASS_SOURCE_INVENTORY' if complete and not issues else 'REVIEW_REQUIRED' if issues else 'CONCISE_COVERAGE_REPORTED',
            'final_speaker_notes':notes_proof,'bullet_spacing':spacing,'complete_mode':complete,'source_sha256':data.get('source_sha256'),'issues':issues,'missing_paragraphs':missing_paragraphs,
            'table_ids_verified':table_ids,'figure_ids_exact_bytes_verified':figure_ids,'figure_pdf_visual_checks':figure_visual,'math_placement':receipt,'math_pdf_audit':math,
            'actual_slides':len(prs.slides),'pptx_sha256':sha(p.read_bytes()),'pdf_sha256':sha(pdf.read_bytes()),
            'limitations':['PPTX text or notes coverage only; independent manuscript semantic review and human PDF visual review remain required.',
                           'Native Word equations use source-OMML rendered images, not editable PowerPoint equations. Original editable Word file retained in evidence ZIP.',
                           'PDF extraction, headers, footnotes, embedded charts and unsupported formats require review.']}
    output['complete_source_integrity']=report;output['speaker_note_audit']=notes_proof;output['slide_preflight']=preflight_pptx(p,source_notes=notes_proof);output['actual_slides']=len(prs.slides)
    report_path=Path(output['quality_report_path'])
    j=json.loads(report_path.read_text());j.update({'speaker_note_audit':notes_proof,'complete_source_integrity':report,'evidence_packaging':policy,'slide_preflight':output['slide_preflight'],'actual_slides':len(prs.slides),'ready_to_submit':False})
    report_path.write_text(json.dumps(j,indent=2,ensure_ascii=False,default=str))
    (p.parent/'FINAL_COMPLETE_SOURCE_AUDIT.json').write_text(json.dumps(report,indent=2,ensure_ascii=False,default=str))
    return output
