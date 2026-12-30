"""Raymuz: source-grounded academic planning and deterministic PPTX rendering.
Copyright (c) 2026. Generated project starter; inspect and test on your manuscripts.
"""
from __future__ import annotations
import hashlib, json, math, re
from collections import defaultdict
from pathlib import Path
from typing import Any

DEFAULT_RULES = {
    'institution': 'Institution not supplied',
    'department': '', 'author': '', 'supervisor': '',
    'title': '', 'kind': 'thesis', 'minutes': 15,
    'max_slides': 18, 'include_all_exhibits': True,
    'appendix_exempt_from_limit': False,
    'font': 'Aptos', 'primary_hex': '17365D', 'accent_hex': '4472C4',
    'logo_path': '', 'template_path': '', 'language': 'en',
    'approved_institution_rules': False,
}
SECTION_PATTERN = re.compile(r'^(?:\d+(?:\.\d+)*\s+)?(abstract|introduction|background|problem statement|research problem|literature review|related work|objectives?|research questions?|hypotheses?|methodology|methods?|research design|experiments?|implementation|results?|findings?|discussion|conclusion(?:s)?|limitations?|future work|references|bibliography|appendix|contributions?|recommendations?)\s*:?$', re.I)
EXHIBIT_CAPTION = re.compile(r'(?im)^\s*(fig(?:ure)?\.?|diagram|chart|table)\s*\d+[.:\s-]')

def sha256_file(path: str | Path) -> str:
    h=hashlib.sha256()
    with open(path,'rb') as f:
        for chunk in iter(lambda: f.read(1024*1024), b''): h.update(chunk)
    return h.hexdigest()

def normalize_space(s: Any) -> str:
    return re.sub(r'\s+', ' ', str(s or '')).strip()

def safe_part(s: str, limit=100):
    return re.sub(r'[^a-zA-Z0-9_.-]+', '_', str(s))[:limit]

def split_sentences(text: str):
    from .r9_flow import sentences
    return [piece for line in str(text or '').splitlines() for piece in sentences(line) if len(piece)>=24]

def extract_docx(path: str | Path, out_dir: Path) -> dict:
    from docx import Document
    from docx.oxml.ns import qn
    doc=Document(str(path)); sections=[]; tables=[]; figures=[]; warnings=[]
    doc_title=normalize_space(doc.core_properties.title) or next((normalize_space(p.text) for p in doc.paragraphs if p.text.strip() and ((p.style.name or '').lower() in ('title','subtitle'))),'')
    current={'heading':'Introduction','text': [], 'page': None}
    image_context={}; prior_caption=''; last_image_ids=[]
    def flush():
        if current['text']:
            sections.append({'heading':current['heading'], 'text':'\n'.join(current['text']), 'page':current['page']})
    try:
        iterator=doc.iter_inner_content()
    except AttributeError:
        iterator=list(doc.paragraphs)+list(doc.tables)
    for item in iterator:
        if hasattr(item,'style') and hasattr(item,'text'):
            from .r9_flow import inline
            txt=inline(item).strip()
            rids=[x.get(qn('r:embed')) for x in item._p.xpath('.//a:blip') if x.get(qn('r:embed'))]
            if rids:
                for rid in rids:
                    image_context[rid]={'section':current['heading'],'caption':prior_caption if prior_caption.lower().startswith(('figure ','fig. ','chart ','image ')) else ''}
                last_image_ids=rids
            elif txt and last_image_ids and txt.lower().startswith(('figure ','fig. ','chart ','image ')):
                for rid in last_image_ids:
                    if not image_context[rid]['caption']:image_context[rid]['caption']=txt
                last_image_ids=[]
            elif txt:last_image_ids=[]
            if not txt: continue
            prior_caption=txt
            style=(item.style.name or '').lower() if item.style else ''
            if style in ('title','subtitle') and normalize_space(txt)==doc_title:continue
            if ((style.startswith('heading') or style in ('apa1','apa2','apa3')) and len(txt)<145 and not ('......' in txt)) or (len(txt)<145 and SECTION_PATTERN.match(txt)) or (len(txt)<145 and re.match(r'^\d+(?:\.\d+){1,5}\s+[^\n]{3,125}$',txt) and not re.search(r'\.{5,}',txt)):
                flush(); current={'heading':txt,'text':[], 'page': None}
            else: current['text'].append(txt)
        elif hasattr(item,'rows'):
            rows=[[normalize_space(c.text) for c in r.cells] for r in item.rows]
            if rows and any(any(c for c in row) for row in rows):
                tables.append({'id':f'TABLE_{len(tables)+1:03d}', 'page':None,
                               'section':current['heading'], 'rows':rows,
                               'review_required': False})
    flush()
    media_dir=out_dir/'exhibits'; media_dir.mkdir(parents=True,exist_ok=True)
    from .r9_flow import supplemental_tables,grouped_art
    supplemental_tables(doc,tables)
    grouped_art(doc,media_dir,figures,warnings)
    seen=set()
    for rid,rel in doc.part.rels.items():
        if not rel.reltype.endswith('/image'): continue
        part=rel.target_part; blob=part.blob
        checksum=hashlib.sha256(blob).hexdigest()
        if checksum in seen: continue
        seen.add(checksum)
        suffix=Path(part.partname).suffix.lower() or '.png'
        if suffix not in ('.png','.jpg','.jpeg','.bmp','.gif','.tiff','.emf','.wmf'):
            warnings.append(f'Unsupported image format {suffix}; manual review required')
            continue
        f=media_dir/f'FIGURE_{len(figures)+1:03d}{suffix}'
        f.write_bytes(blob)
        figures.append({'id':f'FIGURE_{len(figures)+1:03d}', 'path':str(f),
                        'page':None,'section':image_context.get(rid,{}).get('section','Unresolved DOCX image location'), 'caption':image_context.get(rid,{}).get('caption',''),
                        'review_required':True,'source_sha256':checksum})
    return {'sections':sections,'tables':tables,'figures':figures,'warnings':warnings,'title':doc_title}



def _ordered_pdf_text_blocks(page):
    """Read independent source blocks in column order, never zip two columns by Y.

    This operation reads original PDF text only; it neither reconstructs words
    nor labels front matter as scientific evidence. Separate text blocks are
    retained as passages so later scoring cannot concatenate unrelated text.
    """
    blocks=[]
    for raw in page.get_text('blocks'):
        if len(raw)<7 or int(raw[6])!=0:continue
        x0,y0,x1,y1,text=raw[:5]
        if not str(text).strip():continue
        if not all(math.isfinite(float(v)) for v in (x0,y0,x1,y1)):continue
        blocks.append({'x0':float(x0),'y0':float(y0),'x1':float(x1),
                       'y1':float(y1),'text':str(text)})
    middle=(page.rect.x0+page.rect.x1)/2
    left=[b for b in blocks if b['x1']<=middle+page.rect.width*.035]
    right=[b for b in blocks if b['x0']>=middle-page.rect.width*.035]
    two_col=len(left)>=2 and len(right)>=2
    if not two_col:
        return sorted(blocks,key=lambda b:(round(b['y0'],1),b['x0'])),False
    # Full-width title/header panels form natural reading-order boundaries.
    spanning=[b for b in blocks if b not in left and b not in right]
    output=[]
    boundaries=sorted(spanning,key=lambda b:(b['y0'],b['x0']))
    cutoffs=[float('-inf')]+[b['y0'] for b in boundaries]+[float('inf')]
    for band in range(len(cutoffs)-1):
        lower,upper=cutoffs[band:band+2]
        candidates=[b for b in blocks if b not in spanning and lower<=b['y0']<upper]
        output += sorted([b for b in candidates if b in left],key=lambda b:(b['y0'],b['x0']))
        output += sorted([b for b in candidates if b in right],key=lambda b:(b['y0'],b['x0']))
        output += sorted([b for b in candidates if b not in left and b not in right],key=lambda b:(b['y0'],b['x0']))
        if band<len(boundaries):output.append(boundaries[band])
    # Exactly once, even for unusually shaped figure/caption text regions.
    assert len(output)==len(blocks) and {id(b) for b in output}=={id(b) for b in blocks}
    return output,True


def pdf_layout_sections(pdf_path):
    """Return manuscript sections with paragraph provenance and per-page audit.

    Text stays as published; the source bytes are never changed. Paragraph
    boundaries prevent a publication notice in one column from being grafted
    into a neighboring research sentence during evidence selection.
    """
    import fitz
    doc=fitz.open(str(pdf_path));sections=[];pages=[]
    current={'heading':'Document opening','text':[],'page':1,'passages':[]}
    def add_fragment(lines,page):
        value=' '.join(x for x in lines if x)
        if value:
            current['text'].extend(lines)
            current['passages'].append(value)
    def flush():
        if current['text']:
            sections.append({'heading':current['heading'],'text':'\n'.join(current['text']),
                             'page':current['page'],'passages':list(current['passages'])})
    try:
        for i,page in enumerate(doc,1):
            blocks,two_col=_ordered_pdf_text_blocks(page)
            pages.append({'page':i,'text_blocks':len(blocks),'two_column_detected':two_col})
            for block in blocks:
                pending=[]
                for line in block['text'].splitlines():
                    item=line.strip()
                    if not item:continue
                    if len(item)<105 and SECTION_PATTERN.match(item):
                        add_fragment(pending,i);pending=[]
                        flush()
                        current={'heading':item,'text':[],'page':i,'passages':[]}
                    else:pending.append(item)
                add_fragment(pending,i)
        flush()
        return sections,{'source_sha256':sha256_file(pdf_path),'pages':pages,
                         'section_count':len(sections),
                         'passage_count':sum(len(s['passages']) for s in sections),
                         'preserved_original_pdf':True,'human_review_required':True}
    finally:doc.close()


def extract_pdf(path: str | Path, out_dir: Path) -> dict:
    import fitz
    doc=fitz.open(str(path)); sections=[]; tables=[]; figures=[]; warnings=[]
    pdf_title=normalize_space((doc.metadata or {}).get('title'))
    if pdf_title.lower() in ('microsoft word','document','untitled'):pdf_title='' 
    media_dir=out_dir/'exhibits'; media_dir.mkdir(parents=True,exist_ok=True)
    current={'heading':'Document opening', 'text':[], 'page':1}
    seen_images={}
    def flush():
        if current['text']:
            sections.append({'heading':current['heading'],'text':'\n'.join(current['text']), 'page':current['page']})
    for idx, pg in enumerate(doc):
        page_num=idx+1
        raw=pg.get_text('text', sort=True) or ''
        for line in raw.splitlines():
            s=line.strip()
            if not s: continue
            if len(s)<105 and SECTION_PATTERN.match(s):
                flush(); current={'heading':s,'text':[], 'page':page_num}
            else: current['text'].append(s)
        try:
            finder=pg.find_tables()
            for tb in finder.tables:
                rows=[[normalize_space(c) for c in r] for r in (tb.extract() or [])]
                if rows:
                    # Use only a nearby, explicitly printed table caption.
                    # Multiple tables on one PDF page must not inherit the
                    # same first-found caption when geometry is ambiguous.
                    near_table_caption=''
                    box=fitz.Rect(tb.bbox)
                    matches=[]
                    for caption_line in raw.splitlines():
                        caption_line=caption_line.strip()
                        if not re.match(r'(?i)^table\s+\d+\b',caption_line):continue
                        for cb in pg.search_for(caption_line[:90]):
                            vertical=min(abs(cb.y0-box.y1),abs(box.y0-cb.y1))
                            horizontal=abs((cb.x0+cb.x1-box.x0-box.x1)/2)
                            if vertical<=110 and horizontal<=pg.rect.width*.70:
                                matches.append((vertical,caption_line))
                    if matches: near_table_caption=min(matches)[1][:230]
                    tables.append({'id':f'TABLE_{len(tables)+1:03d}', 'page':page_num,
                                   'section':current['heading'], 'rows':rows,
                                   'caption':near_table_caption,
                                   'review_required': True})
        except Exception as exc:
            warnings.append(f'PDF table detection unavailable on page {page_num}: {type(exc).__name__}')
        for pic in pg.get_images(full=True):
            xref=pic[0]
            if xref in seen_images:
                seen_images[xref].setdefault('other_pages',[]).append(page_num)
                continue
            try:
                pix=fitz.Pixmap(doc,xref)
                if pix.n not in (1,3): pix=fitz.Pixmap(fitz.csRGB,pix)
                img=pix.tobytes('png')
                if len(img)>15*1024*1024:
                    warnings.append(f'Large image on page {page_num} requires manual review'); continue
                f=media_dir/f'FIGURE_{len(figures)+1:03d}.png'; f.write_bytes(img)
                # Use image placement and nearby explicit figure captions, never page-level
                # caption co-occurrence alone, to support an image-to-caption association.
                near_caption=''
                image_boxes=pg.get_image_rects(xref)
                if image_boxes:
                    image_box=image_boxes[0]
                    for cap_line in raw.splitlines():
                        cap_line=cap_line.strip()
                        if not re.match(r'(?i)^fig(?:ure)?\.?\s*\d+\b',cap_line): continue
                        cap_rects=pg.search_for(cap_line[:90])
                        if not cap_rects: continue
                        cap_box=cap_rects[0]
                        vertical=min(abs(cap_box.y0-image_box.y1),abs(image_box.y0-cap_box.y1))
                        center_gap=abs((cap_box.x0+cap_box.x1-image_box.x0-image_box.x1)/2)
                        if vertical<=100 and center_gap <= pg.rect.width*.60:
                            near_caption=cap_line[:230]
                            break
                it={'id':f'FIGURE_{len(figures)+1:03d}', 'page':page_num,
                    'section':current['heading'], 'path':str(f),
                    'source_caption':near_caption,'source_xref':xref,
                    'review_required':True, 'source_sha256':hashlib.sha256(img).hexdigest()}
                figures.append(it); seen_images[xref]=it
            except Exception as exc:
                warnings.append(f'Image xref={xref} page {page_num} unextractable: {exc}')
        if EXHIBIT_CAPTION.search(raw):
            # A page preview is a review artifact, not an identified individual figure.
            # Captures vector diagrams that do not appear in get_images().
            f=media_dir/f'PAGE_REVIEW_{page_num:03d}.png'
            pg.get_pixmap(matrix=fitz.Matrix(1.35,1.35),alpha=False).save(str(f))
            figures.append({'id':f'PAGE_REVIEW_{page_num:03d}', 'page':page_num,
                            'section':current['heading'], 'path':str(f),
                            'review_required':True, 'page_preview_only':True})
            warnings.append(f'Page {page_num} contains figure/table captions; verify exact vector exhibits')
    flush(); doc.close()
    # Replace only selection-text organization. Original table/image extraction
    # above and all source assets remain exactly as recovered.
    sections,layout_audit=pdf_layout_sections(path)
    warnings.append('PDF text reading order partitioned into independent blocks; review page layouts')
    return {'sections':sections,'tables':tables,'figures':figures,'warnings':warnings,'title':pdf_title}

def ingest_manuscript(path: str | Path, workspace: str | Path) -> dict:
    path=Path(path); work=Path(workspace); work.mkdir(parents=True, exist_ok=True)
    if path.suffix.lower()=='.pdf': content=extract_pdf(path,work)
    elif path.suffix.lower()=='.docx': content=extract_docx(path,work)
    else: raise ValueError('Upload PDF or DOCX only')
    content.update({'document_id':sha256_file(path)[:16], 'source_path':str(path),
                    'source_sha256':sha256_file(path), 'source_name':path.name,
                    'extraction_version':'raymuz-extractor-1'})
    dest=work/'manuscript_inventory.json'; dest.write_text(json.dumps(content,indent=2,ensure_ascii=False),encoding='utf-8')
    return content

ACADEMIC_KINDS={
    'article':['Introduction','Research problem','Research approach','Results','Discussion','Contribution','Conclusion'],
    'thesis':['Introduction','Research problem','Objectives','Literature / gap','Methodology','Results','Discussion','Conclusion'],
    'dissertation':['Introduction','Research problem','Research questions','Research gap','Methodology','Results','Discussion','Original contribution','Conclusion'],
    'project':['Introduction','Problem','Requirements','Design','Implementation','Testing','Results','Conclusion'],
    'proposal':['Background','Research gap','Objectives','Questions','Proposed methodology','Feasibility','Expected contribution'],
    'conference':['Introduction','Research problem','Research approach','Results','Discussion','Contribution','Conclusion'],
    'capstone':['Introduction','Problem','Requirements','Design','Implementation','Testing','Results','Conclusion'],
    'literature_review':['Introduction','Research problem','Literature / gap','Methodology','Results','Discussion','Research gap','Conclusion'],
    'seminar':['Introduction','Objectives','Background','Methodology','Results','Discussion','Conclusion'],
    'report':['Introduction','Objectives','Methodology','Results','Discussion','Recommendations','Conclusion'],
}
KEYS={
    'Introduction':['introduction','background','abstract'],
    'Research problem':['research problem','problem statement','problem','motivation'],
    'Objectives':['objective','aim','purpose'],
    'Research questions':['question','hypothesis'],
    'Research gap':['literature','related work','gap','background'],
    'Literature / gap':['literature','related work','gap'],
    'Methodology':['method','design','experiment'],
    'Proposed methodology':['method','proposed'],
    'Research approach':['method','design'],
    'Implementation':['implementation','system','prototype'],
    'Design':['architecture','design','framework'],
    'Testing':['test','evaluation','validation'],
    'Results':['result','finding','evaluation'],
    'Discussion':['discussion','interpretation'],
    'Contribution':['contribution','novelty'],
    'Original contribution':['contribution','novelty'],
    'Conclusion':['conclusion','recommendation'],
    'Feasibility':['feasibility','timeline','resources'],
    'Expected contribution':['contribution','expected'],
    'Requirements':['requirements','specification'],
    'Recommendations':['recommendation','future work','action'],
    'Background':['background','context','introduction'],
    'Questions':['question','hypothesis'],
    'Problem':['problem statement','problem'],
}

def best_sections(doc: dict, topic: str, limit=2):
    words=KEYS.get(topic,[topic.lower()]); hits=[]
    for i, s in enumerate(doc.get('sections',[])):
        head=s['heading'].lower(); text=s.get('text','')
        score=sum(6 if w in head else 0 for w in words)
        score+=sum(min(2,text.lower().count(w)) for w in words)
        if score: hits.append((score,i,s))
    if not hits:
        return doc['sections'][:1] if doc.get('sections') and topic=='Introduction' else []
    # Do not consume a conclusion under Results merely because it mentions findings.
    # If matching section headings exist, prefer ONLY heading-matched sections.
    heading_hits=[r for r in hits if any(w in r[2]['heading'].lower() for w in words)]
    chosen=heading_hits if heading_hits else hits
    return [s for _,_,s in sorted(chosen,key=lambda v:(-v[0],v[1]))[:limit]]

def build_rule_plan(doc: dict, requirements: dict) -> dict:
    """Conservative baseline. Excerpts are source sentences, not invented research results."""
    cfg={**DEFAULT_RULES,**requirements}; kind=cfg['kind'].lower()
    topics=ACADEMIC_KINDS.get(kind,ACADEMIC_KINDS['thesis'])
    slides=[]; missing=[]; ids_seen=set()
    for topic in topics:
        sources=best_sections(doc,topic)
        if not sources:
            missing.append(topic); continue
        bullets=[]; citations=[]
        for src in sources:
            sn=split_sentences(src.get('text',''))
            if not sn:
                sn=[normalize_space(src.get('text',''))]
            for sentence in sn:
                if len(bullets)>=4: break
                if not sentence: continue
                # do not truncate assertions mid-sentence
                if len(sentence)>270: continue
                if sentence.lower() in ids_seen: continue
                bullets.append(sentence)
                ids_seen.add(sentence.lower())
                citations.append({'section':src['heading'],'page':src.get('page'), 'exact_excerpt':sentence})
        if not bullets:
            missing.append(topic); continue
        from .speaker_notes import narrate_slide
        speaking=narrate_slide({'title':topic,'bullets':bullets[:4],'citations':citations[:4]},doc)
        slides.append({'title':topic,'bullets':bullets[:4], 'speaker_notes':speaking,
                       'citations':citations[:4], 'estimated_minutes':1.5})
    return {'schema_version':'1.0','document_id':doc['document_id'],
            'requirements':cfg, 'slides':slides, 'missing_sections':missing,
            'source_exhibits': {'tables':[x['id'] for x in doc['tables']],
                                'figures':[x['id'] for x in doc['figures']]},
            'generation_method':'extractive-rule-baseline',
            'review_required':True, 'ready_to_submit':False}

def validate_plan(plan:dict, doc:dict)->dict:
    defects=[]; bullets_total=0
    section_names={s['heading'] for s in doc.get('sections',[])}
    for i,s in enumerate(plan.get('slides',[]),1):
        if not s.get('title') or not s.get('bullets'): defects.append(f'Slide {i} missing title/bullets')
        if not s.get('speaker_notes'): defects.append(f'Slide {i} missing speaker notes')
        for c in s.get('citations',[]):
            if c.get('section') not in section_names:
                defects.append(f'Slide {i} cites an absent section')
            elif c.get('exact_excerpt'):
                corresponding=[p['text'] for p in doc['sections'] if p['heading']==c['section']]
                norm_c=normalize_space(c['exact_excerpt'])
                if not any(norm_c in normalize_space(x) for x in corresponding):
                    defects.append(f'Slide {i} excerpt does not match source text')
        bullets_total+=len(s.get('bullets',[]))
    return {'valid_schema_and_grounding':not defects,'defects':defects,
            'slides':len(plan.get('slides',[])), 'bullets':bullets_total,
            'missing_sections':plan.get('missing_sections',[]),
            'requires_human_review':True}


def render_pptx(plan:dict, doc:dict, outfile: str | Path, requirements:dict)->dict:
    """Deterministic, editable Office-style slides. Fails when requested hard limits conflict."""
    from pptx import Presentation
    from pptx.util import Inches,Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    from pptx.enum.shapes import MSO_SHAPE
    from PIL import Image
    cfg={**DEFAULT_RULES, **requirements}
    max_slides=int(cfg['max_slides']); minutes=int(cfg['minutes'])
    if not 1 <= max_slides <= 400 or minutes<=0: raise ValueError('Invalid max_slides/minutes')
    hex_color=lambda h: RGBColor.from_string(h.lstrip('#').upper())
    primary=hex_color(cfg['primary_hex']); accent=hex_color(cfg['accent_hex'])
    pptx_template=cfg.get('template_path','')
    prs=Presentation(pptx_template) if pptx_template else Presentation()
    if not pptx_template:
        prs.slide_width= Inches(13.333); prs.slide_height= Inches(7.5)
    width,height=prs.slide_width/Inches(1),prs.slide_height/Inches(1)
    blank=next((l for l in prs.slide_layouts if l.name.lower()=='blank'),prs.slide_layouts[-1])
    exhibits=[]
    if cfg.get('include_all_exhibits',True):
        for t in doc.get('tables',[]):
            rows=t['rows']; chunk_size=8
            for j in range(1,len(rows),chunk_size):
                piece=rows[:1]+rows[j:j+chunk_size]
                if len(piece)>1: exhibits.append(('table',t,piece))
            if len(rows)<=1: exhibits.append(('table',t,rows))
        for f in doc.get('figures',[]): exhibits.append(('figure',f,None))
    needs_title=1; needs_notes=len(plan['slides']); needs_refs=0
    appendix_count=len(exhibits)
    total=needs_title+needs_notes+appendix_count+needs_refs
    counted=needs_title+needs_notes+(0 if cfg.get('appendix_exempt_from_limit') else appendix_count)
    if counted>max_slides:
        raise ValueError(f'Slide cap conflict: {counted} needed (including {appendix_count} exhibit slides) but max_slides={max_slides}. Increase cap or permit appendix_exempt_from_limit; no exhibits silently omitted.')
    def add_notes(slide,text):
        try:
            frame=slide.notes_slide.notes_text_frame
            if frame is None: raise RuntimeError('notes text frame absent')
            frame.text=normalize_space(text)
        except Exception as exc:
            raise RuntimeError(f'Cannot attach speaker notes: {exc}') from exc
    def textbox(slide, x,y,w,h,text, size=22, bold=False,color=None,align=None):
        shape=slide.shapes.add_textbox(Inches(x),Inches(y), Inches(w), Inches(h))
        tf=shape.text_frame; tf.clear(); tf.word_wrap=True
        p=tf.paragraphs[0]; p.text=str(text); p.font.name=cfg['font']; p.font.size=Pt(size)
        p.font.bold=bold; p.font.color.rgb=color or primary
        if align is not None: p.alignment=align
        return shape
    def new_slide(title, num):
        s=prs.slides.add_slide(blank)
        line=s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0,0,prs.slide_width, Inches(.14))
        line.fill.solid(); line.fill.fore_color.rgb=primary; line.line.fill.background()
        textbox(s,.58,.40,width-1.15,.70,title,31,True,primary)
        textbox(s,.62,height-.49,width-1.6,.27,
                f"{cfg['institution']}  •  {num}",10,False,accent)
        return s
    title=cfg.get('title') or Path(doc['source_name']).stem
    s=new_slide(title,1)
    textbox(s,0.65,2.1,width-1.35,.75,cfg['institution'],27,True,primary)
    detail='  ·  '.join(x for x in [cfg.get('department',''), cfg.get('author',''),cfg.get('supervisor','')] if x)
    if detail: textbox(s,.65,3.0,width-1.35,.8,detail,17,False,accent)
    textbox(s,.65,4.0,width-1.35,.45,f"{cfg['kind'].title()}  |  {minutes} minutes",16)
    logo=cfg.get('logo_path')
    if logo and Path(logo).exists():
        s.shapes.add_picture(logo, Inches(width-2.4), Inches(height-2.5), height=Inches(1.2))
    from .speaker_notes import cover_narrative, narrate_slide, exhibit_narrative
    add_notes(s,cover_narrative(cfg,doc))
    main_minutes=max(.3,(minutes-.9)/max(1,len(plan['slides'])))
    for n, item in enumerate(plan['slides'],2):
        s=new_slide(item['title'],n)
        if len(item['bullets'])>5:
            raise ValueError(f"Slide {n} has {len(item['bullets'])} bullets (max 5)")
        for k,b in enumerate(item['bullets']):
            if len(b)>270: raise ValueError(f'Slide {n} bullet too long; edit before rendering')
            shape=textbox(s,.75,1.45+k*1.06,width-1.55,.88,'•  '+b,17,False,primary)
        loc=[]
        for c in item.get('citations',[]):
            src=c.get('section',''); pg=c.get('page')
            token=src+(f' p.{pg}' if pg else '')
            if token not in loc: loc.append(token)
        if loc: textbox(s,.75,height-.86,width-1.5,.28,'Source: '+', '.join(loc)[:190],10,False,accent)
        add_notes(s,narrate_slide(item,doc))
    first_exhibit_number=len(prs.slides)+1
    for i,(typ,item,rows) in enumerate(exhibits):
        s=new_slide(f"Appendix — {item['id']}",first_exhibit_number+i)
        if typ=='table':
            if not rows: raise ValueError('Empty source table')
            ncols=max(1,max(len(x) for x in rows)); nrows=len(rows)
            if ncols>9: raise ValueError(f"{item['id']} has {ncols} columns; requires a landscape/large-table review")
            shape=s.shapes.add_table(nrows,ncols,Inches(.6),Inches(1.4),Inches(width-1.2),Inches(min(height-2.3,nrows*.63))).table
            for r_idx, row in enumerate(rows):
                for c_idx, val in enumerate(row):
                    cell=shape.cell(r_idx,c_idx); cell.text=val or ''
                    for p in cell.text_frame.paragraphs:
                        p.font.name=cfg['font']; p.font.size=Pt(12 if ncols<=5 else 10)
                        p.font.color.rgb=primary; p.font.bold=(r_idx==0)
        else:
            f=Path(item['path'])
            if not f.exists(): raise FileNotFoundError(f'Original exhibit missing: {f}')
            try:
                with Image.open(f) as im:
                    iw,ih=im.size
                availw=width-1.3; availh=height-2.1
                scale=min(availw/iw,availh/ih)
                dw,dh=iw*scale,ih*scale
                s.shapes.add_picture(str(f),Inches((width-dw)/2),Inches(1.35),width=Inches(dw),height=Inches(dh))
            except Exception as exc: raise RuntimeError(f'Unsupported source figure {f}: {exc}') from exc
        add_notes(s,exhibit_narrative(item,rows if typ=='table' else None))
    out=Path(outfile); out.parent.mkdir(parents=True,exist_ok=True)
    prs.save(str(out))
    if not out.exists() or out.stat().st_size<1000: raise RuntimeError('PPTX was not saved successfully')
    check=Presentation(str(out))
    if len(check.slides)!=total: raise RuntimeError('Slide count mismatch on reopen')
    notes_ok=all(slide.has_notes_slide for slide in check.slides)
    report={'pptx_path':str(out), 'sha256':sha256_file(out), 'actual_slides':len(check.slides),
            'content_slides':len(plan['slides']),'exhibit_slides':appendix_count,
            'speaker_notes_present':notes_ok, 'within_slide_limit':counted<=max_slides,
            'unverified_exhibits':[x['id'] for x in doc.get('figures',[])+doc.get('tables',[]) if x.get('review_required')],
            'institutional_rules_verified':bool(cfg.get('approved_institution_rules')),
            'ready_to_submit':False, 'human_review_required':True,
            'message':'Generated and reopened successfully; render visually and inspect every exhibit before submission.'}
    (out.parent/'validation_report.json').write_text(json.dumps(report,indent=2),encoding='utf-8')
    return report
