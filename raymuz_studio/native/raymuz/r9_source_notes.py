"""Rebuild the final notes from source evidence, independently of draft narration."""
from pathlib import Path
import hashlib, re
from .presentation_customization import _bullet_pairs
from pptx.enum.shapes import MSO_SHAPE_TYPE

def clean(v):
    return ' '.join(str(v or '').split())

def sig(t):
    return hashlib.sha256(t.encode('utf-8')).hexdigest()

def key(t):
    return clean(t).casefold()

def source_index(doc):
    return [(i,j,clean(s['heading']),clean(line),s.get('page'))
            for i,s in enumerate(doc.get('sections',[]))
            for j,line in enumerate(str(s.get('text','')).splitlines()) if clean(line)]

def matches(para,point):
    # A number, symbol or negation must not be lost by tokenizing or case folding.
    if not point:return False
    for match in re.finditer(re.escape(point),para):
        left=para[:match.start()]
        right=para[match.end():]
        if left and (not left[-1].isspace() or not left.rstrip().endswith(('.','?','!','。','！','？'))):continue
        if right and (not right[0].isspace() or not point.endswith(('.','?','!','。','！','？'))):continue
        return True
    return False

def scoped(index,title,footers):
    # Restrict by exact source labels and any PDF page numbers the renderer retained.
    sections={key(r[2]) for r in index}
    labels=set()
    for footer in footers:
        for token in footer.split(' · '):
            if key(token) in sections:labels.add((key(token),None));continue
            ref=re.fullmatch(r'(.+?)\s+p\.\s*(\d+)',token,re.I)
            if ref and key(ref[1]) in sections:labels.add((key(ref[1]),ref[2]))
    if footers and not labels:raise ValueError('UNRESOLVED_SOURCE_FOOTER')
    if not labels:
        title=key(title)
        if title not in sections:title=re.sub(r'\s+\(\d+\)$','',title)
        if title in sections:labels.add((title,None))
    return [r for r in index if not labels or (key(r[2]),None) in labels or
            (key(r[2]),str(r[4])) in labels]

def points_of(slide):
    # The standard layout uses oval/text pairs. Continuation layouts use explicit list paragraphs.
    by_id={t.shape_id for _,t in _bullet_pairs(slide)}
    points=[]
    for shape in slide.shapes:
        if not shape.has_text_frame:continue
        if shape.shape_id in by_id:
            points.append(clean(shape.text));continue
        for paragraph in shape.text_frame.paragraphs:
            value=clean(paragraph.text)
            if value.startswith('• '):points.append(value[2:].strip())
    return points

def resolve_deck(slides,index):
    # A single sentence may span multiple bullets or page boundaries. Reassemble
    # only adjacent displayed fragments with the same underlying source paragraph.
    info=[];assigned={};page_points={}
    for num,sl in enumerate(slides,1):
        points=points_of(sl)
        if not points:continue
        vals=[clean(x.text) for x in sl.shapes if x.has_text_frame and clean(x.text)]
        footers=[x[7:].strip() for x in vals if x.startswith('Source:')]
        try:rows=scoped(index,vals[0],footers)
        except ValueError as e:raise RuntimeError(f'SLIDE_{num}_'+str(e)) from e
        page_points[num]=points
        allowed={r[:2] for r in rows}
        for n,bullet in enumerate(points,1):info.append((num,n,bullet,allowed,rows))
    start=0
    while start<len(info):
        number,n,first,allowed,rows=info[start]
        candidates=[r for r in rows if first and first in r[3]]
        point='';resolved=False
        for end in range(start,len(info)):
            page,_,fragment,valid,_=info[end]
            if end>start and page>info[end-1][0]+1:break
            point=(point+' '+fragment).strip()
            candidates=[r for r in candidates if r[:2] in valid and point in r[3]]
            if not candidates:break
            hits=[r for r in candidates if matches(r[3],point)]
            if not hits:continue
            # If the excerpt occurs in multiple paragraphs quote only the shared
            # sentence. Never infer an unrelated paragraph from a similarity tie.
            quote=point
            for page_id in dict.fromkeys(r[0] for r in info[start:end+1]):
                fragments=[r[2] for r in info[start:end+1] if r[0]==page_id]
                width=len(fragments)
                quote=' '.join(fragments)
                assigned.setdefault(page_id,[]).append((quote,[[r[0],r[1]] for r in hits],width))
            resolved=True;start=end+1
            break
        if not resolved:
            raise RuntimeError(f'SLIDE_{number}_UNSUPPORTED_BULLET_{n}')
    return assigned,page_points

def bind(prs,doc,source,math):
    index=source_index(doc)
    assigned,page_points=resolve_deck(prs.slides,index)
    photos={f.get('source_sha256'):clean(f.get('caption')) for f in doc.get('figures',[]) if f.get('source_sha256')}
    tables={tuple(clean(v) for v in row) for t in doc.get('tables',[]) for row in t['rows']}
    equation_text={}
    if math.get('source_equations') and Path(source).suffix.lower()=='.docx':
        from docx import Document
        ps=Document(source).paragraphs
        for e in math.get('receipts',[]):
            if e.get('state')=='PLACED':
                from .r9_flow import inline,linear
                para=ps[e['paragraph']]
                from .r9_flow import sentences
                txt=next(iter(sentences(inline(para))),'')
                if not txt:
                    try:txt=clean(' '.join(linear(n) for n in para._p.xpath('.//m:oMath')))
                    except ValueError:txt=''
                equation_text[(e.get('slide'),e.get('shape_id'))]=txt
    bib_entries=[]
    group_notes={}
    labels=[r[3] for r in index]
    cover=[clean(s.text) for s in prs.slides[0].shapes if s.has_text_frame and clean(s.text)]
    institution=next((t for t in cover if len(t)>4 and re.search(r'(?i)university|college|institute',t) and any(t in v for v in labels)),'')
    speaker=next((t for t in cover if len(t)>4 and t in labels and t!=institution and len(t.split())>=2 and t.isupper()),'')
    if Path(source).suffix.lower()=='.docx':
        from .r7_g8_postprocess import bibliography
        bib_entries=bibliography(source)
        from docx import Document
        word=Document(source)
        for f in doc.get('figures',[]):
            if f.get('origin')=='word_group':
                node=word.paragraphs[f['paragraph']]._p
                vals=[clean(''.join(n.text or '' for n in el.xpath('.//*[local-name()="t"]'))) for el in node.xpath('.//*[local-name()="wgp"]//w:txbxContent')]
                group_notes[f['source_sha256']]=max(vals,key=len,default='')
    evidence=[];empty=[];bullet_count=0;used=set()
    for number,slide in enumerate(prs.slides,1):
        fields=[clean(x.text) for x in slide.shapes if x.has_text_frame and clean(x.text)]
        title=fields[0] if fields else ''
        footers=[x[7:].strip() for x in fields if x.startswith('Source:')]
        points=page_points.get(number,[])
        lines=[];bindings=[];kind='structural'
        def take(line):
            if line and line not in lines:lines.append(line)
        if points:
            bound=assigned[number]
            for quote,refs,width in bound:
                take(quote)
                bindings.append(dict(source_rows=refs,bullet_count=width,passage_sha256=sig(quote)))
            kind='body';bullet_count+=len(points)
        elif number==1:
            if clean(doc.get('title')) in fields:take(clean(doc.get('title')))
            if not lines:take(next((x for x in cover if x in labels and x!=speaker and x!=institution),''))
            kind='cover'
        else:
            # Only copy actual manuscript entries, original table cells, or corresponding image captions.
            for shape in slide.shapes:
                if shape.has_table:
                    kind='table'
                    for row in shape.table.rows:
                        cells=tuple(clean(c.text) for c in row.cells)
                        if cells in tables:take(' '.join(x for x in cells if x))
                elif shape.shape_type==MSO_SHAPE_TYPE.PICTURE:
                    h=hashlib.sha256(shape.image.blob).hexdigest()
                    if (number,shape.shape_id) in equation_text:
                        kind='equation';take(equation_text[(number,shape.shape_id)])
                    if h in photos:
                        kind='figure';caption=photos[h]
                        if caption and any(caption in r[3] for r in index):take(caption)
                        if not lines:take(group_notes.get(h,''))
                        if not lines and institution and any(institution in r for r in labels) and len(photos)==2 and group_notes:
                            take(next((x for x in labels if x.endswith(institution) and len(x)<100),''))
            if title.casefold().startswith(('references','bibliography')):
                for ref in bib_entries:
                    if any(ref in f for f in fields):take(ref);kind='references'
            if not lines:
                for row in index:
                    if row[3] in fields:take(row[3]);kind='source-text'
            if kind=='structural' and footers and title.lower() not in ('references','bibliography'):
                raise RuntimeError(f'SLIDE_{number}_UNRECOGNIZED_BODY_LAYOUT')
        if not lines and title.casefold()=='q&a':
            take(next((r[3] for r in index if 'question' in r[2].casefold() and r[3].endswith('?')),''))
        if not lines and title.casefold()=='thank you':take(speaker)
        text=clean(' '.join(lines))
        if text and text in used:
            if kind=='figure':
                subject=re.sub(r'^(?:fig(?:ure)?\.?|chart)\s+[0-9IVX]+[.:\s–—-]*','',text,flags=re.I)
                if subject and subject not in used and subject!=text:lines=[subject]
                else:lines=[]
            elif kind=='structural':
                alternatives=[r[3] for r in index if 'question' in r[2].casefold() and r[3].endswith('?')] if title.casefold()=='q&a' else []
                lines=next(([x] for x in alternatives if x not in used),[])
        if not lines:empty.append(number)
        else:used.add(clean(' '.join(lines)))
        frame=slide.notes_slide.notes_text_frame
        if frame is None:raise RuntimeError(f'SLIDE_{number}_NO_NOTES_FRAME')
        frame.text='\n'.join(lines)
        evidence.append(dict(slide=number,kind=kind,bindings=bindings,bullet_sha256=sig('\n'.join(points)),notes_sha256=sig('\n'.join(lines))))
    from collections import defaultdict
    groups=defaultdict(list)
    for i,sl in enumerate(prs.slides,1):
        value=clean(sl.notes_slide.notes_text_frame.text)
        if value:groups[sig(value)].append(i)
    return dict(method='slide_specific_source_spans',duplicate_notes=[ids for ids in groups.values() if len(ids)>1],bullet_count=bullet_count,slides=evidence,
                intentionally_empty=empty,source_sha256=doc.get('source_sha256'),verified=False)

def verify(prs,proof):
    if len(prs.slides)!=len(proof['slides']):raise RuntimeError('NOTES_SLIDE_COUNT_CHANGED')
    for row,slide in zip(proof['slides'],prs.slides):
        frame=slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
        if frame is None or sig(frame.text)!=row['notes_sha256']:
            raise RuntimeError('NOTES_READBACK_MISMATCH_'+str(row['slide']))
        if row['kind']=='body' and not frame.text.strip():raise RuntimeError('EMPTY_BODY_NOTES')
        visual=points_of(slide)
        if len(visual)!=sum(x['bullet_count'] for x in row['bindings']) or sig('\n'.join(visual))!=row['bullet_sha256']:
            raise RuntimeError('BULLET_READBACK_MISMATCH_'+str(row['slide']))
    proof['verified']=True
