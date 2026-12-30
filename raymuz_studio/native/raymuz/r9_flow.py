"""R4.3. Keep source claims, Word objects and their presentation layout together."""
from pathlib import Path
import re, subprocess, tempfile, io, hashlib, functools
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor

def clean(s):return ' '.join(str(s or '').split())

def sentences(value):
    s=clean(value)
    start=0
    for m in re.finditer(r'(?<=[.!?])\s+(?=[A-Z0-9])',s):
        before=s[start:m.start()]
        if not before or re.search(r'(?i)(?:\b(?:mr|mrs|ms|dr|prof|fig|eq|vs|no|e\.g|i\.e|et al)|\b[A-Z])\.$',before):continue
        if any(before.count(a)>before.count(b) for a,b in [('(',')'),('[',']')]):continue
        if not re.search(r'\w',before):continue
        if re.fullmatch(r'[A-Za-z_]+\s*[<>=]\s*[-+]?\d+(?:\.\d+)?\.',before):continue
        yield before
        start=m.end()
    if s[start:]:yield s[start:]

def pieces(value,limit=460):
    s=clean(value)
    if len(s)<=limit:return [s] if s else []
    out=[]
    while len(s)>limit:
        cuts=[]
        for m in re.finditer(' ',s[:limit+1]):
            n=m.start()
            if n<limit*.42 or len(s)-n<55:continue
            prefix=s[:n]
            if any(prefix.count(a)>prefix.count(b) for a,b in [('(',')'),('[',']')]):continue
            if re.match(r'[(\[]?(?:19|20)\d\d\b',s[n+1:]) or re.search(r'\b(?:Dr|Mr|Prof|al)\.$',prefix):continue
            cuts.append((int(prefix.endswith((';',':',',','.','?','!'))),n))
        if not cuts:
            from .bullet_fitting import BulletFitConflict
            raise BulletFitConflict('Long expression needs manual layout. Source text kept intact.')
        offset=max(cuts)[1]
        out.append(s[:offset]);s=s[offset+1:]
    out.append(s)
    assert clean(value)==' '.join(out)
    return out

def pages(rows,profile):
    import math
    size=max(16,float(profile.get('body_size_pt') or 22))
    width=535 if '4:3' in str(profile.get('aspect_ratio','')) else 760
    budget=max(4,int(335/(1.26*size)))
    gap=float(profile.get('bullet_gap_inches') or .19)*72
    part=[];cost=0
    for row in rows:
        lines=math.ceil(len(row[0])*size*.54/width)
        if part and (len(part)>=3 or cost+lines+gap/(1.26*size)>budget):
            yield part
            part=[];cost=0
        cost+=lines+(gap/(1.26*size) if part else 0)
        part.append(row)
    if part:yield part

def local_name(n):return n.tag.rsplit('}',1)[-1]
def linear(n):
    name=local_name(n)
    if name=='t':return n.text or ''
    if name in ('lastRenderedPageBreak','proofErr','bookmarkStart','bookmarkEnd'):return ''
    if name.endswith('Pr') or name in ('ctrlPr','rPr'):return ''
    vals=[linear(c) for c in n if not local_name(c).endswith('Pr')]
    if name=='sSub' and len(vals)==2:return vals[0]+'_'+vals[1]
    if name=='sSup' and len(vals)==2:return vals[0]+'^('+vals[1]+')'
    if name=='d':
        def char(tag,default):
            v=n.xpath('./*[local-name()="dPr"]/*[local-name()="'+tag+'"]/@*[local-name()="val"]')
            return v[0] if v else default
        return char('begChr','(')+char('sepChr','|').join(vals)+char('endChr',')')
    if name=='f' and len(vals)==2:return '('+vals[0]+')/('+vals[1]+')'
    if name=='rad' and len(vals)==2:return (vals[0] or '')+'√('+vals[1]+')'
    if name not in ('oMath','oMathPara','r','e','sub','sup','deg','num','den'):raise ValueError('Requires original OMML')
    return ''.join(vals)

def inline(p):
    from docx.text.run import Run
    from docx.text.hyperlink import Hyperlink
    if not p._p.xpath('./m:oMath') or not p.text.strip():return p.text
    out=[]
    try:
        for n in p._p:
            name=local_name(n)
            if name=='r':out.append(Run(n,p).text)
            elif name=='hyperlink':out.append(Hyperlink(n,p).text)
            elif name=='oMath':out.append(linear(n))
        return re.sub(r'(?<=\w)\s+(?=\()','', ''.join(out),count=1) if len(p._p.xpath('./m:oMath'))==2 and p.text.lstrip().startswith('=') else ''.join(out)
    except ValueError:return p.text

def supplemental_tables(doc,tables):
    from docx.table import Table
    def add(rows,origin):
        if rows and any(any(r) for r in rows):
            tables.append(dict(id='TABLE_%03d'%(len(tables)+1),section=origin,page=None,rows=rows,review_required=True,origin=origin))
    for n in doc.element.xpath('.//w:tbl[not(parent::w:body) and not(ancestor::w:del) and not(ancestor::*[local-name()="Fallback"])]'):
        t=Table(n,doc._body)
        rows=[[clean(c.text) for c in r.cells] for r in t.rows]
        if rows and len({len(r) for r in rows})==1:add(rows,'Embedded Word table')
    group=[]
    def flush():
        if len(group)>=3:add([['Symbol','Function','Definition']]+list(group),'Formula definitions')
        group.clear()
    for p in doc.paragraphs:
        n=p._p.xpath('./m:oMath')
        if len(n)==2 and p.text.lstrip().startswith('='):
            try:
                a,b=[clean(linear(i)).strip(', ').replace(' (','(') for i in n]
                meaning=clean(p.text.lstrip()[1:])
                if a and b and meaning and clean(inline(p)).replace(' ','').startswith((a+'='+b).replace(' ','')):
                    group.append([a,b,meaning]);continue
            except ValueError:pass
        flush()
    flush()

def grouped_art(doc,dest,figures,warnings):
    from docx import Document
    from copy import deepcopy
    import pymupdf as fitz
    from PIL import Image,ImageChops
    for j,p in enumerate(doc.paragraphs):
        if not p._p.xpath('.//*[local-name()="wgp"]'):continue
        try:
            with tempfile.TemporaryDirectory(dir=dest) as wd:
                tmp=Path(wd).resolve()
                isolated=Document()
                for attr in ('left_margin','right_margin','page_width','page_height','top_margin','bottom_margin'):
                    setattr(isolated.sections[0],attr,getattr(doc.sections[0],attr))
                for kind in ('styles','settings','theme','numbering','fontTable'):
                    for rel in doc.part.rels.values():
                        if not rel.reltype.endswith('/'+kind) or rel.is_external:continue
                        for destrel in isolated.part.rels.values():
                            if destrel.reltype==rel.reltype:
                                part=destrel.target_part
                                if hasattr(part,'_element'):part._element=deepcopy(rel.target_part._element)
                                else:part._blob=rel.target_part.blob
                anchor=isolated.add_paragraph()
                if p._p.pPr is not None:anchor._p.insert(0,deepcopy(p._p.pPr))
                # Use the original drawing and Word fallback only. No external links.
                for n in p._p.xpath('.//*[local-name()="AlternateContent"][.//*[local-name()="wgp"]]'):
                    if any(k.endswith(('}embed','}link','}id')) and 'relationships' in k for el in n.iter() for k in el.attrib):raise ValueError('linked group')
                    anchor.add_run()._r.append(deepcopy(n))
                isolated.save(tmp/'art.docx')
                subprocess.run(['libreoffice','-env:UserInstallation='+(tmp/'lo').as_uri(),'--headless','--convert-to','pdf','--outdir',str(tmp),str(tmp/'art.docx')],capture_output=True,timeout=120,check=True)
                with fitz.open(tmp/'art.pdf') as pdf:
                    if len(pdf)!=1:raise ValueError('drawing spans pages')
                    pix=pdf[0].get_pixmap(matrix=fitz.Matrix(4,4),alpha=False)
                im=Image.frombytes('RGB',(pix.width,pix.height),pix.samples)
                bbox=ImageChops.difference(im,Image.new('RGB',im.size,'white')).getbbox()
                if not bbox:raise ValueError('empty image')
                x,y,r,b=bbox
                path=dest/('word_group_%04d.png'%j)
                im.crop((max(x-16,0),max(y-16,0),min(r+16,im.width),min(b+16,im.height))).save(path)
                figures.append(dict(id='FIGURE_%03d'%(len(figures)+1),path=str(path),page=None,section='Word drawing',caption='Word drawing',review_required=True,source_sha256=hashlib.sha256(path.read_bytes()).hexdigest(),origin='word_group',paragraph=j))
        except Exception as exc:warnings.append('Word drawing needs review at paragraph %s (%s)'%(j+1,type(exc).__name__))

@functools.lru_cache(maxsize=60)
def face(name,bold):
    from PIL import ImageFont
    try:
        path=subprocess.check_output(['fc-match','-f','%{file}',name+(':style=Bold' if bold else '')],timeout=4,text=True)
        return ImageFont.truetype(path,100)
    except Exception:return None

def measure(text,name,bold):
    font=face(name,bold)
    return font.getlength(text)/100 if font else len(text)*.61

def arrange(prs,gap):
    from .presentation_customization import _bullet_pairs
    from pptx.enum.text import MSO_ANCHOR,MSO_AUTO_SIZE
    changed=[]
    for number,sl in enumerate(prs.slides,1):
        if number==1:continue
        for sh in sl.shapes:
            if sh.has_text_frame and sh.text.startswith('Source: ') and ' · ' in sh.text:
                items=list(dict.fromkeys(sh.text[8:].split(' · ')))
                runs=[r for p in sh.text_frame.paragraphs for r in p.runs]
                if len(runs)==1:runs[0].text='Source: '+' · '.join(items)
            if sh.has_table and len(sh.table.columns)==3 and [c.text for c in sh.table.rows[0].cells]==['Symbol','Function','Definition']:
                from pptx.enum.text import PP_ALIGN
                width=sh.width
                for c,f in zip(sh.table.columns,[.18,.20,.62]):c.width=int(width*f)
                for j,row in enumerate(sh.table.rows):
                    row.height=Inches(.66 if not j else .92)
                    for k,cell in enumerate(row.cells):
                        cell.margin_left=cell.margin_right=Inches(.12)
                        for para in cell.text_frame.paragraphs:
                            para.alignment=PP_ALIGN.LEFT
                            for r in para.runs:r.font.size=Pt(17 if not j else 16)
        bars=[s for s in sl.shapes if s.width>prs.slide_width*.5 and s.height<=Inches(.09) and Inches(.72)<s.top<Inches(1.5)]
        if not bars:continue
        y=min(s.top for s in bars)
        for s in sl.shapes:
            if not s.has_text_frame or not s.text.strip() or s.top>=y or s.width<prs.slide_width*.42:continue
            tf=s.text_frame
            runs=[r for p in tf.paragraphs for r in p.runs if r.text.strip()]
            if not runs:continue
            base=runs[0];name=base.font.name or 'Arial'
            size=base.font.size.pt if base.font.size else 28
            width=s.width/12700-8
            length=measure(clean(s.text),name,True)
            pt=min(size,int(width*.90/max(.1,length)))
            if pt<19 and size>=19:
                tf.word_wrap=True;pt=min(22,size,max(15,int(1.65*width/max(1,length))))
                s.top=Inches(.06)
            else:
                tf.word_wrap=False;s.top=Inches(.21)
            tf.auto_size=MSO_AUTO_SIZE.NONE
            tf.vertical_anchor=MSO_ANCHOR.MIDDLE
            tf.margin_top=tf.margin_bottom=tf.margin_left=tf.margin_right=0
            s.height=int(y-s.top-Inches(.11))
            for par in tf.paragraphs:
                par.space_after=par.space_before=Pt(0);par.line_spacing=1.0
                for r in par.runs:r.font.size=Pt(max(12,pt))
            changed.append(number)
        pairs=_bullet_pairs(sl)
        if not pairs:continue
        top=max(y+Inches(.23),pairs[0][1].top)
        bottom=min([prs.slide_height-Inches(.89)]+[s.top-Inches(.08) for s in sl.shapes if s.has_text_frame and s.text.startswith('Source:')])
        first=pairs[0][1].text_frame.paragraphs[0].runs[0]
        size=first.font.size.pt if first.font.size else 22
        font=first.font.name or 'Arial'
        fontface=face(font,False)
        for pt in range(round(size),13,-1):
            heights=[]
            for m,t in pairs:
                width=(t.width-t.text_frame.margin_left-t.text_frame.margin_right)/12700*.94
                lines=1;pos=0
                for w in t.text.split():
                    space=measure(' ',font,False)*pt
                    length=measure(w,font,False)*pt
                    if pos and pos+space+length>width:lines+=1;pos=0
                    pos+=length+(space if pos else 0)
                heights.append(int(Pt(lines*pt*1.22+2)))
            if sum(heights)+Inches(gap)*(len(heights)-1)<=bottom-top:break
        for (m,t),h in zip(pairs,heights):
            t.top=int(top);t.height=h
            m.top=int(top+Pt(pt*.57)-m.height/2)
            tf=t.text_frame;tf.margin_bottom=tf.margin_top=0
            tf.word_wrap=True;tf.vertical_anchor=MSO_ANCHOR.TOP;tf.auto_size=MSO_AUTO_SIZE.NONE
            for par in tf.paragraphs:
                par.space_after=par.space_before=Pt(0);par.line_spacing=1.0
                for r in par.runs:r.font.size=Pt(pt)
            top+=h+Inches(gap)
    return changed

def palette(prs):
    from .r9_visual_contrast import _fill,contrast
    for sl in list(prs.slides)[1:]:
        for s in sl.shapes:
            if s.width>=prs.slide_width*.95 and s.height>=prs.slide_height*.95 and _fill(s):
                bg=_fill(s);break
        else:continue
        fg=max(((17,35,58),(255,255,255)),key=lambda c:contrast(c,bg))
        return RGBColor(*bg),RGBColor(*fg)
    return RGBColor(255,255,255),RGBColor(17,35,58)
