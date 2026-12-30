"""Manuscript-grounded, deterministic deck reconciliation.
Preserves existing render/export pipeline; fills exact-count plan only with unused
complete source sentences. No invented findings, evidence, or author affiliations.
"""
from __future__ import annotations
import re,copy
from pathlib import Path
from docx import Document
from pptx.util import Inches,Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

BLOCKED=('assignment','fulfillment of','appendix','annotated bibliography','references','table ',
         'original manuscript','source address','doi:')

def canon(x):return ' '.join(str(x or '').lower().split())

def sections(source):
 d=Document(str(source)); out=[];section=None
 for p in d.paragraphs:
  t=' '.join(p.text.split())
  if not t:continue
  if 'heading' in p.style.name.lower() and not re.search('appendix|references|bibliography',t,re.I):
   section={'heading':t,'paragraphs':[]};out.append(section);continue
  if re.search(r'appendix [abc]|annotated bibliography|^references$',t,re.I) and (len(t)<120):
   section=None;continue
  if section is not None and len(t)>90 and not t.lower().startswith(('table ','note.','figure ')):
   section['paragraphs'].append(t)
 return [x for x in out if x['paragraphs']]

def sentences(p):
 # Source-only segmentation; never alter the substance or concatenate unrelated claims.
 p=' '.join(p.split())
 raw=re.split(r'(?<=[.!?])\s+(?=[A-Z\"(])',p)
 good=[]
 for s in raw:
  s=s.strip()
  if len(s)<65 or len(s)>380 or s.count('(')!=s.count(')'):continue
  if not s[0].isupper() and not s[0].isdigit():continue
  if not re.search(r'[.!?][\)\"]?$',s):continue
  if any(s.casefold().startswith(x) for x in ('source:','table ','note.','figure ')):continue
  good.append(s)
 return good

def collect(source):
 out=[]
 for sec in sections(source):
  for p in sec['paragraphs']:
   for s in sentences(p):out.append({'section':sec['heading'],'text':s,'source_paragraph':p[:140]})
 return out

def title(slide):
 for sh in slide.shapes:
  if sh.has_text_frame and sh.text.strip():return sh.text.strip()
 return ''

def slide_text(slide):
 return '\n'.join(sh.text for sh in slide.shapes if sh.has_text_frame)

def drop_slide(prs,idx):
 ids=prs.slides._sldIdLst
 item=ids[idx]
 rel=item.rId
 ids.remove(item)
 prs.part.drop_rel(rel)

def reorder(prs,slide_obj,index):
 ids=prs.slides._sldIdLst
 # Move generated slide by its relationship ID rather than copying embedded media.
 rel=slide_obj.part.partname
 found=None
 for child in ids:
  if prs.part.related_part(child.rId).partname==rel:found=child;break
 if found is None:raise RuntimeError('G8_CANNOT_REORDER_SLIDE')
 ids.remove(found);ids.insert(index,found)

def metadata(doc):
 d=Document(str(doc)); head=[' '.join(p.text.split()) for p in d.paragraphs[:35] if p.text.strip()]
 author='';institution='';name=''
 for i,t in enumerate(head):
  if t.lower()=='by' and i+1<len(head):author=head[i+1]
  if t.lower().startswith('submitted to '):institution=t[len('submitted to '):].strip()
 name=head[0] if head else ''
 return {'author':author,'institution':institution,'title':name}

def repair_cover(prs,source,cover_photo_provided=False):
 meta=metadata(source)
 if not prs.slides:return meta
 slide=prs.slides[0]
 removed_photos=0
 if not cover_photo_provided:
  # Never inherit a large sample photograph as a purported presenter photo.
  # Preserve small organization logos and icons.
  from pptx.enum.shapes import MSO_SHAPE_TYPE
  for sh in list(slide.shapes):
   if sh.shape_type==MSO_SHAPE_TYPE.PICTURE and sh.width/914400>2 and sh.height/914400>2:
    element=sh._element;element.getparent().remove(element);removed_photos+=1
 if removed_photos:
  for sh in list(slide.shapes):
   if sh.shape_type==MSO_SHAPE_TYPE.AUTO_SHAPE and (sh.width<Inches(.16) or sh.height<Inches(.09)):
    element=sh._element;element.getparent().remove(element)
 for sh in slide.shapes:
  if not sh.has_text_frame:continue
  txt=sh.text.strip();replacement=None
  if txt=='Institution not specified' and meta['institution']:replacement=meta['institution']
  elif txt=='Presenter not specified' and meta['author']:replacement=meta['author']
  elif txt=='Research presentation' and meta['title']:replacement=meta['title']
  if replacement:
   tf=sh.text_frame
   wrote=False
   for p in tf.paragraphs:
    for r in p.runs:
     if not wrote:
      r.text=replacement;wrote=True
     else:r.text=''
   if not wrote:tf.text=replacement
   tf.word_wrap=True
   if removed_photos:
    sh.left=Inches(1.05)
    sh.width=prs.slide_width-Inches(2.1)
    if txt=='Research presentation':sh.top=Inches(1.65)
    elif txt=='Institution not specified':sh.top=Inches(.68)
    elif txt=='Presenter not specified':sh.top=Inches(5.75)
   sh.height=max(sh.height, Inches(1.55) if txt=='Research presentation' else sh.height)
   for par in tf.paragraphs:
    for run in par.runs:
     run.font.size=Pt(23 if txt=='Research presentation' else 15 if txt=='Presenter not specified' else 13)
     run.font.color.rgb=RGBColor(255,255,255)
     run.font.bold=txt=='Research presentation'
 if removed_photos:
  for sh in slide.shapes:
   if not sh.has_text_frame:continue
   if sh.text.strip()=='Doctoral Dissertation':sh.left=Inches(1.05);sh.top=Inches(4.70);sh.width=prs.slide_width-Inches(2.1)
   elif sh.text.strip()=='PRESENTER':sh.left=Inches(1.05);sh.top=Inches(5.45);sh.width=prs.slide_width-Inches(2.1)
 meta['removed_default_cover_photos']=removed_photos
 return meta

def reject_wrong_sections(prs,source):
 """Correct mislabelled slides IN PLACE; never delete slides (preserves relationships)."""
 allsec=sections(source)
 available=' '.join(canon(x['heading']) for x in allsec)
 targets=[x for x in allsec if any(q in canon(x['heading']) for q in ('research method','population','data collection','data analysis','reliability','purpose'))]
 corrected=[];seen=set()
 for i,sl in enumerate(prs.slides):
  if i==0:continue
  t=canon(title(sl));body=canon(slide_text(sl))
  wrong=(t=='results' and 'results' not in available and 'findings' not in available) or \
        (t=='discussion' and 'discussion' not in available) or \
        (t=='original contribution' and ('jomina' in body or 'shukla' in body or 'azadi' in body))
  if not wrong:continue
  target=next((x for x in targets if x['heading'] not in seen and sum(len(sentences(p)) for p in x['paragraphs'])>=2),None)
  if not target:raise RuntimeError('SOURCE_SECTION_FOR_MISLABELED_SLIDE_MISSING')
  seen.add(target['heading']);points=[s for p in target['paragraphs'] for s in sentences(p)][:4]
  if len(points)<2:raise RuntimeError('INSUFFICIENT_EVIDENCE_FOR_REPAIRED_SLIDE')
  shapes=[sh for sh in sl.shapes if sh.has_text_frame and sh.text.strip()]
  if len(shapes)<3:raise RuntimeError('CANNOT_REWRITE_MISLABELED_SLIDE_SAFELY')
  shapes[0].text=target['heading']
  # Replace native bullet textboxes in position, retaining native formatting when possible.
  count=0
  for sh in shapes[1:]:
   txt=sh.text.strip()
   if txt.isdigit() or txt.lower().startswith('source:') or txt.startswith('Source:'):continue
   if count<len(points):
    # Preserve first existing run formatting rather than defaulting to white/black.
    par=sh.text_frame.paragraphs[0]
    if par.runs:
     par.runs[0].text=points[count]
     for r in par.runs[1:]:r.text=''
     for pp in sh.text_frame.paragraphs[1:]:
      for rr in pp.runs:rr.text=''
    else:sh.text=points[count]
    count+=1
   else:
    for pp in sh.text_frame.paragraphs:
     for rr in pp.runs:rr.text=''
  if count<2:raise RuntimeError('MISLABELED_SLIDE_NO_BULLET_SHAPES')
  sl.notes_slide.notes_text_frame.text=(
   'The manuscript section '+target['heading']+' establishes the following points. '
   +' '.join('It explains that '+p for p in points[:count]))
  corrected.append({'slide':i+1,'old_title':t,'new_title':target['heading'],'evidence_points':count})
 return corrected

def style_from_native(prs):
 # Existing content slide is the visual authority; never use the cover as a content theme.
 sample=prs.slides[1] if len(prs.slides)>1 else prs.slides[0]
 try:bg='#'+str(sample.background.fill.fore_color.rgb)
 except Exception:bg='#FFFFFF'
 fg='#173B63';accent='#467EBC';body_size=19;space_after=9
 for sh in sample.shapes:
  if not sh.has_text_frame:continue
  for par in sh.text_frame.paragraphs:
   if par.space_after is not None:space_after=max(0,min(22,par.space_after.pt))
   for run in par.runs:
    if run.font.size and 12<=run.font.size.pt<=38:body_size=int(run.font.size.pt)
    try:
     if run.font.color and run.font.color.rgb:fg='#'+str(run.font.color.rgb)
    except Exception:pass
    if body_size>=15:break
 return {'bg':bg,'fg':fg,'accent':accent,'size':max(17,min(27,body_size)), 'space':space_after}

def make_slide(prs,section,bullets,style):
 sl=prs.slides.add_slide(prs.slide_layouts[6]);sl.background.fill.solid();sl.background.fill.fore_color.rgb=RGBColor.from_string(style['bg'].lstrip('#'))
 w=prs.slide_width/914400;h=prs.slide_height/914400
 header=sl.shapes.add_textbox(Inches(.55),Inches(.33),Inches(w-1.1),Inches(.75))
 header.text_frame.text=section
 for p in header.text_frame.paragraphs:
  for r in p.runs:r.font.size=Pt(25);r.font.bold=True;r.font.color.rgb=RGBColor.from_string(style['fg'].lstrip('#'))
 # thin accent line styled from native theme
 from pptx.enum.shapes import MSO_SHAPE
 line=sl.shapes.add_shape(MSO_SHAPE.RECTANGLE,Inches(.55),Inches(1.10),Inches(w-1.1),Inches(.025))
 line.fill.solid();line.fill.fore_color.rgb=RGBColor.from_string(style['accent'].lstrip('#'));line.line.fill.background()
 box=sl.shapes.add_textbox(Inches(.72),Inches(1.45),Inches(w-1.44),Inches(h-2))
 tf=box.text_frame;tf.word_wrap=True
 for j,s in enumerate(bullets):
  par=tf.paragraphs[0] if j==0 else tf.add_paragraph();par.text='•  '+s
  par.space_after=Pt(style['space']);par.level=0
  for run in par.runs:run.font.size=Pt(style['size']);run.font.color.rgb=RGBColor.from_string(style['fg'].lstrip('#'))
 sl.notes_slide.notes_text_frame.text=(
  'This slide presents evidence from the manuscript section '+section+'. '
  +' '.join('The manuscript states: '+s for s in bullets))
 return sl

def fill_exact(prs,source,target,existing_sections_end=None):
 """Only expand with nonduplicated complete source evidence; never insert dummy slides."""
 need=target-len(prs.slides)
 if need<=0:return {'new_substantive_slides':0,'eligible_evidence':0}
 used=canon(' '.join(slide_text(s) for s in prs.slides))
 pool=[];seen=set()
 for entry in collect(source):
  x=canon(entry['text'])
  if x in used or x in seen:continue
  seen.add(x);pool.append(entry)
 # Round-robin among legitimate manuscript sections to avoid nine consecutive
 # introduction slides and ensure substantive breadth (without invented claims).
 grouped={}
 for e in pool:grouped.setdefault(e['section'],[]).append(e)
 section_names=list(grouped)
 pairs=[]
 while len(pairs)<need:
  advanced=False
  for name in section_names:
   if len(grouped[name])>=2:
    pairs.append([grouped[name].pop(0),grouped[name].pop(0)]);advanced=True
    if len(pairs)==need:break
  if not advanced:break
 if len(pairs)!=need:raise RuntimeError('INSUFFICIENT_SECTION_BALANCED_SOURCE_EVIDENCE')
 style=style_from_native(prs);generated=[]
 titles_seen={canon(title(s)) for s in prs.slides}
 for pair in pairs:
  group=pair[0]['section'];heading=group+' — supporting evidence' if canon(group) in titles_seen else group
  titles_seen.add(canon(heading))
  sl=make_slide(prs,heading,[x['text'] for x in pair],style);generated.append(sl)
 # Place real content before Conclusion, then retain appended source tables and closing sections.
 titles=[canon(title(s)) for s in prs.slides]
 destination=next((i for i,t in enumerate(titles) if t=='conclusion'),None)
 if destination is None:
  destination=next((i for i,t in enumerate(titles) if t.startswith('source table') or t.startswith('original manuscript') or t.startswith('references') or t=='q&a' or t.startswith('thank you')),len(prs.slides)-len(generated))
 for j,sl in enumerate(generated):reorder(prs,sl,destination+j)
 return {'new_substantive_slides':need,'eligible_evidence':len(pool), 'sources':[{'section':pair[0]['section'],'text':[x['text'] for x in pair]} for pair in pairs]}
