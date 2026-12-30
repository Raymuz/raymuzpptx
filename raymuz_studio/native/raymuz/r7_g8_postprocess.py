"""Strict, non-generative presentation finishing + evidence checks.
Never substitutes a new presentation engine. Never invents research citations.
"""
from __future__ import annotations
import re, json, hashlib, tempfile, shutil
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE_TYPE

DENY=()  # Source text is not a blacklist; optional cover fields are removed locally.

def rgb(s):
 s=str(s).lstrip('#')
 if not re.fullmatch(r'[0-9a-fA-F]{6}',s): raise ValueError('INVALID_HEX_COLOR')
 return RGBColor.from_string(s.upper())

def slide_text(sl):
 return '\n'.join(sh.text for sh in sl.shapes if sh.has_text_frame)

def bibliography(source):
 """Extract authentic source records; never fabricate missing citation details."""
 from docx import Document
 d=Document(str(source)); active=False; annotated=False; out=[]
 from docx.text.paragraph import Paragraph
 fields=[' '.join(Paragraph(n,d._body).text.split()) for n in d.element.xpath('.//w:sdt[w:sdtPr/w:bibliography]//w:p')]
 if any(fields):return [s for s in fields if s]
 for p in d.paragraphs:
  t=' '.join(p.text.split())
  if not t:continue
  if re.search(r'^(references|bibliography|works cited|reference list)$',t,re.I):
   active=True;annotated=False;continue
  if re.search(r'^appendix [a-z].*(annotated bibliography|references)',t,re.I):
   active=True;annotated=True;continue
  if active and re.match(r'^appendix [a-z]',t,re.I):break
  if active and 'heading' in p.style.name.lower() and not re.search(r'references|bibliography',t,re.I):break
  if not active:continue
  if annotated:
   if re.search(r'\(\d{4}[a-z]?\)',t[:140]) and len(t)>45 and re.search(r'^[A-Z][a-zA-Z\-]+[,\s]',t):out.append(t)
  elif len(t)>25:out.append(t)
 return out

def apply_theme(presentation,cover_background,cover_foreground,body_background,body_foreground,closing_background,closing_foreground):
 from pptx.util import Inches
 def dark(c):
  rr=int(c[1:3],16);gg=int(c[3:5],16);bb=int(c[5:7],16)
  return (.2126*rr+.7152*gg+.0722*bb)<130
 colors=[(cover_background,cover_foreground)]+[(body_background,body_foreground)]*(len(presentation.slides)-1)
 for i,slide in enumerate(presentation.slides):
  bg,fg=colors[i]
  from .r7_g8_planner import title as get_title
  if get_title(slide).strip().lower()=='thank you':bg,fg=closing_background,closing_foreground
  slide.background.fill.solid();slide.background.fill.fore_color.rgb=rgb(bg)
  # Existing Raymuz templates use large filled shapes over the slide background.
  # Updating Presentation.background alone cannot change their visible color.
  for shape in slide.shapes:
   if getattr(shape,'shape_type',None) and not shape.has_table and (not shape.has_text_frame or not shape.text.strip()):
    if shape.width >= presentation.slide_width*.58 and shape.height >= presentation.slide_height*.78:
     try:
      shape.fill.solid();shape.fill.fore_color.rgb=rgb(bg)
      shape.line.fill.background()
     except Exception:pass
  for sh in slide.shapes:
   if sh.has_text_frame:
    for p in sh.text_frame.paragraphs:
     for run in p.runs:run.font.color.rgb=rgb(fg)
   if sh.has_table:
    tab=sh.table
    for row_idx in range(len(tab.rows)):
     # Keep editable grid, compact padding and high-contrast table cells.
     for col_idx in range(len(tab.columns)):
      cell=tab.cell(row_idx,col_idx)
      fill=('#294C76' if row_idx==0 else '#1A3048' if row_idx%2 else '#223C58') if dark(bg) else (
           '#4C7FBC' if row_idx==0 else '#E9F0F8' if row_idx%2 else '#F6F9FC')
      cell.fill.solid();cell.fill.fore_color.rgb=rgb(fill)
      cell.margin_left=Inches(.08);cell.margin_right=Inches(.08)
      cell.margin_top=Inches(.04);cell.margin_bottom=Inches(.04)
      for para in cell.text_frame.paragraphs:
       for run in para.runs:
        run.font.color.rgb=rgb('#FFFFFF' if dark(bg) or row_idx==0 else '#172B43')

def format_reference_source_only(record,style,index):
 """Rearrange only fields already explicit in the uploaded manuscript.
 This is best-effort for unstructured sources, not a full CSL/APA certification.
 """
 record=' '.join(record.split())
 m=re.match(r'^(.*?)\s*\((\d{4}[a-z]?)\)\.\s*(.+)$',record)
 if not m:return record if style!='IEEE' else f'[{index}] {record}'
 author,year,rest=m.groups()
 if style=='APA 7th':return record
 if style=='IEEE':return f'[{index}] {author}, {rest} ({year}).'
 if style=='Harvard':return f'{author} ({year}) {rest}'
 if style=='MLA 9th':return f'{author}. {rest} ({year}).'
 if style=='Chicago':return f'{author}. {rest} ({year}).'
 if style=='Vancouver':return f'{index}. {author}. {rest} {year}.'
 if style=='AMA':return f'{index}. {author}. {rest} {year}.'
 raise ValueError('UNSUPPORTED_CITATION_STYLE:'+style)

def ensure_closing(pres,source,include_references,include_qa,include_thanks,body_bg,body_fg,close_bg,close_fg,citation_style='IEEE',budget=None):
 """Insert closing sections only when absent, retain all existing slides; no filler."""
 existing_titles=[x.strip().lower() for x in (next((sh.text.strip() for sh in s.shapes if sh.has_text_frame and sh.text.strip()),'') for s in pres.slides)]
 def new_simple(title,lines,bg,fg):
  s=pres.slides.add_slide(pres.slide_layouts[6]);s.background.fill.solid();s.background.fill.fore_color.rgb=rgb(bg)
  tx=s.shapes.add_textbox(Inches(.6),Inches(.4),pres.slide_width-Inches(1.2), Inches(.6))
  tx.text=title
  for par in tx.text_frame.paragraphs:
   for run in par.runs:run.font.size=Pt(26);run.font.bold=True;run.font.color.rgb=rgb(fg)
  if lines:
   bx=s.shapes.add_textbox(Inches(.75),Inches(1.25),pres.slide_width-Inches(1.5),pres.slide_height-Inches(1.75));tf=bx.text_frame
   tf.word_wrap=True
   for j,line in enumerate(lines):
    par=tf.paragraphs[0] if j==0 else tf.add_paragraph();par.text=line;par.space_after=Pt(10 if budget else 18)
    for run in par.runs:run.font.size=Pt(14 if budget else 17);run.font.color.rgb=rgb(fg)
  s.notes_slide.notes_text_frame.text=('Sources reproduced from uploaded manuscript.' if title=='References' else title+'.')
  return s
 refs=bibliography(source) if include_references else []
 from docx import Document
 field_refs=bool(refs and Document(str(source)).element.xpath('.//w:sdt/w:sdtPr/w:bibliography'))
 if include_references and not any(t.startswith('references') or t.startswith('bibliography') for t in existing_titles):
  # A source without references is a review advisory, not invented bibliography.
  # Safely preserve all citations; split on complete records, no reformat claims.
  chunk=[]
  for idx,ent in enumerate(refs,1):
   if len(chunk)==(4 if budget and max(map(len,refs))<=320 else 2):
    new_simple('References',chunk,body_bg,body_fg);chunk=[]
   chunk.append(ent if field_refs else format_reference_source_only(ent,citation_style,idx))
  if chunk:new_simple('References',chunk,body_bg,body_fg)
 if include_qa and not any(re.search(r'\bq\s*&\s*a\b|questions and answers',slide_text(s),re.I) for s in pres.slides):
  new_simple('Q&A',['Questions and discussion'],body_bg,body_fg)
 if include_thanks and not any('thank you' in slide_text(s).lower() for s in pres.slides):
  new_simple('Thank You',['Questions and follow-up'],close_bg,close_fg)
 return refs

def finish(source,pptx,target=None,exact=False,theme=None,include_references=True,include_qa=True,include_thanks=True,citation_style='IEEE',cover_photo_provided=False,budget=None):
 source=Path(source);pptx=Path(pptx)
 if not source.is_file() or not pptx.is_file():raise RuntimeError('MISSING_SOURCE_OR_PPTX')
 pres=Presentation(pptx)
 before=len(pres.slides)
 if theme is None:
  # Read existing background colors; keep native theme unchanged when custom is off.
  def current_bg(slide,fallback):
   try:return '#'+str(slide.background.fill.fore_color.rgb)
   except Exception:return fallback
  from .r7_g8_planner import style_from_native
  style=style_from_native(pres)
  theme=dict(cover_background=current_bg(pres.slides[0],'#14253C'),cover_foreground='#FFFFFF',
             body_background=style['bg'],body_foreground=style['fg'],
             closing_background=current_bg(pres.slides[0],'#14253C'),closing_foreground='#FFFFFF')
  preserve_native_theme=True
 else:preserve_native_theme=False
 from .r7_g8_tables import integrate
 table_receipt=integrate(pres,source,theme['body_background'],theme['body_foreground'])
 surplus_names=set(table_receipt['surplus_partnames'])
 refs=ensure_closing(pres,source,include_references,include_qa,include_thanks,theme['body_background'],theme['body_foreground'],theme['closing_background'],theme['closing_foreground'],citation_style,budget)
 # Replace clearly misclassified sections and recover authoritative cover metadata.
 # Source-only additional slides are created only from distinct complete sentences.
 from .r7_g8_planner import repair_cover,reject_wrong_sections,fill_exact
 cover=repair_cover(pres,source,cover_photo_provided)
 # Remove only labels generated by the template, never a manuscript passage.
 if pres.slides:
  first=pres.slides[0]
  for box in list(first.shapes):
   if box.has_text_frame and box.text.strip().casefold() in ('institution not specified','presenter not specified'):
    box._element.getparent().remove(box._element)
  if not cover.get('author'):
   for box in list(first.shapes):
    if box.has_text_frame and box.text.strip().casefold()=='presenter':
     # Keep label when explicit user author is actually present in the cover.
     if not any(x.has_text_frame and x.text.strip() and x.top>box.top and x.text.strip().casefold() not in ('presenter','presenter not specified') and not x.text.strip().isdigit() for x in first.shapes):
      box._element.getparent().remove(box._element)
 rejected=reject_wrong_sections(pres,source)
 growth={}
 if exact and target and int(target)+len(surplus_names)>len(pres.slides):
  growth=fill_exact(pres,source,int(target)+len(surplus_names))
 # Remove obsolete native table-audit duplicates only AFTER all slides have been added.
 # This avoids PowerPoint slide part-name reuse and duplicate ZIP entries.
 for i in range(len(pres.slides)-1,-1,-1):
  if str(pres.slides[i].part.partname) in surplus_names:
   item=pres.slides._sldIdLst[i];pres.slides._sldIdLst.remove(item);pres.part.drop_rel(item.rId)
 if exact and int(target or 0)!=len(pres.slides):
  raise RuntimeError(f'EXACT_SLIDE_COUNT_HOLD__REQUESTED_{target}__SOURCE_SUPPORTED_{len(pres.slides)}')
 if not preserve_native_theme: apply_theme(pres,**theme)
 from .r9_visual_contrast import fix_presentation as _r9_correct_contrast
 r9_contrast_receipt=_r9_correct_contrast(pres)
 texts=[slide_text(s).lower() for s in pres.slides]
 for bad in DENY:
  if any(bad in x for x in texts):raise RuntimeError('UNPROFESSIONAL_SOURCE_CONTENT_HOLD:'+bad)
 if include_qa and not any('q&a' in x or 'questions and answers' in x for x in texts):raise RuntimeError('Q_AND_A_MISSING')
 if include_thanks and not any('thank you' in x for x in texts):raise RuntimeError('THANK_YOU_MISSING')
 if include_references and refs and not any('references' in x or 'bibliography' in x for x in texts):raise RuntimeError('REFERENCES_MISSING')
 with tempfile.TemporaryDirectory() as tmp:
  dest=Path(tmp)/'candidate.pptx';pres.save(dest)
  check=Presentation(dest)
  if len(check.slides)!=len(pres.slides):raise RuntimeError('PPTX_COUNT_CHANGED')
  shutil.copyfile(dest,pptx)
 return {'r9_contrast_receipt':r9_contrast_receipt,'slide_count_before':before,'slide_count_after':len(pres.slides),'source_reference_entries':len(refs),'cover_metadata':cover,'rejected_misclassified_slides':rejected,'source_growth':growth,'table_rebuild':table_receipt,'citation_style_requested':citation_style,
         'exact':exact,'target':target,'sha256':hashlib.sha256(pptx.read_bytes()).hexdigest(),
         'note_slides':sum(s.has_notes_slide and bool(s.notes_slide.notes_text_frame.text.strip()) for s in pres.slides)}

def finalize_native(source,output_path,output,target=None,exact=False,custom_colors=False,
  cover_background='#14253C',cover_foreground='#FFFFFF',body_background='#FFFFFF',body_foreground='#14253C',
  closing_background='#14253C',closing_foreground='#FFFFFF',citation_style='IEEE',cover_photo_provided=False,include_references=True,budget=None):
 """Called inside existing Studio generate callback BEFORE preview/ZIP packaging."""
 from .r7_native_upgrade import _locate_output_pptx,_locate_output_pdf,_synchronize_pdf
 pptx=_locate_output_pptx(output_path,output)
 if not pptx:raise RuntimeError('G8_CANNOT_RESOLVE_EXISTING_POWERPOINT')
 pdf=_locate_output_pdf(output_path,output)
 if not pdf:raise RuntimeError('G8_CANNOT_RESOLVE_EXISTING_PDF')
 theme=dict(cover_background=cover_background,cover_foreground=cover_foreground,
            body_background=body_background,body_foreground=body_foreground,
            closing_background=closing_background,closing_foreground=closing_foreground) if custom_colors else None
 # Atomic local source copy. Do NOT touch actual artifacts until candidate validation passes.
 with tempfile.TemporaryDirectory(prefix='raymuz_g8_') as folder:
  candidate=Path(folder)/'candidate.pptx';shutil.copy2(pptx,candidate)
  receipt=finish(source,candidate,target,exact,theme,include_references,True,not budget or budget['closing']>1,citation_style,cover_photo_provided,budget)
  # Existing PDF compiler is used unchanged to keep PowerPoint/PDF consistent.
  shutil.copy2(candidate,pptx)
  sync=_synchronize_pdf(Path(pptx),Path(pdf),receipt)
  receipt.update(sync)
  ledger=Path(pptx).with_suffix('.g8_quality.json');ledger.write_text(json.dumps(receipt,indent=2))
 return receipt
