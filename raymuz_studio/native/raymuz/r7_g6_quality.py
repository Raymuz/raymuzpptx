"""R7 G6: source-backed notes coverage and editable, reversible DOCX tables.
No synthetic research facts, no image/equation substitution. Runs only after the
existing generator has produced a PPTX. Receipts are deliberately non-certifying.
"""
from __future__ import annotations
import hashlib, json, re, math, tempfile, os
from pathlib import Path

def sha(path):return hashlib.sha256(Path(path).read_bytes()).hexdigest()
def norm(s):return ' '.join(str(s or '').split()).strip()
def words(s):return re.findall(r"\b[a-zA-Z][\w'-]*\b",norm(s).lower())
STOP={'the','and','this','that','which','with','from','for','into','their','what','where','when','than','then','were','have','been','are','was','has','can','will','would','could','should','more','these','those','using','use','our','its','about','only'}
def overlap(a,b):
 a=set(words(a))-STOP;b=set(words(b))-STOP
 return len(a&b)/max(1,len(a))

def split_text(s,max_chars=310):
 """Word-boundary split; reconstructs exactly via joining with spaces after normalized source."""
 s=norm(s)
 if not s:return ['']
 out=[]; current=[]
 for w in s.split():
  if current and len(' '.join(current+[w]))>max_chars:
   out.append(' '.join(current));current=[]
  current.append(w)
 if current:out.append(' '.join(current))
 return out

def evidence_paragraphs(doc):
 from docx import Document
 d=Document(str(doc)); result=[];section=''
 for i,p in enumerate(d.paragraphs):
  s=norm(p.text);style=str(p.style.name if p.style else '')
  if not s:continue
  if style.lower().startswith('heading'):section=s;continue
  if len(s)<45 or i<18:continue
  if re.match(r'^(references|bibliography|doi:|https?://)',s,re.I):continue
  result.append({'id':f'paragraph_{i}','section':section,'text':s})
 return d,result

def _points(slide):
 title=norm(slide.shapes.title.text) if slide.shapes.title else ''
 ret=[]
 for s in slide.shapes:
  if not getattr(s,'has_text_frame',False):continue
  if s==slide.shapes.title:continue
  for p in s.text_frame.paragraphs:
   v=norm(p.text).lstrip('•-– ')
   if (len(v)>=26 and v!=title and not v.lower().startswith(('source:','raymuz','table '))
       and not re.fullmatch(r'\d+',v)):
    ret.append(v)
 return list(dict.fromkeys(ret))

def _note(slide):
 return norm(slide.notes_slide.notes_text_frame.text) if slide.has_notes_slide else ''

def _speaker_note(docpass,slide,idx,slide_title):
 """Enrich only short notes. Every inserted sentence is literally from source."""
 points=_points(slide); note=_note(slide)
 reports=[]; add=[]; held=[]
 for bullet in points:
  ranked=sorted(((overlap(bullet,p['text']),p) for p in docpass),key=lambda x:x[0],reverse=True)
  if not ranked or ranked[0][0]<.45:
   held.append(bullet);continue
  sc,p=ranked[0]
  # Source paragraph may be long; use a complete nearby sentence, not invented prose.
  sentences=[norm(x) for x in re.split(r'(?<=[.!?])\s+(?=[A-Z0-9(])',p['text'])]
  supported=[s for s in sentences if len(s)>=45 and overlap(bullet,s)>=.35]
  if not supported:
   supported=[s for s in sentences if len(s)>=45][:1]
  choice=supported[0] if supported else ''
  reports.append({'bullet':bullet,'source_id':p['id'],'overlap':round(sc,3),
                  'supporting_passage':choice,'inserted':False})
  if choice and choice.casefold() not in note.casefold() and choice not in add:
   add.append(choice)
 # Keep well-developed notes. Do not pad title, reference, or closing slides.
 substantive=idx>1 and not re.search(r'(?i)^(references?|bibliography|thank you|questions|q\s*&\s*a|appendix)',slide_title)
 changed=False
 if substantive and points and len(note.split())<170 and add:
  # Paragraphs are source excerpts. We do not claim this is an AI-authored presentation speech.
  supplement='\n\n'.join(add)
  slide.notes_slide.notes_text_frame.text=(note+'\n\n'+supplement).strip()
  changed=True
  for item in reports:item['inserted']=item['supporting_passage'] in supplement
 return {'slide':idx,'title':slide_title,'bullets':len(points),'support':reports,'held_bullets':held,
         'note_words_before':len(note.split()),'note_words_after':len(_note(slide).split()),
         'note_changed':changed}

def _add_table_slide(deck,table_rows,table_index,part,total_parts,original_row_ids):
 from pptx.util import Inches,Pt
 from pptx.dml.color import RGBColor
 from pptx.enum.text import PP_ALIGN
 from pptx.enum.shapes import MSO_SHAPE
 layout=deck.slide_layouts[6];slide=deck.slides.add_slide(layout)
 W=deck.slide_width/914400;H=deck.slide_height/914400
 # Slightly adaptive spacing; preserve actual source cell values, no editorial rewrites.
 margin=.48;usable=W-2*margin;title=slide.shapes.add_textbox(Inches(margin), Inches(.21), Inches(usable), Inches(.60))
 tf=title.text_frame;tf.text=f'Source Table {table_index}' + (f' — continuation {part}/{total_parts}' if total_parts>1 else '')
 for para in tf.paragraphs:
  for run in para.runs:run.font.size=Pt(21);run.font.bold=True;run.font.color.rgb=RGBColor(20,45,72)
 n=len(table_rows);top=1.02;bottom=.66;avail=max(1.5,H-top-bottom)
 obj=slide.shapes.add_table(n,2,Inches(margin),Inches(top),Inches(usable),Inches(avail)).table
 obj.columns[0].width=Inches(usable*.32);obj.columns[1].width=Inches(usable*.68)
 for r,(left,right) in enumerate(table_rows):
  for c,value in enumerate((left,right)):
   cell=obj.cell(r,c);cell.text=value
   cell.margin_left=Inches(.08);cell.margin_right=Inches(.06)
   cell.margin_top=Inches(.04);cell.margin_bottom=Inches(.04)
   for para in cell.text_frame.paragraphs:
    for run in para.runs:
     run.font.size=Pt(9 if n>6 else 11)
     run.font.bold=(r==0 and part==1)
     run.font.color.rgb=RGBColor(25,41,61)
  obj.rows[r].height=Inches(avail/n)
 footer=slide.shapes.add_textbox(Inches(margin), Inches(H-.45), Inches(usable), Inches(.30))
 footer.text_frame.text=f'Original uploaded manuscript · Table {table_index} · Rows {", ".join(map(str,original_row_ids))}'
 for para in footer.text_frame.paragraphs:
  for run in para.runs:run.font.size=Pt(9)
 slide.notes_slide.notes_text_frame.text=(f'This slide reproduces original source table {table_index}, '
  f'part {part} of {total_parts}, from the uploaded manuscript. '
  f'The content is an editable table. Confirm its interpretation against the source document.')
 return slide

def _table_segments(table,index):
 """Source-cell text remains verbatim after whitespace normalization; split long cells only at boundaries."""
 from docx.table import _Cell
 pieces=[]
 for rid,row in enumerate(table.rows,1):
  vals=[norm(c.text) for c in row.cells[:2]]
  if len(vals)<2:vals+=['']*(2-len(vals))
  a,b=split_text(vals[0],110),split_text(vals[1],280)
  for j in range(max(len(a),len(b))):pieces.append((a[j] if j<len(a) else '',b[j] if j<len(b) else '',rid,j))
 # Keep long passages as editable chunks, bounded vertical size.
 groups=[];chunk=[]
 for x in pieces:
  if len(chunk)>=5:
   groups.append(chunk);chunk=[]
  chunk.append(x)
 if chunk:groups.append(chunk)
 return groups,pieces

def apply(source_docx,pptx,ledger_path=None,include_tables=True):
 """Write updated PPTX atomically; verify original DOCX unchanged and table cell reconstruction."""
 from pptx import Presentation
 source_docx=Path(source_docx);pptx=Path(pptx)
 before_src=sha(source_docx);before_pptx=sha(pptx)
 d,paras=evidence_paragraphs(source_docx);deck=Presentation(pptx)
 original_count=len(deck.slides);notes=[]
 for i,s in enumerate(deck.slides,1):
  title=norm(s.shapes.title.text) if s.shapes.title else ''
  notes.append(_speaker_note(paras,s,i,title))
 table_records=[];added=0
 if include_tables:
  # Detect prior G6 evidence appendices: do not duplicate them.
  has_appended=any('Source Table 1' in (s.shapes.title.text if s.shapes.title else '') for s in deck.slides)
  if not has_appended:
   for index,table in enumerate(d.tables,1):
    groups,pieces=_table_segments(table,index)
    # Reconstruction is exact for normalized cell strings across split pieces.
    for rid,row in enumerate(table.rows,1):
     original=[norm(c.text) for c in row.cells[:2]]
     copies=[(a,b) for a,b,r,j in pieces if r==rid]
     assert norm(' '.join(x[0] for x in copies))==original[0]
     assert norm(' '.join(x[1] for x in copies))==original[1]
    for k,group in enumerate(groups,1):
     _add_table_slide(deck,[(a,b) for a,b,_,_ in group],index,k,len(groups),sorted(set(r for _,_,r,_ in group)))
     added+=1
    table_records.append({'table_index':index,'rows':len(table.rows),'columns':len(table.columns),
                          'editable_segments':len(groups),'cell_text_roundtrip':True})
 # OMML objects are tracked, but MUST NOT be called rendered/verified.
 omml=len(d.element.xpath('.//m:oMath'))
 with tempfile.TemporaryDirectory(prefix='raymuz_g6_') as td:
  candidate=Path(td)/'candidate.pptx';deck.save(candidate)
  check=Presentation(candidate)
  assert len(check.slides)==original_count+added
  assert sum(1 for sl in check.slides for sh in sl.shapes if sh.has_table)>=added
  assert sha(source_docx)==before_src
  os.replace(candidate,pptx)
 record={'g6_executed':True,'source_sha256':before_src,'pptx_before_sha256':before_pptx,
  'pptx_after_sha256':sha(pptx),'original_slides':original_count,'final_slides':len(deck.slides),
  'notes_enriched':sum(x['note_changed'] for x in notes),
  'unresolved_bullet_slides':[x['slide'] for x in notes if x['held_bullets']],
  'notes_evidence':notes,'tables_from_source':len(d.tables),'editable_table_segments_added':added,
  'tables':table_records,'source_omml_objects':omml,'equation_rendering_certified':False,
  'semantic_certified':False,'visual_certified':False,
  'quality_scope':'source-bounded notes + exact editable source-table preservation; equations pending'}
 if ledger_path:
  p=Path(ledger_path);p.parent.mkdir(parents=True,exist_ok=True);p.write_text(json.dumps(record,indent=2,ensure_ascii=False))
 return record
