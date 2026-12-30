"""Editable source-table grids with coherent, non-fragmented rows.
Keeps original table cell values, including repeats from merged DOCX cells.
"""
from __future__ import annotations
from docx import Document
from pptx.util import Inches,Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR
import math,re

def text(sl):
 return '\n'.join(sh.text for sh in sl.shapes if sh.has_text_frame)

def original_tables(source):
 d=Document(str(source));out=[]
 for ti,t in enumerate(d.tables,1):
  rows=[]
  for ri,row in enumerate(t.rows,1):
   vals=[' '.join(c.text.split()) for c in row.cells]
   rows.append({'row':ri,'cells':vals})
  out.append({'table':ti,'rows':rows,'cols':len(t.columns)})
 return out

def plan_pages(tables):
 result=[]
 for tab in tables:
  rows=tab['rows'];cols=tab['cols']
  if not rows:continue
  # A duplicated merged top row represents the source table's title.
  table_title=rows[0]['cells'][0] if len(set(rows[0]['cells']))==1 and len(rows)>1 else f'Source Table {tab["table"]}'
  heading_index=1 if len(set(rows[0]['cells']))==1 and len(rows)>1 else 0
  header=rows[heading_index] if heading_index<len(rows) else None
  data=rows[heading_index+1:]
  if not data and header:data=[header];header=None
  chunk=[];units=0.0
  for row in data:
   cells=row['cells']
   # Conservative line-height estimate; no clipping and no mid-word splitting.
   width_chars=[24]+[74]*(cols-1)
   linecounts=[max(1,math.ceil(len(t)/max(1,width_chars[min(i,len(width_chars)-1)]))) for i,t in enumerate(cells)]
   cost=max(0.42,max(linecounts)*0.22+0.21)
   if chunk and (units+cost>4.80 or len(chunk)>=5):
    result.append({'table':tab['table'],'title':table_title,'header':header,'rows':chunk,'cols':cols})
    chunk=[];units=0
   chunk.append(row);units+=cost
  if chunk:result.append({'table':tab['table'],'title':table_title,'header':header,'rows':chunk,'cols':cols})
 # Annotate per-table sequence accurately.
 grouped={}
 for item in result:grouped[item['table']]=grouped.get(item['table'],0)+1
 current={}
 for item in result:
  ti=item['table'];current[ti]=current.get(ti,0)+1
  item['part']=current[ti];item['parts']=grouped[ti]
 return result

def clear_shapes(slide):
 # Remove authored shapes only; do not remove slide relationship IDs.
 for shape in list(slide.shapes):
  el=shape._element
  el.getparent().remove(el)

def populate(prs,slide,page,body_color='#FFFFFF',text_color='#172B43'):
 clear_shapes(slide)
 slw=prs.slide_width/914400;slh=prs.slide_height/914400
 dark=sum(int(body_color[i:i+2],16) for i in (1,3,5))<330
 bg=body_color;fg='#FFFFFF' if dark else text_color
 slide.background.fill.solid();slide.background.fill.fore_color.rgb=RGBColor.from_string(bg[1:])
 title=f"{page['title']} — Table {page['table']}"
 if page['parts']>1:title+=f" ({page['part']}/{page['parts']})"
 tx=slide.shapes.add_textbox(Inches(.55),Inches(.25),Inches(slw-1.1),Inches(.6));tx.text=title
 for para in tx.text_frame.paragraphs:
  for run in para.runs:run.font.size=Pt(23);run.font.bold=True;run.font.color.rgb=RGBColor.from_string(fg[1:])
 source=slide.shapes.add_textbox(Inches(.6),Inches(slh-.55),Inches(slw-1.2),Inches(.3))
 source.text=f"Original uploaded manuscript · Table {page['table']} · Source rows {', '.join(str(x['row']) for x in page['rows'])}"
 for para in source.text_frame.paragraphs:
  for run in para.runs:run.font.size=Pt(10);run.font.color.rgb=RGBColor.from_string(fg[1:])
 rows=([page['header']] if page['header'] else [])+page['rows']
 cols=page['cols']
 if not rows or cols<1:raise RuntimeError('INVALID_SOURCE_TABLE_PAGE')
 widths=[(slw-1.2)*(.27 if i==0 else .73/(cols-1)) for i in range(cols)] if cols>1 else [slw-1.2]
 compact_table=(2<=len(rows)<=5 and cols<=4 and max((len(c) for row in rows for c in row['cells']),default=0)<=95)
 # Fit height to actual text while preserving complete source cells.
 height_units=[]
 for r in rows:
  lines=max(max(1,math.ceil(len(t)/max(1,round(w*11)))) for t,w in zip(r['cells'],widths))
  height_units.append(max(.83 if compact_table else .45,lines*.205+.22))
 total=sum(height_units)
 cap=slh-1.62
 if total>cap:raise RuntimeError(f'SOURCE_TABLE_PAGE_OVERFLOW__TABLE_{page["table"]}_PART_{page["part"]}')
 sh=slide.shapes.add_table(len(rows),cols, Inches(.6),Inches(1.15),Inches(slw-1.2),Inches(total))
 tb=sh.table
 for ci,w in enumerate(widths):tb.columns[ci].width=Inches(w)
 for ri,row in enumerate(rows):
  tb.rows[ri].height=Inches(height_units[ri])
  for ci,val in enumerate(row['cells']):
   cell=tb.cell(ri,ci);cell.text=val;cell.vertical_anchor=MSO_ANCHOR.MIDDLE
   color='#2B5789' if page['header'] and ri==0 else ('#1B304A' if dark and ri%2 else '#243E5B' if dark else '#E9F1F9' if ri%2 else '#F7FAFD')
   cell.fill.solid();cell.fill.fore_color.rgb=RGBColor.from_string(color[1:])
   cell.margin_left=Inches(.09);cell.margin_right=Inches(.09)
   cell.margin_top=Inches(.035);cell.margin_bottom=Inches(.035)
   for par in cell.text_frame.paragraphs:
    for run in par.runs:
     run.font.size=Pt((17 if ri>0 or not page['header'] else 18) if compact_table else (13 if ri>0 or not page['header'] else 14))
     run.font.bold=bool(page['header'] and ri==0)
     run.font.color.rgb=RGBColor(255,255,255) if (dark or (page['header'] and ri==0)) else RGBColor(25,48,75)
 slide.notes_slide.notes_text_frame.text=(
  f"This slide displays the original manuscript Table {page['table']}, continuation {page['part']} of {page['parts']}. "
  'It preserves the original table cells and source row order for review. ' +
  ' '.join('Row '+str(r['row'])+': '+'; '.join(x for x in r['cells'] if x) for r in page['rows']))

def integrate(prs,source,body_bg='#FFFFFF',body_fg='#172B43'):
 tables=original_tables(source)
 if not tables:return {'table_count':0,'page_count':0,'validated':True,'surplus_partnames':[]}
 pages=plan_pages(tables)
 # Native complete-source rendering may already contain the full editable
 # grid. Do not manufacture a second copy of an already complete table.
 native=[s for s in prs.slides if any(sh.has_table for sh in s.shapes)]
 primary=[s for s in native if not text(s).strip().lower().startswith(('source table','original manuscript'))]
 actual=[tuple(' '.join(c.text.split()) for c in row.cells) for s in primary for sh in s.shapes if sh.has_table for row in sh.table.rows]
 from collections import Counter
 required=Counter(tuple(row['cells']) for tab in tables for row in tab['rows'])
 if required and not (required-Counter(actual)):
  return {'table_count':len(tables),'page_count':len(primary),'surplus_partnames':[str(s.part.partname) for s in native if s not in primary],
          'editable_table_cell_parity':True,'original_rows':sum(required.values()),
          'existing_native_tables_retained':True}
 candidates=[s for s in prs.slides if text(s).lower().strip().startswith(('source table','original manuscript','appendix — table')) and (any(sh.has_table for sh in s.shapes) or text(s).lower().strip().startswith('source table'))]
 surplus=candidates[len(pages):] if len(candidates)>len(pages) else []
 candidates=candidates[:len(pages)]
 while len(candidates)<len(pages):candidates.append(prs.slides.add_slide(prs.slide_layouts[6]))
 for sl,page in zip(candidates,pages):populate(prs,sl,page,body_bg,body_fg)
 # Place appendix table slides together before bibliography/closing sections.
 ids=prs.slides._sldIdLst
 for sl in candidates:
  item=next((x for x in ids if prs.part.related_part(x.rId).partname==sl.part.partname),None)
  if item is None:raise RuntimeError('CANNOT_RELOCATE_TABLE_SLIDE')
  ids.remove(item);ids.append(item)
 found={}
 for sl in candidates:
  for sh in sl.shapes:
   if not sh.has_table:continue
   for row in sh.table.rows:
    value=tuple(' '.join(cell.text.split()) for cell in row.cells)
    found[value]=found.get(value,0)+1
 missing=[]
 for tab in tables:
  for row in tab['rows']:
   key=tuple(row['cells'])
   if key not in found:
    # Merged Word table titles can be represented as slide titles, not a table row.
    if len(set(key))==1 and key[0]:continue
    missing.append({'table':tab['table'],'row':row['row']})
 if missing:raise RuntimeError('G8_TABLE_CELL_PARITY_FAILED:'+str(missing))
 return {'table_count':len(tables),'page_count':len(pages),'surplus_partnames':[str(s.part.partname) for s in surplus],
         'editable_table_cell_parity':True,
         'original_rows':sum(len(t['rows']) for t in tables),'source_table_partitions':[
           {'table':p['table'],'part':p['part'],'parts':p['parts'],'rows':[r['row'] for r in p['rows']]} for p in pages]}
