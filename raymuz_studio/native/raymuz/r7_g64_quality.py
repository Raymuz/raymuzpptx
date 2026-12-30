"""Raymuz R7 G6.4: conservative DOCX table-cell recovery and front-matter cleanup.

Runs on the final native PPTX BEFORE existing PDF/ZIP synchronization.
Does not claim semantic, equation-rendering, or visual certification.
"""
from __future__ import annotations
import hashlib, json, os, re, tempfile
from pathlib import Path

ADMIN_EXACT = {'in preparation for a dissertation and the fulfillment of the'}

def normalized(s):
    return ' '.join(str(s or '').split())

def sha(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()

def chunks(value, limit=225):
    """Preserve every character while splitting preferentially at word boundaries."""
    value=normalized(value)
    if not value:return ['']
    result=[]
    while len(value)>limit:
        last=value.rfind(' ',0,limit+1)
        cut=last+1 if last>=max(30,int(limit*.57)) else limit
        result.append(value[:cut]); value=value[cut:]
    if value:result.append(value)
    return result

def source_cells(doc):
    from docx import Document
    document = Document(str(doc))
    out=[]
    for ti, table in enumerate(document.tables, 1):
        for ri, row in enumerate(table.rows, 1):
            for ci, cell in enumerate(row.cells, 1):
                val=normalized(cell.text)
                if val:
                    out.append({'table':ti,'row':ri,'column':ci,'text':val})
    return out

def native_cells(deck):
    return [normalized(sh.table.cell(ri,ci).text)
       for slide in deck.slides for sh in slide.shapes if sh.has_table
       for ri in range(len(sh.table.rows)) for ci in range(len(sh.table.columns))]

def add_cell_slides(deck, missing, max_slides=150):
    """Compact source-addressed editable rows; no full-slide forced table height."""
    import math
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    W=deck.slide_width/914400;H=deck.slide_height/914400
    records=[]
    for record in missing:
        parts=chunks(record['text'])
        for part_idx,part in enumerate(parts,1):
            records.append((record,part_idx,len(parts),part))
    # Target compact readable rows; do not pack enough text to require tiny fonts.
    groups=[records[i:i+3] for i in range(0,len(records),3)]
    if len(groups)>max_slides:raise RuntimeError('G64_APPENDIX_TOO_LARGE__HOLD')
    table_width=max(2.0,W-1.10)
    address_width=min(2.10,max(1.60,table_width*.23))
    text_width=table_width-address_width
    # Cell line estimates deliberately conservative: 11pt @ 13.33in slide.
    chars_per_line=max(38,int(text_width*11.0))
    for gi,group in enumerate(groups,1):
        sl=deck.slides.add_slide(deck.slide_layouts[6])
        title=sl.shapes.add_textbox(Inches(.55),Inches(.30),Inches(table_width),Inches(.43))
        title.text_frame.text=f'Original manuscript — editable source cells {gi}/{len(groups)}'
        title.text_frame.margin_left=0;title.text_frame.margin_top=0
        for p in title.text_frame.paragraphs:
            for run in p.runs:
                run.font.size=Pt(19);run.font.bold=True;run.font.color.rgb=RGBColor(25,55,86)
        # Rows size to actual content, leaving whitespace OUTSIDE rather than INSIDE cells.
        heights=[]
        for rec,pidx,total,part in group:
            address=f"Table {rec['table']} · Row {rec['row']} · Col {rec['column']} · Part {pidx}/{total}"
            text_lines=max(1,math.ceil(len(part)/chars_per_line))
            address_lines=max(1,math.ceil(len(address)/22))
            heights.append(max(.57,.22+max(text_lines,address_lines)*.24))
        header_height=.43
        max_table_height=max(1.0,H-1.63)
        raw=header_height+sum(heights)
        if raw>max_table_height:
            # Very unusual text lengths: hold rather than clip content.
            raise RuntimeError('G64_COMPACT_TABLE_HEIGHT_OVERFLOW__HOLD')
        tab=sl.shapes.add_table(len(group)+1,2,Inches(.55),Inches(1.00),
             Inches(table_width),Inches(raw)).table
        tab.columns[0].width=Inches(address_width)
        tab.columns[1].width=Inches(text_width)
        tab.rows[0].height=Inches(header_height)
        for idx,height in enumerate(heights,1):tab.rows[idx].height=Inches(height)
        tab.cell(0,0).text='Source address'
        tab.cell(0,1).text='Original manuscript text'
        for idx,(rec,pidx,total,part) in enumerate(group,1):
            tab.cell(idx,0).text=f"Table {rec['table']} · Row {rec['row']} · Col {rec['column']} · Part {pidx}/{total}"
            tab.cell(idx,1).text=part
        for ri in range(len(group)+1):
            for ci in range(2):
                cell=tab.cell(ri,ci)
                cell.margin_left=Inches(.09);cell.margin_right=Inches(.08)
                cell.margin_top=Inches(.06);cell.margin_bottom=Inches(.045)
                cell.vertical_anchor=MSO_ANCHOR.TOP if ri else MSO_ANCHOR.MIDDLE
                cell.fill.solid()
                cell.fill.fore_color.rgb=(RGBColor(47,92,138) if ri==0 else
                    RGBColor(239,244,249) if ri%2==0 else RGBColor(250,252,254))
                for para in cell.text_frame.paragraphs:
                    para.space_before=Pt(0);para.space_after=Pt(0)
                    para.alignment=PP_ALIGN.LEFT
                    for run in para.runs:
                        run.font.name='Aptos'
                        run.font.size=Pt(11.5 if ri else 11)
                        run.font.bold=ri==0
                        run.font.color.rgb=RGBColor(255,255,255) if ri==0 else RGBColor(28,42,58)
        sl.notes_slide.notes_text_frame.text=(
            'Source-cell audit appendix. Each row preserves editable text from the original '
            'manuscript with its table, row, column and continuation index. '
            'These entries are evidence records, not a reconstruction of the source table grid.')
    return len(groups)

def remove_exact_admin(deck):
    corrected=[];holds=[]
    for sn,slide in enumerate(deck.slides,1):
        if sn==1:continue  # never overwrite absent cover metadata
        for shape in slide.shapes:
            if not getattr(shape,'has_text_frame',False) or shape == slide.shapes.title:continue
            for p in shape.text_frame.paragraphs:
                current=normalized(p.text)
                if current.casefold() in ADMIN_EXACT:
                    # Clear exact isolated paragraph only. Keep other slide content.
                    for run in p.runs:run.text=''
                    corrected.append({'slide':sn,'exact_text':current})
                elif any(phrase in current.casefold() for phrase in ADMIN_EXACT):
                    holds.append({'slide':sn,'text':current[:200],'reason':'ADMIN_FRAGMENT_EMBEDDED_IN_LONGER_TEXT'})
    return corrected,holds

def verify_appendix(deck, missing):
    indexed={}
    pattern=re.compile(r'^Table (\d+) · Row (\d+) · Col (\d+) · Part (\d+)/(\d+)$')
    for slide in deck.slides:
        for shape in slide.shapes:
            if not shape.has_table or len(shape.table.columns)!=2:continue
            t=shape.table
            for r in range(len(t.rows)):
                m=pattern.match(t.cell(r,0).text.strip())
                if m:
                    key=tuple(map(int,m.groups()[:3]));part=int(m.group(4));total=int(m.group(5))
                    indexed.setdefault(key,[]).append((part,total,t.cell(r,1).text))
    failed=[]
    for cell in missing:
        key=(cell['table'],cell['row'],cell['column']);arr=sorted(indexed.get(key,[]))
        if not arr or len(arr)!=arr[0][1] or [x[0] for x in arr]!=list(range(1,len(arr)+1)) or ''.join(x[2] for x in arr)!=cell['text']:
            failed.append(key)
    return failed

def apply(source_docx, pptx_path, ledger_path=None, max_appendix_slides=150, include_tables=True):
    from pptx import Presentation
    source_docx=Path(source_docx);pptx_path=Path(pptx_path)
    source_before=sha(source_docx);pptx_before=sha(pptx_path)
    deck=Presentation(pptx_path);orig_slides=len(deck.slides)
    all_source=source_cells(source_docx)
    existing=set(native_cells(deck))
    # Preserve duplicates by source address; address-specific ledger for missing cells.
    missing=[c for c in all_source if c['text'] not in existing] if include_tables else []
    corrected,admin_holds=remove_exact_admin(deck)
    added=add_cell_slides(deck,missing,max_appendix_slides) if missing else 0
    with tempfile.TemporaryDirectory(prefix='raymuz_g64_') as d:
        candidate=Path(d)/'candidate.pptx';deck.save(candidate)
        verified=Presentation(candidate)
        invalid=verify_appendix(verified,missing)
        if invalid:raise RuntimeError('G64_TABLE_CELL_ROUNDTRIP_FAILED:'+str(invalid[:10]))
        if sha(source_docx)!=source_before:raise RuntimeError('SOURCE_MANUSCRIPT_CHANGED')
        if len(verified.slides)!=orig_slides+added:raise RuntimeError('G64_SLIDE_COUNT_UNEXPECTED')
        os.replace(candidate,pptx_path)
    receipt={
      'g64_executed':True,'source_sha256':source_before,
      'pptx_before_sha256':pptx_before,'pptx_after_sha256':sha(pptx_path),
      'slides_before':orig_slides,'slides_after':len(deck.slides),
      'source_nonempty_cell_instances':len(all_source),
      'native_existing_exact_cell_instances':len(all_source)-len(missing),
      'missing_source_cells_recovered':len(missing),
      'appendix_slides_added':added,
      'all_nonempty_source_cell_text_recoverable':True if include_tables else not any(c['text'] not in existing for c in all_source),
      'source_cell_appendix_requested':bool(include_tables),
      'original_source_table_grid_layout_certified':False,
      'exact_admin_fragments_removed':corrected,
      'embedded_admin_fragment_holds':admin_holds,
      'source_semantics_certified':False,'equation_rendering_certified':False,
      'figure_fidelity_certified':False,'visual_certified':False,
      'narration_fluency_certified':False,
      'scope':'editable source-addressed table-cell recovery and exact administrative paragraph cleanup'
    }
    if ledger_path:
        ledger_path=Path(ledger_path);ledger_path.parent.mkdir(parents=True,exist_ok=True)
        ledger_path.write_text(json.dumps(receipt,indent=2,ensure_ascii=False))
    return receipt
