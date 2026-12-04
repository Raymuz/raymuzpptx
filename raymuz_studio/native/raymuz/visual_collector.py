"""Q1: render all PDF pages into complete contact sheets. No cropping rows."""
from __future__ import annotations
from pathlib import Path
import math

def render_pdf(pdf_path,out_dir,*,columns=3,rows_per_sheet=3,thumb_width=460,thumb_height=260,scale=1.3):
    import pymupdf
    from PIL import Image, ImageOps, ImageDraw
    pdf_path=Path(pdf_path);out_dir=Path(out_dir);out_dir.mkdir(parents=True,exist_ok=True)
    assert 1<=columns<=5 and 1<=rows_per_sheet<=5
    rendered=[]
    with pymupdf.open(str(pdf_path)) as doc:
        for i,page in enumerate(doc):
            pix=page.get_pixmap(matrix=pymupdf.Matrix(scale,scale),alpha=False)
            img=Image.frombytes('RGB',(pix.width,pix.height),pix.samples)
            rendered.append((i+1,img))
    cell_w=thumb_width+30;cell_h=thumb_height+44
    sheets=[];per_sheet=columns*rows_per_sheet
    for first in range(0,len(rendered),per_sheet):
        batch=rendered[first:first+per_sheet]
        nrows=math.ceil(len(batch)/columns)
        canvas=Image.new('RGB',(columns*cell_w,nrows*cell_h),'white')
        painter=ImageDraw.Draw(canvas)
        for idx,(number,img) in enumerate(batch):
            row,col=divmod(idx,columns)
            x,y=col*cell_w+12,row*cell_h+12
            painter.text((x,y),f'SLIDE {number}',fill='black')
            thumb=ImageOps.contain(img,(thumb_width,thumb_height))
            canvas.paste(thumb,(x,y+22))
        path=out_dir/f'contact_sheet_{len(sheets)+1:02d}.png'
        canvas.save(path);sheets.append(str(path))
    return {'rendered_slides':len(rendered),'contact_sheets':sheets,
            'slide_numbers':[n for n,_ in rendered],
            'all_slides_shown':len(rendered)==len(set(n for n,_ in rendered))}
