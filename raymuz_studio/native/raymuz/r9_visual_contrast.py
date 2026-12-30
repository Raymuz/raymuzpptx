"""Repair actual editable text against the effective filled shape beneath it."""
from pptx.dml.color import RGBColor

def _tuple(color):
    try:
        rgb=color.rgb
        if rgb is not None:return tuple(rgb)
    except (AttributeError,ValueError,TypeError):pass
    return None

def _fill(sh):
    try:
        if sh.fill.type is not None:return _tuple(sh.fill.fore_color)
    except (AttributeError,ValueError,TypeError):pass
    return None

def _luminance(rgb):
    a=[v/255 for v in rgb]
    a=[v/12.92 if v<=.04045 else ((v+.055)/1.055)**2.4 for v in a]
    return .2126*a[0]+.7152*a[1]+.0722*a[2]

def contrast(a,b):
    x,y=sorted((_luminance(a),_luminance(b)),reverse=True)
    return (x+.05)/(y+.05)

def _coverage(back,front):
    left=max(back.left,front.left);right=min(back.left+back.width,front.left+front.width)
    top=max(back.top,front.top);bottom=min(back.top+back.height,front.top+front.height)
    area=max(0,right-left)*max(0,bottom-top)
    return area/max(1,front.width*front.height)

def fix_presentation(pres,min_ratio=4.5):
    result={'shapes_checked':0,'text_runs_corrected':0,'paragraph_defaults_corrected':0,'failures':[]}
    for slide_i,slide in enumerate(pres.slides,1):
        try: default=_tuple(slide.background.fill.fore_color) or (255,255,255)
        except Exception:default=(255,255,255)
        previous=[]
        for sh in slide.shapes:
            if getattr(sh,'has_table',False):
                for row in sh.table.rows:
                    for cell in row.cells:
                        bg=_fill(cell) or default
                        for p in cell.text_frame.paragraphs:
                            _correct(p,bg,result,min_ratio)
                previous.append(sh);continue
            if getattr(sh,'has_text_frame',False) and sh.text.strip():
                bg=_fill(sh)
                if bg is None:
                    bg=default
                    for underlying in previous:
                        fill=_fill(underlying)
                        if fill is not None and _coverage(underlying,sh)>=.72:bg=fill
                result['shapes_checked']+=1
                for p in sh.text_frame.paragraphs:_correct(p,bg,result,min_ratio)
            previous.append(sh)
    return result

def _correct(p,bg,out,threshold):
    # Preserve existing colors when they are readable; replace only insufficient contrast.
    choices=((17,35,58),(255,255,255))
    replacement=max(choices,key=lambda c:contrast(c,bg))
    try:
        current=_tuple(p.font.color)
        if current is not None and contrast(current,bg)<threshold:
            p.font.color.rgb=RGBColor(*replacement)
            out['paragraph_defaults_corrected']+=1
    except (AttributeError,ValueError,TypeError):pass
    for r in p.runs:
        if not r.text.strip():continue
        try:current=_tuple(r.font.color)
        except (AttributeError,ValueError,TypeError):current=None
        # Inherited color must be made explicit to remove ambiguity across viewers.
        if current is None or contrast(current,bg)<threshold:
            r.font.color.rgb=RGBColor(*replacement)
            out['text_runs_corrected']+=1
