"""Original, deterministic Office-style preview gallery.

Previews intentionally reflect different layout *structures*, not just color swaps.
All slide contents below are fictitious demonstration text, never source claims.
"""
from __future__ import annotations
from pathlib import Path
from PIL import Image, ImageDraw, ImageFont
from .office import THEMES


def _font(size,bold=False):
    filenames=['/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf' if bold else '/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf',
               '/usr/share/fonts/truetype/liberation2/LiberationSans-Regular.ttf']
    for f in filenames:
        if Path(f).exists():return ImageFont.truetype(f,size=size)
    return ImageFont.load_default()


def make_gallery(folder,width=960,height=540):
    out=Path(folder);out.mkdir(parents=True,exist_ok=True)
    previews=[]
    for key,theme in THEMES.items():
        comp=theme['composition'];bg='#'+theme['background'];ink='#'+theme['ink'];primary='#'+theme['primary'];accent='#'+theme['accent'];panel='#'+theme['panel'];muted='#'+theme['muted']
        image=Image.new('RGB',(width,height),bg);d=ImageDraw.Draw(image)
        sc=width/960;sy=height/540
        def rect(a,b,c,e,color):d.rectangle((int(a*sc),int(b*sy),int(c*sc),int(e*sy)),fill=color)
        def line(a,b,c,e,color,thickness=3):d.line((int(a*sc),int(b*sy),int(c*sc),int(e*sy)),fill=color,width=max(1,int(thickness*sc)))
        if comp=='traditional':
            rect(0,0,960,9,primary);line(56,117,904,117,accent,3)
        elif comp=='institutional':
            rect(0,0,960,21,primary);line(58,127,902,127,accent,2)
            rect(57,152,213,156,accent)
        elif comp=='minimal':
            line(67,135,889,135,muted,1)
        elif comp=='research-card':
            rect(0,0,960,18,primary);rect(66,137,892,464,panel);rect(66,137,73,464,accent)
        elif comp=='sidebar':
            rect(0,0,22,540,primary);rect(23,0,32,540,accent);line(60,127,895,127,muted,2)
        elif comp=='technical':
            rect(0,0,960,16,primary);rect(72,137,897,141,accent);rect(931,21,939,476,accent)
        elif comp=='clinical':
            rect(0,0,960,10,accent);rect(62,132,896,137,primary)
        elif comp=='auditorium':
            rect(0,0,960,13,accent);rect(69,137,900,141,accent)
        elif comp=='conference':
            rect(0,0,960,10,primary);rect(69,128,266,136,accent)
        elif comp=='office-grid':
            rect(0,0,960,13,primary);line(65,129,890,129,accent,2);rect(65,135,69,445,accent)
        title_x=105 if comp=='sidebar' else 65
        body_x=135 if comp=='sidebar' else 85
        if comp=='research-card':body_x=108
        title_font=_font(max(14,round(34*sc)),True)
        body_font=_font(max(12,round(23*sc)))
        sub_font=_font(max(10,round(20*sc)),True)
        d.text((int(title_x*sc),int(49*sy)),'Research Methodology',font=title_font,fill=primary)
        d.text((int(body_x*sc),int(165*sy)),'Research design',font=sub_font,fill=ink)
        bullets=['Documented data collection','Research methodology and scope','Validated academic evidence']
        for i,b in enumerate(bullets):
            y=(232+i*73)*sy
            x=body_x*sc
            # Marker and text are individually positioned with identical first-line alignment.
            diameter=10*sc
            d.ellipse((int(x),int(y+9*sy),int(x+diameter),int(y+9*sy+diameter)),fill=accent)
            d.text((int(x+34*sc),int(y)),b,font=body_font,fill=ink)
        d.text((int(title_x*sc),int((height/sy-45)*sy)),theme['name']+'  |  Raymuz Office-style layout',font=_font(max(9,round(16*sc))),fill=muted)
        p=out/(key+'.png');image.save(p)
        previews.append({'id':key,'label':theme['name'],'preview_path':str(p),'composition':comp,
                         'original_theme':True,'microsoft_proprietary_theme':False})
    return previews
