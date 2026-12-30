"""Reserve physical pages before choosing complete source sentences."""
import re,math
from collections import Counter,defaultdict
from pathlib import Path
from .r9_flow import sentences,clean

def prepare(path,mode,target,maximum,strict,exact,refs):
    if mode=='Adaptive':return {}
    budget=min(int(maximum),int(target or maximum)) if strict else int(target or 0)
    if budget<1:return {}
    cfg=dict(limit=budget,strict=bool(strict),exact=bool(exact),eq=0,refs=0,closing=0)
    if Path(path).suffix.lower()=='.docx':
        from docx import Document
        from .r7_g8_postprocess import bibliography
        d=Document(path)
        cfg['eq']=math.ceil(sum(len(p._p.xpath('.//m:oMath')) for p in d.paragraphs)/4)
        cfg['closing']=1 if budget<=20 else 2
        if refs:
            records=bibliography(path)
            num=4 if records and max(map(len,records))<=320 else 2
            cfg['refs']=math.ceil(len(records)/num)
    return cfg

def rank(rows):
    stop=set('with from that were they their these this those between which have also should would through within into when will your using there other used such each than more been them could based both while upon some about these where during including under however'.split())
    def terms(t):return {x for x in re.findall(r'[a-z]{4,}',t.lower()) if x not in stop}
    tokens=[terms(r[0]) for r in rows]
    counts=Counter(w for bag in tokens for w in bag)
    def score(i):
        text,cite,title=rows[i];bag=tokens[i]
        value=sum(math.log(1+counts[t]) for t in bag)/max(1,len(bag))**.65
        value+=1.8*len(bag & terms(title+' '+cite['section']))
        if re.search(r'\b(?:objective|purpose|study|problem|propos\w+|method\w*|findings?|results?|measur\w*|conclusion|significant|effectiveness|indicates?|evidence|limitations?|hypothesis|recommend\w*)\b',text,re.I):value+=2.5
        if re.search(r'\(.*(?:19|20)\d{2}.*\)|\d+(?:\.\d+)?%|\?$',text):value+=2
        if re.match(r'(?i)^(?:it|this|they|also|he|these|their|its|as a result|additionally|in addition|such|for example|by doing so)\b',text):value-=3
        if not text.endswith(('.','?','!')):value-=3
        if i==0:value+=1.7
        return value
    chosen=[]
    for i in sorted(range(len(rows)),key=lambda j:(-score(j),j)):
        if not any(len(tokens[i]&tokens[k])>.75*max(len(tokens[i]|tokens[k]),1) for k in chosen):
            chosen.append(i)
    return chosen

def select(slides,profile,app):
    cfg=profile['r43_budget']
    limit=cfg['limit']
    if profile.get('slide_limit_policy')=='hard':limit=min(limit,int(profile['max_slides']))
    refs=[];groups=defaultdict(list);seen=set()
    for s in slides:
        if s.get('r9_reference_slide') or s.get('layout')=='references' or s['title'].lower().startswith(('references','bibliography')):
            refs.append(s);continue
        for point,cite in zip(s.get('bullets',[]),s.get('citations',[])):
            point=clean(point)
            if not point or point.casefold() in seen:continue
            seen.add(point.casefold())
            if len(point)<35 or not re.search(r'[A-Za-zÀ-ÿ]{3}',point) and len(point)<50:continue
            if re.search(r'(?i)^(submitted to|school of|faculty of|department of)',point):continue
            title=re.sub(r' \(\d+\)$','',s['title'])
            section=cite['section']
            groups[section].append((point,cite,title))
    # Remove front matter when the same section already serves as the cover.
    if len(groups)>1:
        k=next(iter(groups))
        if k.lower() in ('introduction','document opening') and not any(t.endswith(('.','?','!')) for t,_,_ in groups[k]):del groups[k]
    room=limit-1-app-max(cfg['refs'],len(refs))-cfg['eq']-cfg['closing']
    if not groups:return slides
    if room<1:
        if cfg['strict']:raise ValueError('The requested maximum leaves no room for narrative after the cover, source exhibits and references.')
        room=1
    priorities={k:rank(v) for k,v in groups.items()}
    # Allocate breadth first, then more space to sections with the most distinct evidence.
    if room<len(groups):
        required=[str(t).lower() for t in profile.get('institution_required_sections',[])]
        def importance(k):
            return 500*any(t in k.lower() for t in required)+8*bool(re.search(r'(?i)problem|objective|purpose|results?|conclusion|method|findings|discussion|research questions?',k))+math.log(1+len(groups[k]))
        keep=set(sorted(groups,key=importance,reverse=True)[:room])
        groups={k:v for k,v in groups.items() if k in keep}
    quota={k:1 for k in groups}
    while sum(quota.values())<room:
        avail=[k for k in groups if len(priorities[k])>=2*(quota[k]+1)]
        if not avail:break
        quota[max(avail,key=lambda k:len(priorities[k])/quota[k])]+=1
    result=[];titles=Counter()
    for k,rows in groups.items():
        n=quota[k];chosen=priorities[k][:n*3]
        while len(chosen)>n and sum(len(rows[i][0]) for i in chosen)>n*535:chosen.pop()
        ordered=[rows[i] for i in sorted(chosen)]
        for j in range(n):
            part=ordered[j*len(ordered)//n:(j+1)*len(ordered)//n]
            if not part:continue
            title=part[0][2];titles[title]+=1
            if titles[title]>1:title+=' ('+str(titles[title])+')'
            notes='\n'.join(r[0] for r in part)
            result.append(dict(title=title,layout='bullets',source_sentence_rows=True,bullets=[r[0] for r in part],
                       citations=[r[1] for r in part],speaker_notes=notes,complete_source_notes=notes,academic_quality_evidence=False))
    return result+refs
