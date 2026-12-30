"""G6.2: carefully bounded manuscript-evidence narration and exhibit metadata.
Call after G6.1's existing apply. Only changes PPTX speaker notes; DOES NOT certify entailment.
"""
from __future__ import annotations
import hashlib,json,re,tempfile,os
from pathlib import Path

STOP={"a","an","the","as","and","or","if","to","of","in","on","by","for","with","from","at","this","that","these","those","which","it","its","their","they","are","was","were","be","is","being","been","has","had","have","can","could","would","should","will","may","more","some","such","our","we","than","into","using","use","also"}
ADMIN_RE=re.compile(r'(?i)\b(in preparation for a dissertation|fulfillment of the|institution not specified|presenter not specified|research presentation)\b')
SPECIAL_RE=re.compile(r'(?i)^(?:table|source table|appendix|references?|bibliography|questions|q\s*&\s*a|thank\s*you|acknowledgements?)\b')

def norm(s):return ' '.join(str(s or '').split()).strip()
def sha(p):return hashlib.sha256(Path(p).read_bytes()).hexdigest()
def tokens(s):return set(re.findall(r"[a-z][a-z0-9'-]{2,}",norm(s).lower()))-STOP
def match(a,b):
 x=tokens(a); y=tokens(b)
 return len(x&y)/len(x) if x else 0

def paragraphs(doc):
 from docx import Document
 d=Document(str(doc));current='';items=[]
 for i,p in enumerate(d.paragraphs):
  s=norm(p.text)
  if not s:continue
  style=(p.style.name if p.style else '').lower()
  if style.startswith('heading'):
   current=s
   continue
  if i<18 or len(s)<55 or ADMIN_RE.search(s) or re.match(r'(?i)^(references|bibliography|doi:|https?://)',s):continue
  items.append({'id':f'paragraph_{i}','section':current,'text':s})
 return d,items

def bullets(slide):
 title=slide.shapes.title
 out=[]
 for shape in slide.shapes:
  if shape==title or not getattr(shape,'has_text_frame',False):continue
  for p in shape.text_frame.paragraphs:
   s=norm(p.text).lstrip('•–- ')
   if len(s)>=26 and not ADMIN_RE.search(s) and not s.lower().startswith(('source:','table ')):
    if s not in out:out.append(s)
 return out

def supporting_sentences(text,bullet):
 # Prefer complete source sentences containing the slide's core terminology.
 chunks=[norm(s) for s in re.split(r'(?<=[.!?])\s+(?=[A-Z(0-9])',text)]
 choices=sorted((s for s in chunks if len(s)>=50 and not ADMIN_RE.search(s)),key=lambda s:match(bullet,s),reverse=True)
 return choices[:2]

def source_figure_equation_inventory(docx):
 from docx import Document
 d=Document(str(docx))
 equations=d.element.xpath('.//m:oMath')
 from lxml import etree
 eq_ids=[hashlib.sha256(etree.tostring(e,encoding='utf-8')).hexdigest() for e in equations]
 images=[]
 for rel in d.part.rels.values():
  if 'image' in rel.reltype and not rel.is_external:
   blob=rel.target_part.blob
   images.append({'sha256':hashlib.sha256(blob).hexdigest(),'bytes':len(blob),'type':rel.target_part.content_type})
 return {'omml_objects':len(equations),'omml_xml_sha256':eq_ids,'embedded_image_parts':images,
         'equation_rendering_certified':False,'figure_semantic_fidelity_certified':False}

def upgrade(doc,pptx,ledger_path=None,strict=False):
 from pptx import Presentation
 doc=Path(doc);pptx=Path(pptx)
 src_hash=sha(doc);pptx_before=sha(pptx)
 _,sources=paragraphs(doc)
 deck=Presentation(str(pptx));results=[];changed=0;unresolved=[];notes_with_all_bullets=0
 for i,slide in enumerate(deck.slides,1):
  title=norm(slide.shapes.title.text) if slide.shapes.title else ''
  if i==1 or SPECIAL_RE.search(title) or title.lower().startswith('source table'):
   results.append({'slide':i,'title':title,'status':'SPECIAL_NO_REWRITE','bullets':[]})
   continue
  bb=bullets(slide)
  if not bb:
   results.append({'slide':i,'title':title,'status':'NO_SUBSTANTIVE_BULLETS','bullets':[]})
   continue
  prev=norm(slide.notes_slide.notes_text_frame.text) if slide.has_notes_slide else ''
  if ADMIN_RE.search(prev):
   # Hold for editorial correction rather than delete potentially meaningful quote.
   unresolved.append({'slide':i,'type':'ADMIN_NOTE_FRAGMENT'})
  evidence=[];additional=[];missing=[]
  for b in bb:
   scored=sorted(((match(b,s['text']),s) for s in sources),key=lambda x:x[0],reverse=True)
   score,source=scored[0] if scored else (0,None)
   if source is None or score<.56:
    missing.append(b)
    evidence.append({'bullet':b,'supported':False,'overlap':round(score,3)})
    continue
   ss=supporting_sentences(source['text'],b)
   if not ss or match(b,ss[0])<.38:
    missing.append(b)
    evidence.append({'bullet':b,'supported':False,'overlap':round(score,3),'source_id':source['id']})
    continue
   passage=' '.join(ss)
   evidence.append({'bullet':b,'supported':True,'overlap':round(score,3),
                    'source_id':source['id'],'source_section':source['section'],
                    'source_excerpt':passage})
   # Only include genuine source text not already in the notes.
   if not any(s.casefold() in prev.casefold() for s in ss):
    additional.append((b,source['id'],passage))
  if not missing:notes_with_all_bullets+=1
  # Avoid duplicating existing substantial narrative or replacing strong native notes.
  # Add one evidence paragraph per source-supported topic only where source speech is absent.
  add=[]
  for b,sid,passage in additional:
   if passage.casefold() in prev.casefold() or passage in add:continue
   add.append(passage)
  new=prev
  if add:
   new=(prev+'\n\n'+'\n\n'.join(add)).strip()
   if new!=prev:
    slide.notes_slide.notes_text_frame.text=new
    changed+=1
  if missing:unresolved.append({'slide':i,'type':'BULLET_SOURCE_SUPPORT','bullets':missing})
  results.append({'slide':i,'title':title,'status':'EVIDENCE_ENRICHED' if new!=prev else 'NATIVE_NOTES_PRESERVED',
                  'bullets':evidence,'missing':missing,'notes_before_words':len(prev.split()),
                  'notes_after_words':len(new.split())})
 if changed:
  with tempfile.TemporaryDirectory(prefix='raymuz_g62_') as temp:
   out=Path(temp)/'updated.pptx';deck.save(out)
   reread=Presentation(out)
   assert len(reread.slides)==len(deck.slides)
   os.replace(out,pptx)
 source_integrity=(sha(doc)==src_hash)
 if not source_integrity:raise RuntimeError('ORIGINAL_MANUSCRIPT_HASH_CHANGED')
 inv=source_figure_equation_inventory(doc)
 record={'g62_executed':True,'source_sha256':src_hash,'pptx_before_sha256':pptx_before,
  'pptx_after_sha256':sha(pptx),'slide_count':len(deck.slides),'notes_changed':changed,
  'substantive_slide_count':sum(bool(x.get('bullets')) for x in results),
  'fully_matched_substantive_slides':notes_with_all_bullets,'unresolved':unresolved,
  'slide_evidence':results,'exhibits':inv,'semantic_certified':False,'visual_certified':False,
  'scope':'manuscript-bounded supplementary note coverage; entailment and polished live narration remain human review'}
 if ledger_path:
  p=Path(ledger_path);p.parent.mkdir(parents=True,exist_ok=True);p.write_text(json.dumps(record,indent=2,ensure_ascii=False))
 if strict and (not changed or unresolved):raise RuntimeError('G62_EVIDENCE_QUALITY_HOLD')
 return record
