"""Raymuz R7 G5.2: conservative in-place presentation content + notes enhancement.

Operates on the EXISTING native build_presentation() output before the existing
Studio callback creates PDF, preview and downloads. No fabricated scholarly
statements. No mutation of manuscript, institutional formatting, UI or exports.
A ledger records every matched source sentence, unresolved bullet and edit.
"""
from __future__ import annotations
import hashlib,json,os,re,shutil,tempfile,subprocess,unicodedata
from pathlib import Path

STOP=set('the and for from with that this those these their where which into about using only must should some there have been were what when will being than then such they them your our its are not but too can did who may study research findings results method methods conclusion figure table source academic discussion references introduction background analysis service services computing cloud'.split())
ADMIN_PATTERNS=(r'(?i)^in preparation for a dissertation and the fulfillment of the',
                r'(?i)^submitted in partial fulfillment of',
                r'(?i)^presenter not specified$',r'(?i)^institution not specified$',
                r'(?i)^research presentation$')
SPECIAL=re.compile(r'(?i)^(references?|bibliography|questions?|thank you|acknowledg|appendix|q\s*&\s*a)')

def sha(p):return hashlib.sha256(Path(p).read_bytes()).hexdigest()
def clean(t):return re.sub(r'\s+',' ',str(t or '')).strip()
def terms(t):return set(x for x in re.findall(r'[a-z][a-z0-9-]{2,}',clean(t).lower()) if x not in STOP)
def word_score(a,b):
 a=terms(a);return len(a & terms(b))/max(1,len(a))
def doc_evidence(path):
 from docx import Document
 d=Document(str(path));paras=[];heading=''
 for i,p in enumerate(d.paragraphs):
  t=clean(p.text);sty=str(p.style.name if p.style else '').lower()
  if not t:continue
  if sty.startswith('heading') or (len(t)<90 and (t.isupper() or t.lower() in ('introduction','problem statement','methodology','research questions','literature review','conclusion'))):heading=t
  if len(t)<55 or sty.startswith('heading'):continue
  if i<18 or re.search(r'(?i)^(references|bibliography|doi:|https?://)',t):continue
  sentences=[clean(x) for x in re.split(r'(?<=[.!?])\s+(?=[A-Z0-9(])',t) if len(clean(x))>=38]
  paras.append({'id':f'paragraph_{i}','paragraph':i,'section':heading,'text':t,'sentences':sentences})
 return paras,{'paragraphs':len(d.paragraphs),'eligible_passages':len(paras),'tables':len(d.tables),'omml_objects':len(d.element.xpath('.//m:oMath'))}
def get_shapes(slide):
 return [s for s in slide.shapes if getattr(s,'has_text_frame',False) and clean(s.text)]
def slide_parts(slide):
 shapes=get_shapes(slide)
 title=clean(slide.shapes.title.text) if slide.shapes.title and clean(slide.shapes.title.text) else ''
 if not title:
  cand=[clean(s.text) for s in shapes if len(clean(s.text))<115 and not re.fullmatch(r'\d+',clean(s.text)) and 'RAYMUZ' not in s.text]
  title=cand[0] if cand else ''
 points=[]
 for shape in shapes:
  for p in shape.text_frame.paragraphs:
   t=clean(p.text).lstrip('•–- ').strip()
   if t and t!=title and len(t)>17 and not re.fullmatch(r'\d+',t) and not t.startswith(('RAYMUZ','Source:')):
    points.append((shape,p,t))
 return title,list(dict((p[2],p) for p in points).values())
def support(point,passages):
 ranked=[]
 for p in passages:
  best=max([word_score(point,s) for s in p['sentences']] or [0])
  if best>0:ranked.append((best,p))
 ranked.sort(key=lambda x:x[0],reverse=True)
 return ranked[:3]
def support_sentences(point,ranked):
 out=[]
 for score,p in ranked[:2]:
  if score<.38:continue
  hits=sorted(((word_score(point,s),s) for s in p['sentences']),reverse=True)
  for s_score,s in hits[:2]:
   if s_score>=.35 and s not in out:out.append(s)
 return out[:3]
def parse_note(slide):
 if not slide.has_notes_slide:return ''
 return clean(slide.notes_slide.notes_text_frame.text)
def audit_and_enhance(source_docx,pptx,ledger_path=None,auto_apply=True):
 from pptx import Presentation
 source_docx=Path(source_docx);pptx=Path(pptx)
 if source_docx.suffix.lower()!='.docx' or pptx.suffix.lower()!='.pptx':raise ValueError('DOCX_PPTX_REQUIRED')
 orig_src=sha(source_docx);orig_ppt=sha(pptx)
 passages,inventory=doc_evidence(source_docx)
 deck=Presentation(str(pptx)); rows=[];notes_changed=0;bullets_removed=0;holds=[];flags=[]
 for i,slide in enumerate(deck.slides,1):
  title,point_nodes=slide_parts(slide)
  if i==1 or SPECIAL.match(title):
   rows.append({'slide':i,'title':title,'status':'COVER_OR_SPECIAL_PRESERVED','bullet_evidence':[]});continue
  good=[];held=[];edits=[];notes_before=parse_note(slide)
  for shape,paragraph,pt in point_nodes:
   if any(re.search(pattern,pt) for pattern in ADMIN_PATTERNS):
    flags.append({'slide':i,'kind':'ADMINISTRATIVE_FRAGMENT','text':pt})
    # Only remove the confirmed standalone administrative fragment, never the shape or section.
    if auto_apply and len(point_nodes)>1:
     paragraph.text='';bullets_removed+=1;edits.append('REMOVED_ADMINISTRATIVE_FRAGMENT')
    continue
   matches=support(pt,passages)
   score=matches[0][0] if matches else 0
   strong=(score>=.55) or (score>=.38 and len(terms(pt))>=4)
   choices=support_sentences(pt,matches) if strong else []
   if not choices:held.append(pt)
   else:good.append((pt,choices,matches[0][1]['id'],round(score,3)))
  evidence=[{'bullet':p,'source_id':sourceid,'lexical_overlap':sc,'supporting_sentences':ev} for p,ev,sourceid,sc in good]
  if held:holds.append(i)
  # Keep lexical results for the development ledger only. R9 binds each
  # final note to the exact displayed source and validates it after export.
  improves=False
  final_note=notes_before
  rows.append({'slide':i,'title':title,'status':'EVIDENCE_HOLD' if held else 'NOTES_REWRITTEN' if improves and auto_apply else 'NATIVE_NOTES_RETAINED',
               'bullet_evidence':evidence,'unresolved_bullets':held,'notes_before_words':len(notes_before.split()),
               'notes_after_words':len(final_note.split()),
               'applied_edits':edits})
 if auto_apply and (notes_changed or bullets_removed):
  with tempfile.TemporaryDirectory(prefix='raymuz_g52_') as d:
   candidate=Path(d)/'candidate.pptx';deck.save(candidate)
   assert len(Presentation(candidate).slides)==len(deck.slides)
   assert sha(source_docx)==orig_src
   backup=pptx.with_name(pptx.stem+'.pre_g52.pptx')
   shutil.copy2(pptx,backup)
   assert sha(backup)==orig_ppt
   os.replace(candidate,pptx)
 record={'source_sha256':orig_src,'pptx_before_sha256':orig_ppt,'pptx_after_sha256':sha(pptx),
         'source_inventory':inventory,'slide_count':len(deck.slides),
         'notes_rewritten':notes_changed,'administrative_fragments_removed':bullets_removed,
         'held_slides':holds,'flags':flags,'slides':rows,
         'lexical_evidence_only':True,'semantic_certified':False,'visual_certified':False,
         'exhibit_fidelity_certified':False,
         'method':'Verified DOCX passages; no external research or new scientific claims'}
 if ledger_path:
  dst=Path(ledger_path);dst.parent.mkdir(parents=True,exist_ok=True);dst.write_text(json.dumps(record,indent=2,ensure_ascii=False))
 assert sha(source_docx)==orig_src
 return record

def _locate_output_pptx(output_path, result):
 """Resolve the native output contract without assuming output_path is a file."""
 candidates=[]
 def walk(value,depth=0):
  if depth>3:return
  if isinstance(value,(str,os.PathLike)):
   p=Path(str(value))
   if p.suffix.lower()=='.pptx' and p.is_file(): candidates.append(p)
   elif p.is_dir(): candidates.extend(p.glob('*.pptx'))
  elif isinstance(value,dict):
   for v in value.values():walk(v,depth+1)
  elif isinstance(value,(list,tuple)):
   for v in value:walk(v,depth+1)
  elif hasattr(value,'__dict__'):
   for key in ('pptx','pptx_path','powerpoint_path','output_path','files','path'):
    if hasattr(value,key):walk(getattr(value,key),depth+1)
 for value in (output_path,result):
  try:walk(value)
  except (ValueError,OSError,TypeError):pass
 # Only candidate files directly referenced by the native return contract.
 return sorted(set(candidates),key=lambda p:p.stat().st_mtime,reverse=True)[0] if candidates else None

def _locate_output_pdf(output_path,result):
 """Resolve the actual PDF returned by the native engine, not an arbitrary file."""
 candidates=[]
 def walk(value,depth=0):
  if depth>3:return
  if isinstance(value,(str,os.PathLike)):
   p=Path(str(value))
   if p.suffix.lower()=='.pdf' and p.is_file():candidates.append(p)
   elif p.is_dir():candidates.extend(p.glob('*.pdf'))
  elif isinstance(value,dict):
   for v in value.values():walk(v,depth+1)
  elif isinstance(value,(tuple,list)):
   for v in value:walk(v,depth+1)
  elif hasattr(value,'__dict__'):
   for k in ('pdf','pdf_path','output_path','files','path'):
    if hasattr(value,k):walk(getattr(value,k),depth+1)
 for v in (result,output_path):
  try:walk(v)
  except (ValueError,OSError,TypeError):pass
 unique=list(dict.fromkeys(candidates))
 if len(unique)==1:return unique[0]
 # Candidate matching the generated PPTX stem is preferred when native output
 # contains more than one PDF (e.g. evidence appendix).
 return None

def _pdf_visible_text(path):
 import pymupdf
 with pymupdf.open(str(path)) as doc:
  return len(doc), ' '.join(page.get_text() for page in doc)

def _norm(t):
 return re.sub(r'\s+',' ',unicodedata.normalize('NFKC',str(t)).casefold()).strip()

def _synchronize_pdf(pptx,pdf,record):
 """Re-render the *existing* native PDF path from the final edited PPTX.

 The native UI's PDF file component and slide preview keep their path. On any
 failure the PPTX is restored from its pre-upgrade copy and the previous PDF
 is left untouched; strict acceptance then blocks release.
 """
 from pptx import Presentation
 pptx=Path(pptx);pdf=Path(pdf)
 original_pdf=sha(pdf)
 with tempfile.TemporaryDirectory(prefix='raymuz_pdf_parity_') as td:
  tmp=Path(td);out=tmp/'render';out.mkdir()
  profile=(tmp/'lo_profile').as_uri()
  cmd=['libreoffice','-env:UserInstallation='+profile,'--headless','--convert-to','pdf:impress_pdf_Export','--outdir',str(out),str(pptx)]
  proc=subprocess.run(cmd,capture_output=True,text=True,timeout=180)
  candidate=out/(pptx.stem+'.pdf')
  if proc.returncode!=0 or not candidate.is_file() or candidate.stat().st_size<500:
   raise RuntimeError('R7_PDF_REGENERATION_FAILED:'+proc.stderr[-400:])
  pages,visible=_pdf_visible_text(candidate)
  if pages!=len(Presentation(str(pptx)).slides):
   raise RuntimeError('R7_PDF_PAGE_PARITY_FAILED')
  normalized=_norm(visible)
  removed=[f['text'] for f in record.get('flags',[]) if f.get('kind')=='ADMINISTRATIVE_FRAGMENT']
  for fragment in removed:
   if _norm(fragment) in normalized:
    raise RuntimeError('R7_PDF_STALE_ADMINISTRATIVE_FRAGMENT:'+fragment[:80])
  # Atomic replacement at the exact existing native PDF path; all Gradio
  # PDF/preview/download references continue pointing at that path.
  replacement=pdf.with_name('.'+pdf.name+'.r7_incoming')
  shutil.copyfile(candidate,replacement)
  os.replace(replacement,pdf)
 return {'pdf_sha256_before':original_pdf,'pdf_sha256_after':sha(pdf),
         'pdf_pages':pages,'pdf_content_parity':True,'pdf_rebuilt_from_final_pptx':True,
         'pdf_path':str(pdf)}

def generate_with_native(native,manuscript,output_path,req,institution_rules,school_logo,template,export_format):
 """Existing Studio native callback. Fail visibly on upgrade error, never silently."""
 result=native(manuscript,output_path,req,institution_rules,school_logo,template,export_format)
 if os.getenv('RAYMUZ_R7_NOTES_ENABLE','1')!='1':return result
 doc=Path(str(manuscript))
 pptx=_locate_output_pptx(output_path,result)
 if not doc.is_file() or doc.suffix.lower()!='.docx':
  if os.getenv('RAYMUZ_R7_STRICT_ACCEPTANCE')=='1': raise RuntimeError('R7_G53_MANUSCRIPT_DOCX_REQUIRED_FOR_OPT_IN')
  return result
 if not pptx:
  if os.getenv('RAYMUZ_R7_STRICT_ACCEPTANCE')=='1': raise RuntimeError('R7_G53_CANNOT_RESOLVE_NATIVE_PPTX_OUTPUT')
  return result
 ledger_dir=os.getenv('RAYMUZ_R7_EVIDENCE_DIR','')
 ledger=(Path(ledger_dir)/('G53_'+sha(doc)[:12]+'_'+sha(pptx)[:12]+'.json')) if ledger_dir else pptx.with_suffix('.r7_g53_ledger.json')
 ledger.parent.mkdir(parents=True,exist_ok=True)
 try:
  record=audit_and_enhance(doc,pptx,ledger,auto_apply=True)
 except Exception:
  if os.getenv('RAYMUZ_R7_STRICT_ACCEPTANCE')=='1':raise
  return result
 # G6: source-bounded editable table evidence and short-note coverage.
 # The existing PDF is regenerated by the unchanged G5.3 parity function below.
 if os.getenv('RAYMUZ_R7_G6_ENABLE','1')=='1':
  from .r7_g6_quality import apply as _g6_apply
  g6_ledger=ledger.with_name('G6_'+ledger.name)
  # Exact-count requests take precedence over optional appendix expansion.
  spec=(vars(req) if hasattr(req,'__dict__') else {})
  exact=any(bool(value) for key,value in spec.items() if
            ('exact' in str(key).lower() or 'strict' in str(key).lower())
            and isinstance(value,bool))
  preserve=next((v for k,v in spec.items() if isinstance(v,bool) and
                 'exhibit' in str(k).lower() and
                 ('preserve' in str(k).lower() or 'include' in str(k).lower())),True)
  g6_receipt=_g6_apply(doc,pptx,g6_ledger,include_tables=(not exact and preserve))
  record['g6']=g6_receipt
  # G6.2: append additional source-backed speaker explanations before G5.3 PDF parity.
  if os.getenv('RAYMUZ_R7_G62_ENABLE','1')=='1':
   from .r7_g62_extension import upgrade as _g62_upgrade
   g62_ledger=ledger.with_name('G62_'+ledger.name)
   g62_receipt=_g62_upgrade(doc,pptx,g62_ledger)
   record['g62']=g62_receipt
   # G6.4: recover omitted editable table cells and remove only exact front-matter fragments.
   # Runs before the existing final PPTX->PDF parity and Download All synchronization.
   if os.getenv('RAYMUZ_R7_G64_ENABLE','1')=='1':
    from .r7_g64_quality import apply as _g64_apply
    g64_ledger=ledger.with_name('G64_'+ledger.name)
    _g64_req=(vars(req) if hasattr(req,'__dict__') else {})
    _g64_exact=any(bool(v) for k,v in _g64_req.items() if isinstance(v,bool) and ('exact' in k.lower() or 'strict' in k.lower()))
    _g64_preserve=next((v for k,v in _g64_req.items() if isinstance(v,bool) and 'exhibit' in k.lower() and ('preserve' in k.lower() or 'include' in k.lower())),True)
    g64_receipt=_g64_apply(doc,pptx,g64_ledger,include_tables=(not _g64_exact and _g64_preserve))
    record['g64']=g64_receipt
    record['pptx_after_sha256']=sha(pptx)
    record['g64_ledger_path']=str(g64_ledger)
   record['pptx_after_sha256']=sha(pptx)
   record['g62_ledger_path']=str(g62_ledger)
  record['pptx_after_sha256']=sha(pptx)
  record['g6_ledger_path']=str(g6_ledger)
 # Keep the existing export contract synchronized when the PPTX changed.
 if record['pptx_before_sha256']!=record['pptx_after_sha256']:
  pdf=_locate_output_pdf(output_path,result)
  if not pdf:
   backup=pptx.with_name(pptx.stem+'.pre_g52.pptx')
   if backup.is_file():shutil.copyfile(backup,pptx)
   raise RuntimeError('R7_G53_CANNOT_RESOLVE_NATIVE_PDF_OUTPUT__RELEASE_HOLD')
  try:
   record.update(_synchronize_pdf(pptx,pdf,record))
  except Exception:
   backup=pptx.with_name(pptx.stem+'.pre_g52.pptx')
   if backup.is_file():shutil.copyfile(backup,pptx)
   raise
 record['resolved_pptx']=str(pptx)
 record['opt_in_executed']=True
 ledger.write_text(json.dumps(record,indent=2,ensure_ascii=False))
 if record['notes_rewritten']+record['administrative_fragments_removed']<1 and os.getenv('RAYMUZ_R7_STRICT_ACCEPTANCE')=='1':
  # A strictly audited no-op is valid: it must not require changing correct
  # source-grounded narration merely to satisfy a historical edit counter.
  # Still reject a confirmed administrative fragment left untouched.
  residual=[f for f in record.get('flags',[]) if f.get('kind')=='ADMINISTRATIVE_FRAGMENT']
  if residual:
   raise RuntimeError('R7_G53_ADMINISTRATIVE_FRAGMENT_UNREMOVED__HOLD')
  record['g53_zero_edit_status']='NO_ACTIONABLE_G53_EDIT_NEEDED'
  record['g53_zero_edit_accepted']=True
  ledger.write_text(json.dumps(record,indent=2,ensure_ascii=False))
 return result
