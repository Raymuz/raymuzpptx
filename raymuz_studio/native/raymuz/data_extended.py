"""Acquisition + annotation for education diagrams and research slides.
PMC collects via official NCBI APIs in data.py; network is opt-in.
Research-only/NC/ambiguous sources remain excluded from commercial training.
"""
from __future__ import annotations
import json,re,hashlib,random,datetime
from pathlib import Path
from xml.etree import ElementTree as ET
from .diagrams import diagram_training_candidate, validate_diagram
from .data import ALLOWED_LICENSES

DATA_CATALOG={
 'pmc_ccby_cc0':{'url':'https://pmc.ncbi.nlm.nih.gov/tools/developers/','kind':'peer-reviewed articles / scientific figure captions','collector':'raymuz.data.collect_pmc','status':'opt-in official API','commercial_training':'only verified article-specific CC BY/CC0 and figure rights; attribution'},
 'user_owned_academic':{'url':'local user uploads','kind':'theses + human-authored presentation pairs','collector':'raymuz.data_extended.import_owned_reviewed_pairs','status':'manual import','commercial_training':'written authorization/ownership evidence required'},
 'sciduet':{'url':'https://huggingface.co/datasets/GEM/SciDuet','kind':'real paper-slide pairs','collector':'research-only; never auto train','status':'restricted/quarantine','commercial_training':'NO: detailed metadata says research-only/noncommercial'},
 'openstax':{'url':'https://openstax.org/','kind':'education text and textbook diagrams','collector':'requires license-specific rights review','status':'restricted/quarantine','commercial_training':'NOT automatically allowed; current reuse terms include noncommercial'},
 'ai2d':{'url':'https://allenai.org/data/diagrams','kind':'science diagrams','collector':'manual licensing verification','status':'quarantine','commercial_training':'UNVERIFIED: no automated commercial training'},
 'synthetic_original':{'url':'local://raymuz_original_seed','kind':'original educational flowchart/workflow specification samples','collector':'build_original_seed','status':'included in package','commercial_training':'schema testing only until reviewer approves examples'}
}

def write_source_catalog(path):
    p=Path(path);p.parent.mkdir(parents=True,exist_ok=True)
    p.write_text(json.dumps({'schema_version':'2.0','catalog':DATA_CATALOG,'external_downloads_performed':False},indent=2),encoding='utf8')
    return p

def extract_figure_caption_candidates(xml_dir,out_jsonl):
    """Read ONLY downloaded PMC JATS files already licensed by data.collect_pmc.
    Do not infer figure image reuse rights from article license.
    """
    directory=Path(xml_dir);items=[]
    for f in sorted(directory.glob('PMC*.xml')):
        record=f.with_suffix('.json')
        if not record.exists():continue
        meta=json.loads(record.read_text(encoding='utf8'))
        if meta.get('license') not in {'cc0-1.0','cc-by-3.0','cc-by-4.0'}:continue
        root=ET.parse(str(f)).getroot()
        for j,fig in enumerate(root.findall('.//{*}fig')):
            cap=fig.find('./{*}caption')
            if cap is None:continue
            caption=' '.join(' '.join(cap.itertext()).split())
            if len(caption)<20:continue
            items.append({'document_id':meta['document_id'],'figure_id':fig.get('id') or f'{meta["document_id"]}_FIG_{j+1}',
                'caption':caption,'source_url':meta['source_url'],'source_license':meta['license'],
                'source_pmcid':meta['source_pmcid'],'figure_rights_verified':False,'asset_downloaded':False,
                'human_approved':False,'training_allowed':False,'candidate_type':'source_figure_caption',
                'warning':'Individual figures may be third-party materials; do not train on image without rights verification.'})
    p=Path(out_jsonl);p.parent.mkdir(parents=True,exist_ok=True)
    p.write_text(''.join(json.dumps(r,ensure_ascii=False)+'\n' for r in items),encoding='utf8')
    return {'caption_candidates':len(items),'output':str(p),'downloaded_image_assets':0,'approved_for_training':0}

def build_original_seed(path,examples_per_domain=6):
    """Author-created teaching concept pairs for renderer/schema tests ONLY.
    Not empirical research and never presented as human-reviewed training gold.
    """
    domains={
      'computer science': ['Input validation','Data preprocessing','Model training','Model evaluation','Deployment','Monitoring'],
      'biology': ['Observation','Question','Hypothesis','Experiment','Analysis','Conclusion'],
      'medicine': ['Define question','Search evidence','Screen studies','Appraise quality','Synthesize evidence','Report findings'],
      'economics': ['Define population','Collect data','Clean variables','Estimate model','Test assumptions','Interpret'],
      'engineering': ['Identify need','Specify requirements','Design prototype','Build prototype','Test design','Refine'],
      'education': ['Learning objective','Prior knowledge','Instruction','Practice','Assessment','Feedback'],
      'cybersecurity': ['Identify assets','Assess threats','Prioritize risks','Select controls','Test controls','Review'],
      'social science': ['Research question','Ethics review','Recruitment','Data collection','Analysis','Write-up']
    }
    kinds=['workflow','flowchart','timeline','concept-map','hierarchy','cycle']
    rows=[]
    for domain,items in domains.items():
        for k in kinds[:examples_per_domain]:
            nodes=[{'id':f'N{i+1}','kind':'start' if i==0 else ('end' if i==len(items)-1 else 'process'),'label':label} for i,label in enumerate(items)]
            edges=[{'from':f'N{i+1}','to':f'N{i+2}'} for i in range(len(items)-1)]
            if k=='cycle':edges.append({'from':f'N{len(items)}','to':'N1'})
            diagram={'type':k,'title':f'{domain.title()} — {k.title()}','mode':'illustration','nodes':nodes,'edges':edges,'source_excerpts':[],
                'disclaimer':'Generic instructional example, not a claim about a particular study.'}
            prompt=f"Create an editable {k} teaching illustration for {domain} with these explicitly supplied terms: "+', '.join(items)
            r=diagram_training_candidate(prompt,diagram)
            r['subject']=domain;r['origin']='Raymuz original synthetic concept seed';rows.append(r)
    path=Path(path);path.parent.mkdir(parents=True,exist_ok=True)
    path.write_text(''.join(json.dumps(r,ensure_ascii=False)+'\n' for r in rows),encoding='utf8')
    return {'examples':len(rows),'file':str(path),'reviewed_examples':0,'training_enabled':False}

def validate_diagram_gold(row,document=None):
    errors=[]
    for k in ('document_id','instruction','diagram_spec','source_license','reviewer_id','reviewed_at','rights_evidence'):
        if not row.get(k):errors.append('missing '+k)
    if not row.get('human_approved') or not row.get('training_allowed'):errors.append('unapproved for training')
    if row.get('source_license') not in ALLOWED_LICENSES:errors.append('license incompatible/unverified')
    doc=document or row.get('document')
    if not doc or not doc.get('sections'):errors.append('full source document sections with evidence required')
    spec=row.get('diagram_spec') or {}
    result=validate_diagram(spec,doc,allow_illustrative=bool(row.get('illustrative_diagram_approved')))
    errors+=result['errors']
    return sorted(set(errors))

def prepare_diagram_gold_splits(gold_jsonl,out_dir,min_documents=8):
    import hashlib
    rows=[json.loads(line) for line in Path(gold_jsonl).read_text(encoding='utf8').splitlines() if line.strip()]
    allowed=[];rej=[]
    for r in rows:
        errors=validate_diagram_gold(r)
        if errors:rej.append({'document_id':r.get('document_id'), 'errors':errors})
        else:allowed.append(r)
    ids=sorted({r['document_id'] for r in allowed},key=lambda x:hashlib.sha256(x.encode()).hexdigest())
    if len(ids)<min_documents:raise RuntimeError(f'Approved diagram dataset has {len(ids)} unique documents; minimum {min_documents}. Rejected={len(rej)}')
    n=len(ids);tr=set(ids[:max(1,int(.7*n))]);ev=set(ids[max(1,int(.7*n)):max(2,int(.85*n))])
    if not ev:ev={next(iter(set(ids)-tr))}
    split={'train':[r for r in allowed if r['document_id'] in tr],
           'validation':[r for r in allowed if r['document_id'] in ev],
           'test':[r for r in allowed if r['document_id'] not in tr|ev]}
    if not all(split.values()):raise RuntimeError('A train/validation/test split is empty')
    out=Path(out_dir);out.mkdir(parents=True,exist_ok=True)
    for k,rs in split.items():(out/(k+'.jsonl')).write_text(''.join(json.dumps(r,ensure_ascii=False)+'\n' for r in rs),encoding='utf8')
    report={'approved_records':len(allowed),'rejected':rej,'documents':len(ids),'split_counts':{k:len(v) for k,v in split.items()},'leakage_safe_by_document':True,'ready_for_finetuning':True}
    (out/'split_report.json').write_text(json.dumps(report,indent=2),encoding='utf8')
    return report
