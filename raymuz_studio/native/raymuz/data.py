"""Rights-filtered PMC ingestion, research-only SciDuet loading, and reviewed gold splits."""
from __future__ import annotations
import hashlib,json,re,time
from pathlib import Path
from typing import Any
import requests
from xml.etree import ElementTree as ET
from .core import normalize_space, build_rule_plan, validate_plan

ES_URL='https://eutils.ncbi.nlm.nih.gov/entrez/eutils/esearch.fcgi'
OAI_URL='https://pmc.ncbi.nlm.nih.gov/api/oai/v1/mh/'
USER_AGENT='RaymuzAcademicDatasetResearch/0.1 (follow NCBI API policies)'
ALLOWED_LICENSES={'cc0-1.0','cc-by-4.0','cc-by-3.0','owned','explicit-permission'}


def _request(url, params, email):
    h={'User-Agent':USER_AGENT+' '+email,'Accept-Encoding':'gzip, deflate'}
    for attempt in range(3):
        try:
            r=requests.get(url,params=params,headers=h,timeout=50)
            r.raise_for_status(); return r.content
        except requests.RequestException:
            if attempt==2: raise
            time.sleep(2**attempt)
    raise RuntimeError('unreachable')

def _text(node):
    return normalize_space(' '.join(node.itertext())) if node is not None else ''

def license_from_article(article):
    """Conservative: allow explicit CC0 or CC BY only; rejects NC/ND and ambiguous permissions."""
    for node in article.findall('.//{*}license'):
        info=' '.join([str(x) for x in node.attrib.values()])+' '+_text(node)
        lower=info.lower()
        if 'creativecommons.org/publicdomain/zero/1.0' in lower:
            return 'cc0-1.0',info
        match=re.search(r'creativecommons\.org/licenses/by/(3\.0|4\.0)',lower)
        if match and not any(x in lower for x in ('by-nc','by-nd','by-sa','noncommercial','no derivatives')):
            return 'cc-by-'+match.group(1),info
    return 'unverified','License requires manual checking'

def _parse_pmc_record(xmlbytes, pmcid):
    root=ET.fromstring(xmlbytes)
    error=root.find('.//{*}error')
    if error is not None: raise RuntimeError('PMC OAI returned error: '+_text(error))
    article=root.find('.//{*}article')
    if article is None: raise RuntimeError(f'No full-text JATS article available for PMC{pmcid}')
    lic,license_info=license_from_article(article)
    front=article.find('./{*}front/{*}article-meta')
    title=_text(front.find('./{*}title-group/{*}article-title')) if front is not None else ''
    abst=front.find('./{*}abstract') if front is not None else None
    sections=[]
    if abst is not None: sections.append({'heading':'Abstract','text':_text(abst),'page':None})
    body=article.find('./{*}body')
    if body is not None:
        for sec in body.findall('.//{*}sec'):
            head=_text(sec.find('./{*}title')) or 'Unnamed section'
            # Only direct children; nested subsections become their own sections.
            paras=[_text(c) for c in sec if c.tag.rsplit('}',1)[-1] in ('p','list','disp-quote')]
            paragraphs=' '.join(x for x in paras if x)
            if paragraphs: sections.append({'heading':head,'text':paragraphs,'page':None})
    return {'document_id':f'PMC{pmcid}','source_name':f'PMC{pmcid}.xml',
            'source_url':f'https://pmc.ncbi.nlm.nih.gov/articles/PMC{pmcid}/',
            'title':title,'sections':sections,'tables':[],'figures':[],
            'license':lic,'license_evidence':license_info,'source_pmcid':f'PMC{pmcid}'}

def collect_pmc(max_articles=12,email='',search_query='research methods results',out_dir='raymuz_pmc',sleep=0.55):
    """Download limited CC-BY full-text samples via official ESearch+OAI only.

    The collector is purposefully small; PMC policy caps OAI at 3 requests/second.
    Does not download article-associated images or third-party figures.
    """
    if '@' not in email: raise ValueError('Provide an actual contact email for NCBI API access')
    if not 1<=max_articles<=50: raise ValueError('Start with 1 to 50 articles')
    out=Path(out_dir);out.mkdir(parents=True,exist_ok=True)
    payload=_request(ES_URL,{'db':'pmc','term':f'cc by license[filter] AND ({search_query})',
                             'retmax':min(100,max_articles*5),'retmode':'json','tool':'raymuz-academic'},email)
    ids=json.loads(payload).get('esearchresult',{}).get('idlist',[])
    written=[]; rejects=[]
    for ident in ids:
        if len(written)>=max_articles:break
        time.sleep(sleep)
        try:
            xml=_request(OAI_URL,{'verb':'GetRecord','identifier':f'oai:pubmedcentral.nih.gov:{ident}',
                                      'metadataPrefix':'pmc'},email)
            record=_parse_pmc_record(xml,ident)
            if record['license'] not in {'cc0-1.0','cc-by-3.0','cc-by-4.0'}:
                rejects.append({'pmcid':ident,'reason':'License not conservatively verified'});continue
            if len(record['sections'])<3:
                rejects.append({'pmcid':ident,'reason':'Insufficient article sections'});continue
            (out/f'PMC{ident}.xml').write_bytes(xml)
            (out/f'PMC{ident}.json').write_text(json.dumps(record,indent=2,ensure_ascii=False),encoding='utf8')
            written.append(record)
        except Exception as exc:
            rejects.append({'pmcid':ident,'reason':str(exc)[:170]})
    manifest={'source':'PMC official OAI-PMH','license_policy':'CC0 and CC-BY 3.0/4.0 only',
              'commercial_training_eligibility':'conditional on each article license + attribution',
              'records':[{'id':r['document_id'],'license':r['license'],'url':r['source_url']} for r in written],
              'rejected':rejects}
    (out/'manifest.json').write_text(json.dumps(manifest,indent=2),encoding='utf8')
    return written,manifest

def load_sciduet_research_only(output_dir, allow_research_download=False):
    """Archive research data only; NEVER merge into commercial train gold automatically."""
    if not allow_research_download:
        return {'downloaded':False,'reason':'Research-only flag not enabled; rights clearance required.'}
    from huggingface_hub import hf_hub_download
    out=Path(output_dir);out.mkdir(parents=True,exist_ok=True)
    paths=[]
    for name in ('train.json','validation.json','test.json'):
        source=hf_hub_download(repo_id='GEM/SciDuet', repo_type='dataset',filename=name)
        target=out/name;target.write_bytes(Path(source).read_bytes());paths.append(str(target))
    manifest={'dataset':'GEM/SciDuet','commercial_training_allowed':False,
              'license_status':'CONFLICTING metadata; research-only/restricted per detailed GEM card',
              'training_approved':False, 'files':paths,
              'source':'https://huggingface.co/datasets/GEM/SciDuet'}
    (out/'RESEARCH_ONLY_manifest.json').write_text(json.dumps(manifest,indent=2),encoding='utf8')
    return manifest

def create_review_candidates(pmc_records, path, kind='article', max_chars=None):
    """Silver *candidates*; NOT safe for supervised training until human-approved."""
    out=Path(path);out.parent.mkdir(parents=True,exist_ok=True);written=0
    with out.open('w',encoding='utf8') as fh:
        for item in pmc_records:
            plan=build_rule_plan(item,{'kind':kind,'title':item.get('title','')})
            manuscript='\n'.join(f"[{s['heading']}] {s['text']}" for s in item['sections'])
            if max_chars is not None and len(manuscript)>max_chars:
                raise ValueError('Manuscript exceeds max_chars; refusing silent truncation. Use full text or hierarchical section-wise examples.')
            record={'document_id':item['document_id'], 'manuscript_text':manuscript,
                    'requirements':{'kind':kind,'max_slides':18,'minutes':15},
                    'slide_spec':{'slides':plan['slides']},
                    'source_license':item['license'],'source_url':item['source_url'],
                    'license_evidence':item['license_evidence'],
                    'human_approved':False,'reviewer_id':'','reviewed_at':'',
                    'training_allowed':False,'provenance':'PMC extraction + rule-based silver candidate'}
            fh.write(json.dumps(record,ensure_ascii=False)+'\n');written+=1
    return written

def _read_jsonl(path):
    with open(path,encoding='utf8') as fh:
        for line in fh:
            if line.strip():yield json.loads(line)

def validate_gold_item(x):
    reasons=[]
    if not x.get('document_id'): reasons.append('document_id absent')
    if not x.get('manuscript_text'): reasons.append('manuscript_text absent')
    if not x.get('slide_spec',{}).get('slides'): reasons.append('slide_spec.slides absent')
    if x.get('source_license','').lower() not in ALLOWED_LICENSES:
        reasons.append('source license not approved by conservative allowlist')
    if not x.get('human_approved') or not x.get('training_allowed'):
        reasons.append('human_approved and training_allowed must both be true')
    if not x.get('reviewer_id') or not x.get('reviewed_at'):
        reasons.append('reviewer identity/date missing')
    if not x.get('source_url') and not x.get('ownership_evidence'):
        reasons.append('source URL/ownership evidence missing')
    manuscript=normalize_space(x.get('manuscript_text',''))
    for i,sl in enumerate(x.get('slide_spec',{}).get('slides',[]),1):
        if not sl.get('title') or not sl.get('bullets') or not sl.get('speaker_notes'):
            reasons.append(f'slide {i} missing title/bullets/notes')
        from .speaker_notes import is_instructional
        if is_instructional(sl.get('speaker_notes','')):
            reasons.append(f'slide {i} speaker notes contain presenter instructions, not a read-aloud narrative')
        for c in sl.get('citations',[]):
            quote=normalize_space(c.get('exact_excerpt',''))
            if not quote or quote not in manuscript:
                reasons.append(f'slide {i} evidence excerpt absent from supplied text')
    return reasons

def prepare_gold_splits(approved_path,output_dir,min_documents=10):
    path=Path(approved_path)
    if not path.exists(): raise FileNotFoundError(f'No reviewed gold file at {path}; cannot train.')
    raw=list(_read_jsonl(path));valid=[];rejected=[]
    for item in raw:
        problems=validate_gold_item(item)
        if problems: rejected.append({'document_id':item.get('document_id'),'problems':problems})
        else: valid.append(item)
    documents=sorted({x['document_id'] for x in valid},key=lambda v:hashlib.sha256(v.encode()).hexdigest())
    if len(documents)<min_documents:
        raise RuntimeError(f'Only {len(documents)} distinct approved documents; at least {min_documents} required. {len(rejected)} rejected records. No training performed.')
    n=len(documents);train_ids=set(documents[:max(1,int(n*.7))])
    dev_ids=set(documents[max(1,int(n*.7)):max(2,int(n*.85))]);test_ids=set(documents)-train_ids-dev_ids
    if not dev_ids or not test_ids: raise RuntimeError('Too few documents for leakage-safe splits')
    out=Path(output_dir);out.mkdir(parents=True,exist_ok=True)
    split_counts={}
    for key, ids in [('train',train_ids),('validation',dev_ids),('test',test_ids)]:
        subset=[v for v in valid if v['document_id'] in ids]
        with (out/f'{key}.jsonl').open('w',encoding='utf8') as f:
            for v in subset:f.write(json.dumps(v,ensure_ascii=False)+'\n')
        split_counts[key]={'documents':len(ids),'examples':len(subset)}
    report={'splits':split_counts,'rejected':rejected,'document_ids_disjoint':True,
            'gold_examples':len(valid),'review_required':False,
            'note':'Split at manuscript identity level; protected test set must not be used for prompt tuning.'}
    (out/'split_report.json').write_text(json.dumps(report,indent=2),encoding='utf8')
    return report

SYSTEM_PROMPT=('You are an academic slide-content planner. Output ONLY JSON with a slides array. '
               'Each slide requires title, short bullets, speaker_notes, and citations with exact_excerpt. '
               'Use only evidence present in the supplied manuscript; never invent numerical findings. '
               'Speaker notes must be a presenter-readable, natural first-person or academic narration, not directions to the presenter. ' 
               'Never write Explain, Introduce, Verify, Review, timing instructions, or QA warnings inside speaker_notes. ' 
               'Keep every factual statement supported by the source; do not invent filler to meet presentation duration. ' 
               'Do not create design instructions, decorative pictures or unsupported references.')

def training_messages(record):
    input_text=(f"Presentation requirements: {json.dumps(record['requirements'],ensure_ascii=False)}\n"
                f"Manuscript text:\n{record['manuscript_text']}\n"
                'Produce a concise source-grounded JSON presentation plan.')
    return {'prompt':[{'role':'system','content':SYSTEM_PROMPT},{'role':'user','content':input_text}],
            'completion':[{'role':'assistant','content':json.dumps(record['slide_spec'],ensure_ascii=False)}]}
