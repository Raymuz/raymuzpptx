"""Optional Raymuz-owned sklearn specialist models (NOT Qwen adapters).
Train only on user-verified labeled examples, disjoint manuscript splits.
"""
from __future__ import annotations
import json,hashlib
from pathlib import Path

SECTION_LABELS=['background','problem','objectives','questions','literature','methodology','results','discussion','conclusion','references','other']

def load_verified_items(path,task,min_docs=8):
    rows=[json.loads(t) for t in Path(path).read_text(encoding='utf8').splitlines() if t.strip()]
    valid=[];bad=[]
    for i,r in enumerate(rows):
        reasons=[]
        for k in ('document_id','text','label','source_license','reviewer_id','reviewed_at'):
            if not r.get(k):reasons.append('missing '+k)
        if r.get('task')!=task:reasons.append('wrong task')
        if not (r.get('human_approved') is True and r.get('training_allowed') is True):reasons.append('not approved')
        if r.get('source_license') not in {'cc0-1.0','cc-by-3.0','cc-by-4.0','owned','explicit-permission'}:reasons.append('license rejected')
        if task=='section' and r.get('label') not in SECTION_LABELS:reasons.append('unknown section label')
        if task=='evidence' and r.get('label') not in (0,1,'0','1'):reasons.append('evidence label must be 0/1')
        if reasons:bad.append({'row':i,'reasons':reasons})
        else:valid.append(r)
    docs=set(x['document_id'] for x in valid)
    if len(docs)<min_docs:raise ValueError(f'Need {min_docs} independently approved manuscripts for training; got {len(docs)}; invalid {len(bad)}')
    return valid,bad

def train_specialist(dataset_path,out_dir,task='section',min_docs=8):
    from sklearn.feature_extraction.text import TfidfVectorizer
    from sklearn.linear_model import LogisticRegression
    from sklearn.pipeline import Pipeline
    from sklearn.model_selection import GroupShuffleSplit
    from sklearn.metrics import classification_report,balanced_accuracy_score
    from joblib import dump
    if task not in ('section','evidence'):raise ValueError('Unknown specialist task')
    rows,bad=load_verified_items(dataset_path,task,min_docs)
    labels=[int(r['label']) if task=='evidence' else r['label'] for r in rows]
    if len(set(labels))<2:raise ValueError('Need at least two target classes')
    groups=[r['document_id'] for r in rows]; X=[r['text'] for r in rows]
    tr,te=next(GroupShuffleSplit(n_splits=1,test_size=.25,random_state=42).split(X,labels,groups))
    if len(set(labels[i] for i in tr))<2:raise ValueError('Train split missing class diversity')
    clf=Pipeline([('tfidf',TfidfVectorizer(ngram_range=(1,2),max_features=50000,min_df=1)),('model',LogisticRegression(max_iter=1000,class_weight='balanced'))])
    clf.fit([X[i] for i in tr],[labels[i] for i in tr]);pred=clf.predict([X[i] for i in te])
    out=Path(out_dir);out.mkdir(parents=True,exist_ok=True);dump(clf,out/f'raymuz_{task}_classifier.joblib')
    metrics={'task':task,'training_documents':len(set(groups[i] for i in tr)),'heldout_documents':len(set(groups[i] for i in te)),'balanced_accuracy':float(balanced_accuracy_score([labels[i] for i in te],pred)),'class_report':classification_report([labels[i] for i in te],pred,zero_division=0,output_dict=True),'model_owned_weights':True,'qwen_required':False,'production_approved':False,'invalid_rows':len(bad)}
    (out/f'raymuz_{task}_metrics.json').write_text(json.dumps(metrics,indent=2),encoding='utf8')
    return metrics
