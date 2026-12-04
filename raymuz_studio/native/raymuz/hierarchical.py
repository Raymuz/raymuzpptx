"""Long manuscript interface. Explicitly processes all sections before planning;
no silent first-N-characters truncation. Pluggable model callback, no automatic inference.
"""
from __future__ import annotations
import hashlib,json,re
from .core import normalize_space,split_sentences,build_rule_plan,validate_plan

def evidence_chunks(doc,chunk_size=5000,overlap=400):
    if chunk_size<1000 or overlap<0 or overlap>=chunk_size:raise ValueError('Bad chunking configuration')
    chunks=[]
    for si,section in enumerate(doc.get('sections',[])):
        text=section.get('text','')
        if not text:continue
        step=chunk_size-overlap
        for start in range(0,len(text),step):
            end=min(start+chunk_size,len(text));content=text[start:end]
            chunks.append({'chunk_id':hashlib.sha256((str(doc.get('document_id'))+str(si)+str(start)).encode()).hexdigest()[:16],
                          'section':section.get('heading','Unknown'),'section_index':si,'page':section.get('page'),
                          'start_char':start,'end_char':end,'text':content})
            if end==len(text):break
    return chunks

def make_stage_prompts(doc,chunk_size=5000):
    chunks=evidence_chunks(doc,chunk_size)
    return [{'task':'extract_evidence','chunk_id':c['chunk_id'],'section':c['section'],
             'instruction':'Return JSON with exact excerpts, research claims, source headings and section category. Do not infer missing results.',
             'chunk_text':c['text']} for c in chunks]

def process_full_manuscript(doc,extractor_llm=None,requirements=None):
    """Chunk-by-chunk map; document-level deterministic plan baseline. A model adapter
    MUST return source-backed JSON evidence. This is an audit mechanism, not a claim of
    perfect long-context reasoning.
    """
    chunks=evidence_chunks(doc);audit={'source_sections':len(doc.get('sections',[])),
          'source_characters':sum(len(s.get('text','')) for s in doc.get('sections',[])),
          'chunks_total':len(chunks),'chunks_processed':0,'failed_chunks':[],'source_excerpts':[]}
    if extractor_llm is None:
        audit['chunks_processed']=len(chunks);audit['mode']='deterministic_full_source_map'
        return build_rule_plan(doc,requirements or {}),audit
    for c in chunks:
        try:
            result=extractor_llm({'instruction':'Extract short exact manuscript evidence only. Return JSON with excerpts list.','chunk':c})
            snippets=result.get('excerpts',[])
            if not isinstance(snippets,list):raise ValueError('Missing excerpts list')
            for x in snippets:
                q=normalize_space(x)
                if q and q in normalize_space(c['text']):audit['source_excerpts'].append({'section':c['section'],'exact_excerpt':q,'chunk_id':c['chunk_id']})
                else:raise ValueError('Model claim lacks exact source support')
            audit['chunks_processed']+=1
        except Exception as e:audit['failed_chunks'].append({'chunk_id':c['chunk_id'],'error':str(e)[:200]})
    if audit['failed_chunks']:raise RuntimeError('Full manuscript was not processed: '+str(audit['failed_chunks'][:3]))
    audit['mode']='source_verified_model_map_and_deterministic_reduce'
    # Model annotations are not granted automatic authority to fabricate a full slide plan.
    return build_rule_plan(doc,requirements or {}),audit
