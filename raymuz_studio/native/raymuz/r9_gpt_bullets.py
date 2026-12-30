"""Non-generative optional passage ordering. Model never supplies manuscript wording."""
from __future__ import annotations
import copy,json,os,re

def norm(s):return re.sub(r"\s+"," ",str(s or "")).strip()

def validate_response(original_slides,selections):
    if len(selections)!=len(original_slides):raise ValueError("MODEL_SLIDE_COUNT_MISMATCH")
    result=copy.deepcopy(original_slides)
    for s,ids in zip(result,selections):
        b=s.get("bullets",[]); c=s.get("citations",[])
        if not isinstance(ids,list) or len(ids)!=len(b) or any(type(x) is not int for x in ids) or sorted(ids)!=list(range(len(b))):
            raise ValueError("MODEL_PASSAGE_ID_PERMUTATION_INVALID")
        s["bullets"]=[b[i] for i in ids]
        if len(c)==len(b):s["citations"]=[c[i] for i in ids]
        elif ids!=list(range(len(b))):raise ValueError("UNCITED_ORDER_IMMUTABLE")
    return result

def copyedit_plan(doc,profile,prompts,client=None):
    from .planning import plan_for_request
    base=plan_for_request(doc,profile); result=copy.deepcopy(base)
    real=client is None; receipts=[]; advisories=[]
    model=os.getenv("RAYMUZ_PRESENTATION_MODEL") or "gpt-6.3-astra"
    try:
        if client is None:
            if not os.getenv("OPENAI_API_KEY"):raise RuntimeError("EXTERNAL_MODEL_UNAVAILABLE")
            from openai import OpenAI
            client=OpenAI(timeout=75,max_retries=1)
        # Only reorder exact, independently attributed passage IDs. In complete mode,
        # preserve source paragraph order and all existing wording. Planning already uses the approved intelligence outline.
        indices=[i for i,s in enumerate(base["slides"]) if s.get("layout")=="bullets" and not s.get("r9_reference_slide") and len(s.get("citations",[]))==len(s.get("bullets",[])) and len(s.get("bullets",[]))>1]
        if profile.get("complete_source_mode"):indices=[]
        for start in range(0,len(indices),5):
            pos=indices[start:start+5]; group=[base["slides"][i] for i in pos]
            payload=[{"slide":i,"passages":[{"id":j,"text":t} for j,t in enumerate(s["bullets"])]} for i,s in zip(pos,group)]
            try:
                resp=client.responses.create(model=model,input="Return JSON object orders: one array of integer passage IDs per slide, each ID exactly once. Do not write manuscript content. Keep qualifications together.\n"+json.dumps(payload,ensure_ascii=False),text={"format":{"type":"json_object"}})
                chosen=validate_response(group,json.loads(resp.output_text)["orders"])
                for i,s in zip(pos,chosen):result["slides"][i]=s
                receipts.append({"batch_start":start,"api_response_id":str(getattr(resp,"id","")),"source_slides":len(pos),"verified":bool(real and getattr(resp,"id",None))})
            except Exception as e:advisories.append({"batch_start":start,"reason":type(e).__name__,"fallback":"ORIGINAL_PASSAGES_UNCHANGED"})
    except Exception as e:advisories.append({"reason":type(e).__name__,"fallback":"ORIGINAL_PASSAGES_UNCHANGED"})
    verified=sum(x["verified"] for x in receipts)
    result["model_execution"]={"requested":True,"real_api_verified":bool(verified),"verified_response_count":verified,"batches":receipts,"advisories":advisories,"content_source":"original_passage_ids","complete_mode_source_order_preserved":bool(profile.get("complete_source_mode"))}
    result["generation_method"]="source_passage_ordering"
    return result
