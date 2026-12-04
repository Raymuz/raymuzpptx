"""Optional Qwen baseline/LoRA; explicitly disabled unless user enables and GPU present."""
from __future__ import annotations
import json,re,hashlib,random
from pathlib import Path
from .data import SYSTEM_PROMPT, _read_jsonl,training_messages

MODEL_OPTIONS={
    'cpu_or_tiny_gpu':'Qwen/Qwen3-0.6B',
    'recommended_gpu':'Qwen/Qwen3-1.7B',
    'higher_gpu':'Qwen/Qwen3-4B-Instruct-2507',
}

def read_json_object(s):
    s=s.strip()
    s=re.sub(r'^```(?:json)?\s*|\s*```$', '', s)
    p=s.find('{'); q=s.rfind('}')
    if p<0 or q<p: raise ValueError('No JSON object produced')
    obj=json.loads(s[p:q+1])
    if not isinstance(obj,dict) or not isinstance(obj.get('slides'),list):
        raise ValueError('Output must contain {"slides": [...]}')
    return obj

def load_baseline(model_id='Qwen/Qwen3-0.6B'):
    import torch
    from transformers import AutoModelForCausalLM, AutoTokenizer
    tokenizer=AutoTokenizer.from_pretrained(model_id,trust_remote_code=False)
    config={'torch_dtype':'auto','low_cpu_mem_usage':True}
    if torch.cuda.is_available(): config['device_map']='auto'
    model=AutoModelForCausalLM.from_pretrained(model_id,**config)
    model.eval()
    return model,tokenizer

def generate_plan(model, tokenizer, manuscript_text, requirements=None,max_input_chars=10000,max_new_tokens=900):
    import torch
    requirements=requirements or {'kind':'article','max_slides':12,'minutes':10}
    user=(f'Requirements: {json.dumps(requirements,ensure_ascii=False)}\n'
          f'Manuscript evidence:\n{manuscript_text[:max_input_chars]}\n'
          'Return JSON only, with slide title, bullets, citations and speaker_notes. '
          'speaker_notes must be a natural word-for-word spoken narrative, never presenter directions or QA/timing reminders.')
    messages=[{'role':'system','content':SYSTEM_PROMPT},{'role':'user','content':user}]
    ids=tokenizer.apply_chat_template(messages,tokenize=True,add_generation_prompt=True,
                                     enable_thinking=False,return_tensors='pt')
    device=next(model.parameters()).device
    ids=ids.to(device)
    with torch.no_grad():
        result=model.generate(ids,max_new_tokens=max_new_tokens,do_sample=True,
                              temperature=.7,top_p=.8,top_k=20,
                              pad_token_id=tokenizer.eos_token_id)
    raw=tokenizer.decode(result[0,ids.shape[-1]:],skip_special_tokens=True)
    try:
        parsed=read_json_object(raw); return {'parsed':parsed,'raw':raw,'json_valid':True}
    except (ValueError,json.JSONDecodeError) as exc:
        return {'parsed':None,'raw':raw,'json_valid':False,'error':str(exc)}

def assess_output(result,record):
    parsed=result.get('parsed')
    if parsed is None:return {'json_valid':False,'citation_accuracy':0.,'notes_coverage':0.,'within_limit':False}
    slides=parsed.get('slides',[]);src=' '.join(record.get('manuscript_text','').split())
    cited=[c for slide in slides for c in slide.get('citations',[]) if isinstance(c,dict)]
    support=[(bool(c.get('exact_excerpt')) and ' '.join(str(c['exact_excerpt']).split()) in src) for c in cited]
    from .speaker_notes import is_instructional
    num_notes=sum(bool(sl.get('speaker_notes')) for sl in slides)
    read_aloud=sum(bool(sl.get('speaker_notes')) and not is_instructional(sl.get('speaker_notes')) for sl in slides)
    return {'json_valid':True,
            'citation_accuracy':(sum(support)/len(support) if support else 0.),
            'notes_coverage':(num_notes/len(slides) if slides else 0.),
            'read_aloud_notes_rate':(read_aloud/len(slides) if slides else 0.),
            'within_limit':len(slides)<=int(record.get('requirements',{}).get('max_slides',15)),
            'generated_slides':len(slides),
            'citation_count':len(cited),
            'warning':'Only checks citations explicitly supplied; human factual review remains required.'}

def train_lora(approved_splits_dir,output_dir,model_id='Qwen/Qwen3-0.6B',
               epochs=1,steps=None,max_seq_length=2048):
    """GPU only. No network or train call happens until explicitly invoked."""
    import torch
    if not torch.cuda.is_available():
        raise RuntimeError('CUDA GPU unavailable; no fine-tuning performed. Use Colab GPU runtime.')
    if not 1<=int(epochs)<=6: raise ValueError('epochs must be between 1 and 6')
    from transformers import (AutoModelForCausalLM,AutoTokenizer,BitsAndBytesConfig)
    from datasets import Dataset
    from trl import SFTConfig,SFTTrainer
    from peft import LoraConfig
    base=Path(approved_splits_dir)
    train_recs=list(_read_jsonl(base/'train.jsonl'))
    dev_recs=list(_read_jsonl(base/'validation.jsonl'))
    if not train_recs or not dev_recs: raise RuntimeError('Approved train/validation splits required')
    # Refuse records whose review status has been changed after split creation.
    from .data import validate_gold_item
    allrecs=train_recs+dev_recs
    bad=[r.get('document_id') for r in allrecs if validate_gold_item(r)]
    if bad: raise RuntimeError('Unapproved/restricted training examples detected: '+str(bad[:8]))
    tokenizer=AutoTokenizer.from_pretrained(model_id,trust_remote_code=False)
    # Proactively avoid truncating JSON completions / source evidence.
    permitted=[]; dev_permitted=[]
    for source,dest in ((train_recs,permitted),(dev_recs,dev_permitted)):
        for r in source:
            ex=training_messages(r)
            prompt=tokenizer.apply_chat_template(ex['prompt'],tokenize=False,
                                                 enable_thinking=False,add_generation_prompt=True)
            completion=ex['completion'][0]['content']
            full_completion=completion+(tokenizer.eos_token or '')
            num_tokens=len(tokenizer(prompt+full_completion,add_special_tokens=False)['input_ids'])
            if num_tokens<=max_seq_length-16:
                dest.append({'prompt':prompt, 'completion':full_completion})
    if len(permitted)<5 or len(dev_permitted)<1:
        raise RuntimeError('Insufficient gold examples fit the selected max_seq_length; chunk by evidence or raise sequence budget. No training.')
    quant=BitsAndBytesConfig(load_in_4bit=True,bnb_4bit_quant_type='nf4',
                            bnb_4bit_use_double_quant=True,
                            bnb_4bit_compute_dtype=torch.bfloat16 if torch.cuda.is_bf16_supported() else torch.float16)
    model=AutoModelForCausalLM.from_pretrained(model_id,device_map='auto',
                                            quantization_config=quant,trust_remote_code=False)
    config=SFTConfig(output_dir=str(output_dir),num_train_epochs=float(epochs),
                     learning_rate=1e-4,per_device_train_batch_size=1,
                     per_device_eval_batch_size=1,gradient_accumulation_steps=8,
                     gradient_checkpointing=True,gradient_checkpointing_kwargs={'use_reentrant':False},
                     logging_steps=5,save_strategy='epoch',eval_strategy='epoch',
                     max_length=max_seq_length,completion_only_loss=True,
                     packing=False,report_to='none',seed=42,
                     bf16=torch.cuda.is_bf16_supported(),fp16=not torch.cuda.is_bf16_supported())
    if steps:config.max_steps=int(steps)
    lora=LoraConfig(r=8,lora_alpha=16,lora_dropout=.05,bias='none',
                    target_modules='all-linear',task_type='CAUSAL_LM')
    trainer=SFTTrainer(model=model,args=config,train_dataset=Dataset.from_list(permitted),
                       eval_dataset=Dataset.from_list(dev_permitted),peft_config=lora,
                       processing_class=tokenizer)
    result=trainer.train()
    adapter_dir=Path(output_dir)/'final_adapter'; adapter_dir.mkdir(parents=True,exist_ok=True)
    trainer.save_model(str(adapter_dir));tokenizer.save_pretrained(str(adapter_dir))
    report={'model_id':model_id,'epochs':epochs, 'max_seq_length':max_seq_length,
            'train_examples':len(permitted),'dev_examples':len(dev_permitted),
            'skipped_overlength_train':len(train_recs)-len(permitted),
            'skipped_overlength_dev':len(dev_recs)-len(dev_permitted),
            'metrics':{k:float(v) for k,v in result.metrics.items() if isinstance(v,(float,int))},
            'adapter_path':str(adapter_dir),'training_completed':True,
            'test_set_touched':False}
    (Path(output_dir)/'train_report.json').write_text(json.dumps(report,indent=2),encoding='utf8')
    return report
