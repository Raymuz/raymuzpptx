"""Train optional Qwen LoRA to output editable *diagram JSON*, not AI raster art.
Requires verified labeled diagrams; checks GPU availability. Does not run automatically.
"""
from __future__ import annotations
import json
from pathlib import Path

SYSTEM_PROMPT='You create a structured editable academic diagram specification only. Return valid JSON matching the Raymuz diagram schema. No invented scientific processes, statistics, participants, citations or results. Every research relationship must match a source excerpt. No raster image outputs.'

def diagram_training_messages(record):
    source=record.get('document',{})
    sections='\n'.join(f"[{s.get('heading')}] {s.get('text')}" for s in source.get('sections',[]))
    prompt=record['instruction']+'\nVerified manuscript evidence:\n'+sections
    completion=json.dumps(record['diagram_spec'],ensure_ascii=False,separators=(',',':'))
    return {'prompt':[{'role':'system','content':SYSTEM_PROMPT},{'role':'user','content':prompt}],
            'completion':[{'role':'assistant','content':completion}]}

def train_diagram_lora(split_dir,out_dir,model_id='Qwen/Qwen3-0.6B',epochs=1,max_length=4096,max_steps=None):
    import torch
    if not torch.cuda.is_available():raise RuntimeError('Diagram LoRA requires a CUDA GPU; no training executed')
    from transformers import AutoTokenizer,AutoModelForCausalLM,BitsAndBytesConfig
    from datasets import Dataset
    from peft import LoraConfig
    from trl import SFTConfig,SFTTrainer
    from .data_extended import validate_diagram_gold
    base=Path(split_dir);train=[json.loads(x) for x in (base/'train.jsonl').read_text().splitlines() if x.strip()]
    dev=[json.loads(x) for x in (base/'validation.jsonl').read_text().splitlines() if x.strip()]
    for r in train+dev:
        errors=validate_diagram_gold(r)
        if errors:raise RuntimeError('Unapproved diagram training record '+str(errors))
    tok=AutoTokenizer.from_pretrained(model_id,trust_remote_code=False)
    def prepare(rows):
        examples=[]
        for r in rows:
            m=diagram_training_messages(r)
            if not hasattr(tok,'apply_chat_template'):raise RuntimeError('Tokenizer has no chat template')
            prompt=tok.apply_chat_template(m['prompt'],tokenize=False,add_generation_prompt=True,enable_thinking=False)
            output=m['completion'][0]['content']+(tok.eos_token or '')
            length=len(tok(prompt+output,add_special_tokens=False)['input_ids'])
            if length <= max_length-16:examples.append({'prompt':prompt,'completion':output})
        return examples
    tt=prepare(train);dd=prepare(dev)
    if len(tt)<5 or len(dd)<1:raise RuntimeError('Not enough verified examples fit max_length; adjust section chunking or collect gold')
    dtype=torch.bfloat16 if torch.cuda.is_bf16_supported() else torch.float16
    cfg=BitsAndBytesConfig(load_in_4bit=True,bnb_4bit_quant_type='nf4',bnb_4bit_use_double_quant=True,bnb_4bit_compute_dtype=dtype)
    model=AutoModelForCausalLM.from_pretrained(model_id,quantization_config=cfg,device_map='auto',trust_remote_code=False)
    args=SFTConfig(output_dir=str(out_dir),num_train_epochs=float(epochs),learning_rate=1e-4,per_device_train_batch_size=1,
        per_device_eval_batch_size=1,gradient_accumulation_steps=8,gradient_checkpointing=True,
        eval_strategy='epoch',save_strategy='epoch',logging_steps=5,report_to='none',
        completion_only_loss=True,packing=False,max_length=max_length,
        bf16=torch.cuda.is_bf16_supported(),fp16=not torch.cuda.is_bf16_supported(),seed=42)
    if max_steps is not None:args.max_steps=int(max_steps)
    peft=LoraConfig(r=8,lora_alpha=16,lora_dropout=.05,task_type='CAUSAL_LM',target_modules='all-linear')
    trainer=SFTTrainer(model=model,args=args,train_dataset=Dataset.from_list(tt),eval_dataset=Dataset.from_list(dd),peft_config=peft,processing_class=tok)
    result=trainer.train()
    target=Path(out_dir)/'diagram_adapter';trainer.save_model(str(target));tok.save_pretrained(str(target))
    report={'trained':True,'base_model':model_id,'training_examples':len(tt),'validation_examples':len(dd),
        'skipped_training_overlength':len(train)-len(tt),'saved_adapter':str(target),'not_trained_image_diffusion_model':True,
        'evaluation_metrics':result.metrics,'heldout_test_untouched':True}
    Path(out_dir).mkdir(parents=True,exist_ok=True);(Path(out_dir)/'diagram_train_report.json').write_text(json.dumps(report,indent=2,default=str))
    return report

def generate_validated_diagram(model,tokenizer,instruction,document,max_new_tokens=900):
    """Inference adapter: model proposes a graph; independent evidence gate approves.
    Model weights must have been explicitly loaded or fine-tuned by caller.
    """
    from .diagrams import validate_diagram
    import torch
    user=instruction+'\nSOURCE SECTIONS:\n'+'\n'.join(f"[{s.get('heading')}] {s.get('text')}" for s in document.get('sections',[]))
    conversation=[{'role':'system','content':SYSTEM_PROMPT},{'role':'user','content':user}]
    inputs=tokenizer.apply_chat_template(conversation,tokenize=True,add_generation_prompt=True,enable_thinking=False,return_tensors='pt')
    device=next(model.parameters()).device
    with torch.no_grad():
        output=model.generate(inputs.to(device),max_new_tokens=max_new_tokens,do_sample=False,pad_token_id=tokenizer.eos_token_id)
    raw=tokenizer.decode(output[0,inputs.shape[-1]:],skip_special_tokens=True)
    try:
        from .modeling import read_json_object
        spec=read_json_object(raw)
        validation=validate_diagram(spec,document,allow_illustrative=False)
    except Exception as exc:return {'approved':False,'errors':[str(exc)],'raw':raw,'diagram_spec':None}
    return {'approved':validation['valid'],'errors':validation['errors'],'diagram_spec':spec if validation['valid'] else None,'raw':raw}
