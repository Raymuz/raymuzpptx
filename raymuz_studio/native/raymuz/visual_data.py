"""Approved educational illustration image-caption LoRA data and opt-in SDXL runner.
Never silently trains on uploaded thesis figures; thesis image reuse may have separate rights.
The actual SDXL training logic is the version-pinned upstream Diffusers script, not duplicated here.
"""
from __future__ import annotations
import json,hashlib,shutil,subprocess,sys
from pathlib import Path
from PIL import Image

ACCEPTED={'cc0-1.0','cc-by-3.0','cc-by-4.0','owned','explicit-permission'}

def prepare_illustration_imagefolder(approved_manifest,out_dir,min_images=30):
    """metadata.jsonl has `file_name` and `text` columns understood by HF imagefolder.
    This training corpus is for NEW instructional art only, not fabricated empirical source figures.
    """
    items=[json.loads(l) for l in Path(approved_manifest).read_text(encoding='utf8').splitlines() if l.strip()]
    good=[];errors=[]
    for i,r in enumerate(items):
        problems=[]
        if r.get('rights_license') not in ACCEPTED:problems.append('unverified license')
        for k in ('image_path','caption','document_id','reviewer_id','reviewed_at','rights_evidence'):
            if not r.get(k):problems.append('missing '+k)
        if r.get('human_approved') is not True or r.get('training_allowed') is not True:problems.append('not reviewer approved')
        if r.get('image_role')!='illustrative_education_art':problems.append('not approved educational illustration source')
        path=Path(r.get('image_path') or '')
        if not path.is_file():problems.append('image path not present')
        if path.is_file():
            try:
                with Image.open(path) as img:
                    if img.width<128 or img.height<128:problems.append('image too small')
            except Exception:problems.append('invalid image')
        if problems:errors.append({'row':i,'errors':problems})
        else:good.append(r)
    if len(good)<min_images:
        raise RuntimeError(f'Only {len(good)} approved eligible training images; need {min_images}. Rejected {len(errors)}. No dataset copied.')
    out=Path(out_dir);out.mkdir(parents=True,exist_ok=True)
    manifest=[]
    for i,r in enumerate(good):
        path=Path(r['image_path']);dst=out/f'approved_edu_{i:05d}.png'
        with Image.open(path) as im:im.convert('RGB').save(dst)
        manifest.append({'file_name':dst.name,'text':r['caption']})
    (out/'metadata.jsonl').write_text(''.join(json.dumps(r,ensure_ascii=False)+'\n' for r in manifest),encoding='utf8')
    report={'approved_images':len(good),'rejected_images':len(errors),'imagefolder':str(out),
        'real_image_training_performed':False,'source_manuscript_figure_training_disabled':True}
    (out/'image_corpus_report.json').write_text(json.dumps(report,indent=2),encoding='utf8')
    return report

def run_sdxl_image_lora(training_script,dataset_dir,out_dir,base_model='stabilityai/stable-diffusion-xl-base-1.0',
                        max_steps=300,resolution=768,authorized=False,dry_run=True):
    """Explicit adapter to a LOCAL, inspected upstream diffusers training script.
    By default returns a command plan with no weight download. GPU/rights checks on run.
    """
    script=Path(training_script)
    if not script.is_file():raise FileNotFoundError('Provide a locally reviewed diffusers train_text_to_image_lora_sdxl.py script')
    data=Path(dataset_dir)
    if not (data/'metadata.jsonl').exists() or not (data/'image_corpus_report.json').exists():raise RuntimeError('Missing approved imagefolder + report')
    report=json.loads((data/'image_corpus_report.json').read_text(encoding='utf8'))
    if report.get('approved_images',0)<30:raise RuntimeError('Insufficient rights-approved image examples')
    cmd=['accelerate','launch',str(script),'--pretrained_model_name_or_path',base_model,
         '--train_data_dir',str(data),'--caption_column','text','--resolution',str(resolution),
         '--train_batch_size','1','--gradient_accumulation_steps','4','--max_train_steps',str(max_steps),
         '--learning_rate','0.0001','--lr_scheduler','constant','--lr_warmup_steps','0',
         '--mixed_precision','fp16','--seed','42','--output_dir',str(out_dir),'--report_to','none']
    if dry_run:return {'executed':False,'command':cmd,'warning':'Image-model weights not downloaded or trained; validate licensing, script version and sufficient CUDA VRAM.'}
    if not authorized:raise PermissionError('Explicit authorization required to train image LoRA')
    import torch
    if not torch.cuda.is_available():raise RuntimeError('CUDA not available; no image fine-tuning performed')
    if torch.cuda.get_device_properties(0).total_memory < 18*1024**3:
        raise RuntimeError('Minimum 18 GB VRAM gate for this SDXL configuration; use a higher-memory GPU or separately tune parameters')
    subprocess.run(cmd,check=True)
    return {'executed':True,'output_dir':str(out_dir),'requires_independent_quality_evaluation':True}
