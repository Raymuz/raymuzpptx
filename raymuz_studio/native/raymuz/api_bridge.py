"""Optional Relevance-to-Raymuz API bridge, entirely disabled unless deployed.
This is a local FastAPI app, not an assertion that user's Relevance workspace is connected.
Secrets read only from environment; never stored in release artifacts.
"""
from __future__ import annotations
import os, json, re, secrets, hashlib
from pathlib import Path
from fastapi import FastAPI, UploadFile, File, Form, Header, HTTPException
from fastapi.responses import FileResponse
from .orchestrator import orchestrate
from .office import THEMES
from .registry import make_registry

MAX_UPLOAD=30*1024*1024

def make_app(workspace=None,api_key=None):
    required_key=api_key or os.getenv('RAYMUZ_BRIDGE_API_KEY','')
    if len(required_key)<24:raise RuntimeError('Provide a strong RAYMUZ_BRIDGE_API_KEY (at least 24 characters) before running an API server')
    root=Path(workspace or os.getenv('RAYMUZ_BRIDGE_WORKSPACE','/content/raymuz_api_runs')).resolve()
    root.mkdir(parents=True,exist_ok=True)
    app=FastAPI(title='Raymuz Academic PPTX Bridge',version='0.2',docs_url=None,redoc_url=None)
    def auth(token):
        supplied=token.replace('Bearer ','',1) if token and token.startswith('Bearer ') else ''
        if not secrets.compare_digest(supplied,required_key):raise HTTPException(status_code=401,detail='Unauthorized')
    @app.get('/health')
    def health():return {'status':'service_running','version':'0.2','model_trained':False,'ready_to_submit_by_default':False}
    @app.get('/v1/tools')
    def tool_names(authorization: str|None=Header(default=None)):
        auth(authorization)
        return {'local_registry':make_registry(),'original_relevance_tools_imported':False}
    @app.post('/v1/presentations')
    async def build(file: UploadFile=File(...),profile_json: str=Form('{}'),theme_id: str=Form('academic-classic'),authorization: str|None=Header(default=None)):
        auth(authorization)
        if theme_id not in THEMES:raise HTTPException(status_code=422,detail='Unknown theme')
        ext=Path(file.filename or '').suffix.lower()
        if ext not in ('.pdf','.docx'):raise HTTPException(status_code=422,detail='PDF/DOCX only')
        content=await file.read(MAX_UPLOAD+1)
        if len(content)>MAX_UPLOAD:raise HTTPException(status_code=413,detail='Manuscript exceeds 30 MiB')
        try:
            profile=json.loads(profile_json)
            if not isinstance(profile,dict):raise ValueError('Profile must be a JSON object')
        except Exception:raise HTTPException(status_code=422,detail='Invalid profile JSON')
        ident=hashlib.sha256(content+secrets.token_bytes(12)).hexdigest()[:20]
        run=root/ident;run.mkdir(parents=True,exist_ok=False)
        source=run/('source'+ext);source.write_bytes(content)
        try:
            result=orchestrate(source,run/'work',profile,theme_id=theme_id)
        except Exception as e:
            # Do not expose tracebacks or original document text to remote callers.
            raise HTTPException(status_code=422,detail='Raymuz validation/rendering failed: '+str(e)[:180])
        return {'run_id':ident,'pptx_path':f'/v1/runs/{ident}/pptx','validation':result,
                'ready_to_submit':False,'original_remote_tools_connected':False}
    @app.get('/v1/runs/{run_id}/pptx')
    def retrieve(run_id: str,authorization: str|None=Header(default=None)):
        auth(authorization)
        if not re.fullmatch(r'[0-9a-f]{20}',run_id):raise HTTPException(status_code=404,detail='Not found')
        files=list((root/run_id/'work/output').glob('*.pptx'))
        if len(files)!=1:raise HTTPException(status_code=404,detail='Not found')
        return FileResponse(files[0],filename=files[0].name,media_type='application/vnd.openxmlformats-officedocument.presentationml.presentation')
    return app

# No server starts on import. Use `uvicorn raymuz.api_bridge:app ...` only after
# setting a key and installing API requirements.
try:
    app=make_app() if os.getenv('RAYMUZ_BRIDGE_API_KEY') else None
except RuntimeError:
    app=None
