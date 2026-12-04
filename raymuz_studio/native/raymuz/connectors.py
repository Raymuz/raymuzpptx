"""Explicit, consent-gated external integration contracts. No secrets in files."""
from __future__ import annotations
import json,os
from pathlib import Path

class RemoteNotConfigured(RuntimeError):pass

class RelevanceConnector:
    def __init__(self,endpoint=None,api_key_env='RAYMUZ_RELEVANCE_API_KEY'):
        self.endpoint=endpoint or os.getenv('RAYMUZ_RELEVANCE_ENDPOINT','')
        self.key=os.getenv(api_key_env,'')
    def configured(self):return bool(self.endpoint and self.key)
    def submit(self,payload,authorized=False):
        if not authorized:raise PermissionError('Explicit user approval required before external manuscript transfer')
        if not self.configured():raise RemoteNotConfigured('Relevance endpoint/key missing; original tools are NOT connected')
        if not self.endpoint.startswith('https://'):raise ValueError('HTTPS endpoint required')
        import requests
        r=requests.post(self.endpoint,json=payload,headers={'Authorization':f'Bearer {self.key}'},timeout=60)
        r.raise_for_status();return r.json()

class GoogleSlidesConnector:
    def __init__(self,credentials=None):self.credentials=credentials
    def create(self,pptx_path,authorized=False):
        if not authorized:raise PermissionError('Explicit Google Drive import approval required')
        if not self.credentials:raise RemoteNotConfigured('Google Drive OAuth is not configured; Google Slides export not performed')
        raise NotImplementedError('Use official Google Drive import API with existing authorized account and file mapping; not yet wired')

def export_relevance_handoff(output_dir):
    from .registry import make_registry
    from .orchestrator import ROLE_PROMPTS
    out=Path(output_dir);out.mkdir(parents=True,exist_ok=True)
    result={'version':'raymuz-2.0','remote_connected':False,'remote_tools_imported':False,
        'orchestrator_endpoint_contract':{'input':{'manuscript_uri':'str','profile':'object','theme_id':'str','approved':'boolean'},
                                         'output':{'pptx_uri':'str','validation_report':'object','run_id':'str'}},
        'tool_registry':make_registry(),'roles':ROLE_PROMPTS}
    p=out/'relevance_handoff.json';p.write_text(json.dumps(result,indent=2),encoding='utf8');return p
