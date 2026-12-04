"""Executable local equivalents for tools listed by user; explicit gaps for remote-only tools.
Tool IDs retained for export/mapping, but no original Relevance definition is imported.
"""
from __future__ import annotations
import json,re
from pathlib import Path
from .registry import make_registry,require_local
from .core import ingest_manuscript,build_rule_plan,validate_plan,normalize_space
from .orchestrator import source_to_markdown,check_source_coverage,RunLedger
from .office import render_office_deck,resolve_theme
from .diagrams import validate_diagram,to_mermaid

class LocalRaymuzTools:
    def __init__(self,workspace):self.workspace=Path(workspace);self.workspace.mkdir(parents=True,exist_ok=True)
    def run(self,tool_name_or_id,**payload):
        reg=make_registry()['tools']
        found=next((t for t in reg if t['name']==tool_name_or_id or t.get('id')==tool_name_or_id),None)
        if not found:raise KeyError('Tool not found: '+str(tool_name_or_id))
        task=require_local(found['name']);log=RunLedger(self.workspace/'runs')
        log.event(found['name'],'started',local_equivalent=True)
        try:
            res=self._dispatch(task,payload)
            log.event(found['name'],'pass')
            return res
        except Exception as e:
            log.event(found['name'],'failed',error=str(e)[:300]);raise
    def _dispatch(self,task,p):
        doc=p.get('document');spec=p.get('plan');profile=p.get('profile',{})
        if task in ('normalize_manuscript','plain_text_export','markdown_export','extract_exhibits'):
            doc=doc or ingest_manuscript(p['path'],self.workspace/'extraction')
            if task=='normalize_manuscript':return doc
            if task=='plain_text_export':return '\n\n'.join(s.get('text','') for s in doc.get('sections',[]))
            if task=='markdown_export':return source_to_markdown(doc)
            return {'tables':doc.get('tables',[]),'figures':doc.get('figures',[]),'warnings':doc.get('warnings',[])}
        if task in ('academic_slide_writer','prepare_plan'):
            if not doc:raise ValueError('Document inventory required')
            return build_rule_plan(doc,profile)
        if task=='render_office_pptx':return render_office_deck(spec,doc,p['output_path'],profile,p.get('theme_id','academic-classic'))
        if task=='office_theme_and_preflight':return {'style':resolve_theme(p.get('theme_id','academic-classic')),'format_verified':False,'requires_visual_preflight':True}
        if task=='render_educational_diagram':
            graph=p['diagram_spec'];val=validate_diagram(graph,doc,allow_illustrative=p.get('illustrative_approved',False))
            if not val['valid']:raise ValueError('Diagram validation failed '+str(val['errors']))
            return {'validation':val,'mermaid_preview':to_mermaid(graph),'render_method':'editable_PPTX_shapes_in_office_renderer'}
        if task=='get_run_history':return RunLedger(self.workspace/'runs').history()
        if task=='validate_academic_and_pptx':
            if not doc or not spec:raise ValueError('Document + plan required')
            return {'plan':validate_plan(spec,doc),'coverage':check_source_coverage(spec,doc)}
        if task=='source_images_only':return {'original_exhibits':doc.get('figures',[]),'ai_images_generated':False}
        if task=='safe_json_parser':return json.loads(p['json_text'])
        if task=='citation_integrity':
            if not doc or not spec:raise ValueError('Need original document and slide plan')
            return check_source_coverage(spec,doc)
        if task=='template_import':
            template=p['path']
            if Path(template).suffix.lower()!='.pptx':raise ValueError('Convert POTX to empty PPTX in PowerPoint before importing')
            return {'approved_master_path':str(template),'ready_to_use':Path(template).is_file()}
        raise NotImplementedError(f'Task {task} has no local implementation; remote tool should not be represented as connected.')
