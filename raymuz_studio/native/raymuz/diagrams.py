"""Auditable educational diagrams: optional LLM outputs JSON specification;
rendering always deterministic, editable native PowerPoint shapes.
No fabricated source results or anatomy/scientific figures.
"""
from __future__ import annotations
import json, re, math, hashlib
from pathlib import Path
from html import escape

TYPES={'flowchart','workflow','concept-map','hierarchy','cycle','timeline','comparison'}
NODE_KINDS={'process','start','end','decision','input','output','concept'}

def validate_diagram(spec,document=None, allow_illustrative=False):
    errors=[]
    if spec.get('type') not in TYPES:errors.append('unsupported diagram type')
    nodes=spec.get('nodes',[]);edges=spec.get('edges',[])
    if not 2<=len(nodes)<=18:errors.append('diagram must have 2–18 nodes')
    ids=[n.get('id') for n in nodes]
    if any(not i or not re.fullmatch(r'[A-Za-z][A-Za-z0-9_-]{0,30}',str(i)) for i in ids) or len(set(ids))!=len(ids):errors.append('invalid/duplicate node IDs')
    if any(not n.get('label') or len(n['label'])>95 for n in nodes):errors.append('empty or long node labels')
    if len(edges)>36:errors.append('too many edges')
    for e in edges:
        if e.get('from') not in ids or e.get('to') not in ids:errors.append('edge references unknown node')
        if e.get('from')==e.get('to'):errors.append('self-loop not supported')
    illustrated=spec.get('mode')=='illustration'
    if illustrated and not allow_illustrative:errors.append('illustrative diagram requires explicit approval')
    if not illustrated:
        excerpts=list(spec.get('source_excerpts',[]))
        if not excerpts:errors.append('evidence-based diagram must contain source_excerpts')
        if document is None:errors.append('document needed for source evidence verification')
        else:
            full=' '.join(' '.join(s.get('text','').split()) for s in document.get('sections',[]))
            for ex in excerpts:
                ex=' '.join(str(ex).split())
                if len(ex)<12 or ex not in full:errors.append('unverifiable source excerpt')
            for e in edges:
                cited=e.get('evidence_excerpt')
                if not cited or ' '.join(str(cited).split()) not in full:errors.append('edge missing verifiable evidence')
    return {'valid':not errors,'errors':sorted(set(errors)),'nodes':len(nodes),'edges':len(edges),'illustrative':illustrated}

def _positions(spec,box):
    x,y,w,h=box; nodes=spec['nodes'];n=len(nodes);ty=spec.get('type','flowchart')
    out={}
    if ty=='cycle':
        rad=min(w*.34,h*.32)
        for i,node in enumerate(nodes):
            ang=2*math.pi*i/n-math.pi/2
            out[node['id']]=(x+w/2+rad*math.cos(ang), y+h/2+rad*math.sin(ang))
    elif ty=='comparison':
        for i,node in enumerate(nodes):out[node['id']]=(x+w*(.25 if i%2==0 else .75),y+h*(.18+(i//2+0.5)/(math.ceil(n/2)+.2)*.76))
    elif ty=='timeline':
        for i,node in enumerate(nodes):out[node['id']]=(x+w*(i+.5)/n,y+h/2)
    else:
        cols=2 if n>5 else 1; rows=math.ceil(n/cols)
        for i,node in enumerate(nodes):out[node['id']]=(x+w*((i%cols)+.5)/cols, y+h*(i//cols+.5)/rows)
    return out

def draw_diagram(slide,spec,theme,box=(1,1.5,11.3,5)):
    from pptx.util import Inches, Pt
    from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    from pptx.dml.color import RGBColor
    if not spec.get('nodes'):raise ValueError('Diagram has no nodes')
    # Rendering accepts already validated specs; enforce structure even for standalone usage.
    for n in spec['nodes']:
        if not n.get('id') or not n.get('label'):raise ValueError('Invalid diagram node')
    positions=_positions(spec,box);n=len(spec['nodes']);nodew=min(2.75,max(1.25,box[2]/(2 if n>5 else 1)*.57))
    if spec.get('type')=='timeline':nodew=min(2.1,box[2]/n*.82)
    nodeh=.68 if n>8 else .82
    def rgb(val):return RGBColor.from_string(val.upper())
    # Connectors are shapes underneath node bodies.
    for e in spec.get('edges',[]):
        a,b=positions.get(e.get('from')),positions.get(e.get('to'))
        if not a or not b:raise ValueError('Unknown diagram endpoint')
        conn=slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,Inches(a[0]),Inches(a[1]),Inches(b[0]),Inches(b[1]))
        conn.line.color.rgb=rgb(theme['accent']);conn.line.width=Pt(2)
    for node in spec['nodes']:
        cx,cy=positions[node['id']];kind=node.get('kind','process')
        shape=MSO_SHAPE.DIAMOND if kind=='decision' else (MSO_SHAPE.ROUNDED_RECTANGLE if kind in ('start','end') else MSO_SHAPE.RECTANGLE)
        obj=slide.shapes.add_shape(shape,Inches(cx-nodew/2),Inches(cy-nodeh/2),Inches(nodew),Inches(nodeh))
        obj.fill.solid();obj.fill.fore_color.rgb=rgb(theme['panel']);obj.line.color.rgb=rgb(theme['primary']);obj.line.width=Pt(1.5)
        frame=obj.text_frame;frame.clear();frame.word_wrap=True;frame.margin_left=Inches(.13);frame.margin_right=Inches(.13);frame.vertical_anchor=MSO_ANCHOR.MIDDLE
        p=frame.paragraphs[0];p.text=node['label'];p.alignment=PP_ALIGN.CENTER;p.font.name=theme['body_font'];p.font.size=Pt(11 if n>8 else 14);p.font.color.rgb=rgb(theme['ink'])
    return {'nodes_rendered':len(spec['nodes']),'edges_rendered':len(spec.get('edges',[])),'editable':True}

def to_mermaid(spec):
    errors=validate_diagram(spec,allow_illustrative=True) if spec.get('mode')=='illustration' else []
    # Called for preview only; source evidence is checked in orchestrator.
    lines=['flowchart TD' if spec.get('type')!='timeline' else 'flowchart LR']
    for n in spec.get('nodes',[]):
        label=str(n.get('label','')).replace('"',"'").replace('[','(').replace(']',')')
        if n.get('kind')=='decision':lines.append(f"  {n['id']}{{\"{label}\"}}")
        else:lines.append(f"  {n['id']}[\"{label}\"]")
    for e in spec.get('edges',[]):
        label=re.sub(r'[^a-zA-Z0-9 _-]','',str(e.get('label','')))[:30]
        lines.append(f"  {e['from']} -->{('|'+label+'|') if label else ''} {e['to']}")
    return '\n'.join(lines)+'\n'

def diagram_training_candidate(prompt,spec,source_type='original-synthetic'):
    return {'task':'educational_diagram_specification','instruction':prompt,'diagram_spec':spec,'source_type':source_type,
            'human_approved':False,'training_allowed':False,'rights_verified':source_type=='original-synthetic',
            'note':'Original synthetic format example. Requires reviewer sign-off before model training.'}
