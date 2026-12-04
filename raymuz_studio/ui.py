"""The existing native Raymuz Academic Presentation Studio hosted beside NLL.
No model installation and no Relevance AI handoff.
"""
from __future__ import annotations
import os, sys
from pathlib import Path


def create_raymuz_ui():
    native_root = Path(__file__).resolve().parent / 'native'
    if not (native_root / 'raymuz' / 'studio_ui.py').is_file():
        raise RuntimeError('Raymuz native engine missing. Stage the verified V4.2 source first.')
    if str(native_root) not in sys.path:
        sys.path.insert(0,str(native_root))
    from raymuz.studio_ui import create_studio_ui
    workspace = Path(os.environ.get('RAYMUZ_WORKSPACE', '/tmp/raymuz_studio_runs'))
    workspace.mkdir(parents=True,exist_ok=True)
    return create_studio_ui(workspace=str(workspace))
