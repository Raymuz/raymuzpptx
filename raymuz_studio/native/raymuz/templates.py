"""Safely load user-provided institution PPTX/POTX masters (no macros)."""
from __future__ import annotations
from pathlib import Path
import zipfile

def prepare_empty_template(upload_path,output_directory):
    if not upload_path:return ''
    src=Path(upload_path)
    if src.suffix.lower() not in {'.pptx','.potx'}:
        raise ValueError('Institution templates must be .pptx or .potx (macro-enabled formats rejected)')
    if not src.is_file() or src.stat().st_size>40*1024*1024:
        raise ValueError('Template missing or larger than 40 MB')
    if not zipfile.is_zipfile(src):raise ValueError('Template is not valid Office Open XML')
    dest=Path(output_directory);dest.mkdir(parents=True,exist_ok=True)
    dst=dest/'institution_master.pptx'
    with zipfile.ZipFile(src,'r') as z:
        info=z.infolist()
        if len(info)>2000 or sum(i.file_size for i in info)>300*1024*1024:
            raise ValueError('Unsafe or exceptionally large template archive')
        if any('vbaproject' in i.filename.lower() for i in info):
            raise ValueError('Macro-enabled institution template is unsupported')
        with zipfile.ZipFile(dst,'w',zipfile.ZIP_DEFLATED) as out:
            for item in info:
                raw=z.read(item.filename)
                if item.filename=='[Content_Types].xml':
                    raw=raw.replace(b'application/vnd.openxmlformats-officedocument.presentationml.template.main+xml',
                                    b'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml')
                out.writestr(item,raw)
    from pptx import Presentation
    prs=Presentation(str(dst))
    if prs.slides:raise ValueError('Uploaded university template must contain no existing slides; use an empty master file.')
    return str(dst)
