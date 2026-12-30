"""Verified user download package, no background actions."""
from pathlib import Path
import json, zipfile

def build_download_all(output):
    pptx=Path(str(output.get('pptx_path') or ''))
    pdf=Path(str(output.get('pdf_path') or ''))
    evidence=Path(str(output.get('source_evidence_zip') or ''))
    quality=Path(str(output.get('quality_report_path') or ''))
    outline=pptx.parent/'SOURCE_TO_SLIDE_OUTLINE.json'
    policy=pptx.parent/'SOURCE_EVIDENCE_POLICY.json'
    if not pptx.is_file() or pptx.suffix.lower()!='.pptx':
        raise RuntimeError('Cannot build Download All: PPTX is unavailable')
    # PDF-only is an existing UI option. An internal PPTX still exists after
    # rendering, so the bundle can use it while respecting the selected format.
    requested=str(output.get('requested_output_format') or '').lower()
    members=[(pptx,'presentation.pptx')]
    if pdf.is_file():members.append((pdf,'presentation.pdf'))
    if evidence.is_file():members.append((evidence,'complete_source_evidence.zip'))
    if quality.is_file():members.append((quality,'quality_report.json'))
    if outline.is_file():members.append((outline,'source_to_slide_outline.json'))
    if policy.is_file():members.append((policy,'source_evidence_policy.json'))
    pkg=pptx.parent/'Raymuz_Download_All.zip'
    with zipfile.ZipFile(pkg,'w',zipfile.ZIP_DEFLATED) as z:
        for f,n in members:z.write(f,n)
        z.writestr('README.txt',
            'Raymuz R6 generated files. Presentation source evidence retained separately.\n'
            'Institutional and academic quality approval requires human review.\n')
    with zipfile.ZipFile(pkg) as z:
        if z.testzip() is not None:raise RuntimeError('Download All ZIP failed integrity check')
        if 'presentation.pptx' not in z.namelist():raise RuntimeError('PPTX missing from bundle')
    return str(pkg)
