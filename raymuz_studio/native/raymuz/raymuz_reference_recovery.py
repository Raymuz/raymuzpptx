"""Source-faithful DOCX annotated-bibliography recovery for Raymuz.
Does not synthesize citations or assert style-manual compliance.
"""
from __future__ import annotations
import re
from pathlib import Path
from docx import Document

YEAR = re.compile(r'\((?:19|20)\d{2}[a-z]?\)')
BIB = re.compile(r'\b(?:annotated\s+bibliography|references|works\s+cited|bibliography)\b', re.I)
NEW_SECTION = re.compile(r'^\s*(?:appendix\s+[A-Z]\b|(?:\d+\.)+\s+\w+)', re.I)

def recover(docx_file):
    paragraphs = [(i, ' '.join(p.text.split())) for i,p in enumerate(Document(str(docx_file)).paragraphs)]
    start = None
    for i, text in paragraphs:
        if BIB.search(text) and (len(text) < 130 or text.lower().startswith('appendix a')):
            start = i
            break
    if start is None:
        return []
    refs=[]
    for i, text in paragraphs[start+1:]:
        if NEW_SECTION.match(text) and not BIB.search(text):
            break
        if not text: continue
        # Bibliographic records begin with an author list followed by a parenthesized year.
        # Must appear close to the beginning; annotation paragraphs discussing cited authors
        # or containing years later in prose must not be classified as bibliography records.
        year=YEAR.search(text)
        if not year or year.start()>140: continue
        author_prefix=text[:year.start()].strip()
        if not author_prefix or len(author_prefix)>140: continue
        if not re.match(r'^[A-ZÀ-Ý][A-Za-zÀ-ÿ\-\u2019\u2018]+\s*,',author_prefix): continue
        if not re.search(r'\b(?:[A-Z]\.|&|and)\b|\b[A-Z]\.',author_prefix): continue
        # Citation must contain material after year; reject prose naming authors only.
        if len(text[year.end():].strip())<18: continue
        refs.append({'paragraph_index':i,'source_heading':paragraphs[start][1],
                     'citation_text':text,'source_kind':'annotated_bibliography_entry'})
    # No claims of verification or reformatted style.
    return refs

if __name__=='__main__':
    import sys,json
    items=recover(Path(sys.argv[1]))
    print(json.dumps({'found':len(items),'references':items},indent=2,ensure_ascii=False))
