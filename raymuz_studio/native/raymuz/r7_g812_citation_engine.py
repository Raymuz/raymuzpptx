"""G8.12.16 source-bibliography and final-slide citation engine.

Never invent bibliography entries. Only replace author-year references when
unambiguously mapped to the original manuscript's bibliography. IEEE numbering
is source-bound; publisher/CSL compliance remains uncertified without metadata.
"""
from __future__ import annotations
import hashlib,re
from pathlib import Path

REFERENCE_HEAD=re.compile(r'^\s*(references?|bibliography|works cited)\b',re.I)
YEAR=re.compile(r'\b(?:19|20)\d{2}[a-z]?\b',re.I)
IN_TEXT=re.compile(r'\b([A-Z][A-Za-zÀ-ÿ\-]+)(?:\s+et\s+al\.)?\s*\(\s*((?:19|20)\d{2}[a-z]?)\s*\)|\b([A-Z][A-Za-zÀ-ÿ\-]+)(?:\s+et\s+al\.)?\s*,\s*((?:19|20)\d{2}[a-z]?)',re.I)


def records(source):
    from .raymuz_reference_recovery import recover
    if Path(source).suffix.lower()!='.docx':return []
    return recover(source)


def _source_key(text):
    match=YEAR.search(text)
    if not match:return None
    first=re.match(r'^\s*([A-ZÀ-Ý][\wÀ-ÿ\-\u2019]+)',text)
    if not first:return None
    return (first.group(1).casefold(),match.group(0).lower())


def _slide_title(slide):
    return next((s.text.strip() for s in slide.shapes if s.has_text_frame and s.text.strip()),'')


def _remove_slide(pres,index):
    node=pres.slides._sldIdLst[index];pres.slides._sldIdLst.remove(node);pres.part.drop_rel(node.rId)


def _insert_before(pres,index):
    node=pres.slides._sldIdLst[-1];pres.slides._sldIdLst.remove(node);pres.slides._sldIdLst.insert(index,node)


# Match only explicit author-year citations, never bare years or unrelated prose.
PAREN_CITE=re.compile(r"\(\s*([^()]{3,280}?)\s*\)")
AUTHOR_YEAR=re.compile(
    r"^\s*([A-ZÀ-Ý][\wÀ-ÿ’\-]+)"
    r"(?:\s*,?\s*et\s+al\.?|(?:\s*,?\s*(?:&|and)\s*[A-ZÀ-Ý][\wÀ-ÿ’\-]+)|(?:\s*,\s*[A-ZÀ-Ý][\wÀ-ÿ’\-]+))*"
    r"\s*,?\s*((?:19|20)\d{2}[a-z]?)\s*$", re.I)
NARRATIVE_CITE=re.compile(
    r"\b([A-ZÀ-Ý][\wÀ-ÿ’\-]+(?:\s+(?:et\s+al\.?|&\s*[A-ZÀ-Ý][\wÀ-ÿ’\-]+))?)"
    r"\s*\(\s*((?:19|20)\d{2}[a-z]?)\s*\)",re.I)


# Match only explicit author-year citations, never bare years or unrelated prose.
PAREN_CITE=re.compile(r"\(\s*([^()]{3,280}?)\s*\)")
AUTHOR_YEAR=re.compile(
    r"^\s*([A-ZÀ-Ý][\wÀ-ÿ’\-]+)"
    r"(?:\s*,?\s*et\s+al\.?|(?:\s*,?\s*(?:&|and)\s*[A-ZÀ-Ý][\wÀ-ÿ’\-]+)|(?:\s*,\s*[A-ZÀ-Ý][\wÀ-ÿ’\-]+))*"
    r"\s*,?\s*((?:19|20)\d{2}[a-z]?)\s*$", re.I)
NARRATIVE_CITE=re.compile(
    r"\b([A-ZÀ-Ý][\wÀ-ÿ’\-]+(?:\s+(?:et\s+al\.?|&\s*[A-ZÀ-Ý][\wÀ-ÿ’\-]+))?)"
    r"\s*\(\s*((?:19|20)\d{2}[a-z]?)\s*\)",re.I)


def _line_break_citations(value,key_map,unmatched,matched=None,slide_number=None):
    """Source-bound conversion. A mixed group is left intact unless ALL citations resolve."""
    matched=matched if matched is not None else []
    def report(surname,year,kind):
        key=(surname.casefold(),year.lower())
        ids=key_map.get(key,[])
        if len(ids)!=1:
            unmatched.add(f'{surname} {year}')
            return None
        return ids[0]

    def parenthetical(m):
        inner=m.group(1)
        if not YEAR.search(inner):return m.group(0)
        parts=[p.strip() for p in inner.split(';')]
        extracted=[]
        for part in parts:
            candidate=AUTHOR_YEAR.fullmatch(part)
            if candidate is None:return m.group(0)
            name,year=candidate.groups()
            extracted.append((name,year,report(name,year,'parenthetical')))
        if not all(item[2] is not None for item in extracted):return m.group(0)
        for name,year,n in extracted: matched.append({'slide':slide_number,'author':name,'year':year,'reference':n,'type':'parenthetical'})
        return '['+', '.join(str(n) for _,_,n in extracted)+']'

    converted=PAREN_CITE.sub(parenthetical,value)
    def narrative(m):
        name,year=m.group(1),m.group(2)
        surname=name.split()[0]
        n=report(surname,year,'narrative')
        if n is None:return m.group(0)
        matched.append({'slide':slide_number,'author':surname,'year':year,'reference':n,'type':'narrative'})
        return name+f' [{n}]'
    converted=NARRATIVE_CITE.sub(narrative,converted)
    return converted


def _replace_preserving_primary_run(par,text):
    if par.text==text:return
    runs=list(par.runs)
    if not runs:
        par.text=text;return
    # Preserve the first run's font settings and paragraph layout; overwrite
    # only literal text and remove residual text fragments.
    runs[0].text=text
    for r in runs[1:]:r.text=''


def _write_reference_slides(pres,entries):
    from pptx.util import Inches,Pt
    from pptx.dml.color import RGBColor
    original_reference_nodes=[pres.slides._sldIdLst[i] for i,s in enumerate(pres.slides)
                              if REFERENCE_HEAD.match(_slide_title(s))]
    first_ref=min((i for i,s in enumerate(pres.slides) if REFERENCE_HEAD.match(_slide_title(s))),default=None)
    # IMPORTANT: keep old slide parts alive while new slides are allocated.
    # python-pptx uses part number allocation based on existing slide count;
    # deleting first can reuse a part name and corrupt the ZIP.
    pos=first_ref if first_ref is not None else next((i for i,s in enumerate(pres.slides)
        if re.search(r'(?i)\bq\s*&\s*a\b|thank you',_slide_title(s))),len(pres.slides))
    new_nodes=[]
    new=[]
    for start in range(0,len(entries),2):
        batch=entries[start:start+2]
        slide=pres.slides.add_slide(pres.slide_layouts[6]);new_nodes.append(pres.slides._sldIdLst[-1])
        slide.background.fill.solid();slide.background.fill.fore_color.rgb=RGBColor(255,255,255)
        head=slide.shapes.add_textbox(Inches(.7),Inches(.35),pres.slide_width-Inches(1.4),Inches(.65));head.text='References'
        for p in head.text_frame.paragraphs:
            for r in p.runs:r.font.size=Pt(28);r.font.bold=True;r.font.color.rgb=RGBColor(21,45,75)
        content=slide.shapes.add_textbox(Inches(.8),Inches(1.25),pres.slide_width-Inches(1.6),pres.slide_height-Inches(1.6))
        tf=content.text_frame;tf.word_wrap=True
        for offset,(n,item) in enumerate(batch):
            par=tf.paragraphs[0] if offset==0 else tf.add_paragraph()
            # Preserve the full source record, only add IEEE numeric labels.
            par.text=f'[{n}] {item["citation_text"]}'
            par.space_after=Pt(20)
            for r in par.runs:r.font.size=Pt(15);r.font.color.rgb=RGBColor(27,48,77)
        slide.notes_slide.notes_text_frame.text='Original manuscript bibliography entries '+', '.join(str(n) for n,_ in batch)+'.'
        new.append(len(new_nodes))
    for node in original_reference_nodes:
        pres.slides._sldIdLst.remove(node);pres.part.drop_rel(node.rId)
    seq=pres.slides._sldIdLst
    pos=min(pos,len(seq)-len(new_nodes))
    for node in new_nodes:
        seq.remove(node);seq.insert(pos,node);pos+=1
    return new


def _source_paragraphs_for_proof(source):
    """Read literal source paragraphs; never infer or repair citation identity."""
    import zipfile
    from lxml import etree
    if Path(source).suffix.lower() != '.docx':
        return []
    ns={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
    with zipfile.ZipFile(source) as archive:
        root=etree.fromstring(archive.read('word/document.xml'))
    return [''.join(p.xpath('.//w:t/text()', namespaces=ns))
            for p in root.xpath('//w:p', namespaces=ns)]


def _normalized(value):
    return re.sub(r'\s+', ' ', value.replace('\u00a0',' ')).strip()


def _citation_source_witness(fragment, source_paragraphs):
    """Only accept malformed citations when literally malformed in the source."""
    fragment=_normalized(fragment)
    for index,original in enumerate(source_paragraphs):
        plain=_normalized(original)
        pos=plain.find('('+fragment)
        if pos < 0:
            continue
        after=plain[pos+1+len(fragment):]
        # If source immediately closes the citation, generation lost the ')'.
        if re.match(r'^\s*\)', after):
            continue
        return {'paragraph_index':index,
                'source_paragraph_sha256':hashlib.sha256(original.encode('utf-8')).hexdigest(),
                'fragment':fragment,
                'source_excerpt':plain[max(0,pos-45):pos+len(fragment)+70]}
    return None


def _audit_citation_fragments(pres,source):
    """Distinguish split text boxes, true generated loss and flawed source DOCX.

    No punctuation or bibliography is fabricated. A document-origin flaw
    remains visible in the slide, with an auditable original-text receipt.
    """
    source_paragraphs=_source_paragraphs_for_proof(source)
    truncated=[];source_malformed=[];cross=[]
    for number,slide in enumerate(pres.slides,1):
        if REFERENCE_HEAD.match(_slide_title(slide)):
            continue
        texts=[sh.text for sh in slide.shapes if sh.has_text_frame and sh.text.strip()]
        for idx,content in enumerate(texts):
            for line in content.splitlines():
                if '(' not in line:
                    continue
                # Check the tail after the final opening parenthesis: this
                # avoids accidentally consuming a complete earlier citation.
                tail=line.rsplit('(',1)[-1].strip()
                if ')' in tail or not YEAR.search(tail) or not re.search(r'[A-Za-zÀ-ÿ]',tail):
                    continue
                # A closing citation token may be in the following text box.
                # Only a short, plausible continuation qualifies.
                following=next((t.strip() for t in texts[idx+1:] if t.strip()),'')
                            # More conservative: accept a next box that *starts* with a
                # year + closing parenthesis, or the missing ')' alone.
                if re.match(r'^\s*(?:(?:19|20)\d{2}[a-z]?\s*)?\)',following):
                    cross.append({'slide':number,'fragment':tail[:260],
                                  'continuation':following[:60]})
                    continue
                witness=_citation_source_witness(tail,source_paragraphs)
                if witness:
                    source_malformed.append({'slide':number,**witness})
                else:
                    truncated.append({'slide':number,'fragment':tail[:260],
                                      'reason':'NO_EXACT_MALFORMED_SOURCE_WITNESS'})
    return {'unexplained_truncations':truncated,
            'source_malformed':source_malformed,
            'cross_textbox_citations':cross}


def rebuild(pres,source,style='IEEE'):
    source=Path(source)
    items=records(source)
    result={'style':style,'source_records':len(items),'reference_slides':[],
            'claim_replacements':0,'mapped_citations':[],'converted_citations':[],'unmatched_citation_locations':[],'issues':[],
            'compliance_certified':False,'source_claim_validation_certified':False}
    if not items:
        result['issues'].append('NO_VERIFIED_SOURCE_BIBLIOGRAPHY');return result
    if str(style).upper()!='IEEE':
        result['issues'].append('STYLE_NOT_SUPPORTED_FOR_AUTOMATIC_IEEE_CONVERSION');return result
    mapped={};duplicates=set()
    for n,item in enumerate(items,1):
        key=_source_key(item['citation_text'])
        if key:
            mapped.setdefault(key,[]).append(n)
            if len(mapped[key])>1:duplicates.add(key)
    unmatched=set()
    for slide_no,sl in enumerate(pres.slides,1):
        if REFERENCE_HEAD.match(_slide_title(sl)):continue
        title=_slide_title(sl)
        if re.match(r'(?i)^(thank you|questions|q\s*&\s*a)$',title):continue
        for sh in sl.shapes:
            if not sh.has_text_frame:continue
            for par in sh.text_frame.paragraphs:
                old=par.text
                before=set(unmatched)
                new=_line_break_citations(old,mapped,unmatched,result['converted_citations'],slide_no)
                for item in sorted(unmatched-before):
                    result['unmatched_citation_locations'].append({'slide':slide_no,'citation':item,'paragraph_excerpt':old[:350]})
                if old!=new:
                    _replace_preserving_primary_run(par,new)
                    result['claim_replacements']+=1
    # Detect source citations split over multiple PowerPoint paragraphs, where
    # a paragraph-local replacement would otherwise silently overlook them.
    for slide_no,sl in enumerate(pres.slides,1):
        if REFERENCE_HEAD.match(_slide_title(sl)):continue
        for sh in sl.shapes:
            if not sh.has_text_frame:continue
            paragraphs=[p.text for p in sh.text_frame.paragraphs]
            joined=' '.join(paragraphs)
            for group in PAREN_CITE.finditer(joined):
                if not YEAR.search(group.group(1)):continue
                for part in group.group(1).split(';'):
                    a=AUTHOR_YEAR.fullmatch(part.strip())
                    if a:
                        name,year=a.groups()
                        key=(name.casefold(),year.lower())
                        if len(mapped.get(key,[]))!=1:
                            unmatched.add(f'{name} {year}')
                            if not any(x['slide']==slide_no and x['citation']==f'{name} {year}' for x in result['unmatched_citation_locations']):
                                result['unmatched_citation_locations'].append({'slide':slide_no,'citation':f'{name} {year}','paragraph_excerpt':group.group(0)[:350]})
    result['unmatched_citation_locations'].sort(key=lambda x:(x['slide'],x['citation']))
    # Source-aware structural audit across text boxes. A citation spanning two
    # boxes is not a truncated citation; a malformed original source is a
    # source-quality warning, not evidence of generated alteration.
    fragment_audit=_audit_citation_fragments(pres,source)
    result['truncated_citation_fragments']=fragment_audit['unexplained_truncations']
    result['source_malformed_citation_fragments']=fragment_audit['source_malformed']
    result['cross_textbox_citations']=fragment_audit['cross_textbox_citations']
    if result['truncated_citation_fragments']:
        result['issues'].append('TRUNCATED_OR_INCOMPLETE_SOURCE_CITATIONS')
    if result['source_malformed_citation_fragments']:
        result['issues'].append('ORIGINAL_MANUSCRIPT_MALFORMED_CITATION__REVIEW_REQUIRED')

    result['reference_slides']=_write_reference_slides(pres,list(enumerate(items,1)))
    result['source_reference_hashes']=[hashlib.sha256(x['citation_text'].encode()).hexdigest() for x in items]
    result['mapped_citations']=[{'surname':k[0],'year':k[1],'source_reference':v[0]}
                                for k,v in sorted(mapped.items()) if len(v)==1]
    result['unmatched_author_year']=sorted(unmatched)
    if duplicates:result['issues'].append('AMBIGUOUS_BIBLIOGRAPHY_KEYS')
    if unmatched:result['issues'].append('UNRESOLVED_SOURCE_CITATIONS__BIBLIOGRAPHY_REQUIRED')
    result['reference_slides']=[i+1 for i,s in enumerate(pres.slides) if REFERENCE_HEAD.match(_slide_title(s))]
    for n,item in enumerate(items,1):
        content=' '.join(sh.text for i in result['reference_slides'] for sh in pres.slides[i-1].shapes if sh.has_text_frame)
        if f'[{n}] {item["citation_text"]}' not in content:
            result['issues'].append(f'REFERENCE_{n}_NOT_REPRODUCED')
    result['numeric_citation_format_applied']=True
    result['all_source_citations_mapped']=not bool(unmatched) and not bool(duplicates) and not bool(result['truncated_citation_fragments']) and not bool(result['source_malformed_citation_fragments'])
    result['issues'].append('EXPERT_SOURCE_CLAIM_AND_IEEE_STYLE_REVIEW_REQUIRED')
    return result



# G8.12.25: final-deck citation evidence; NEVER synthesizes bibliography details.
_NUMERIC = re.compile(r'(?<!\w)\[([1-9]\d*(?:\s*[,;–-]\s*[1-9]\d*)*)\]')


def _source_witness_for_key(source, surname, year):
    """Require literal surname/year presence in source BODY (not bibliography)."""
    paragraphs=_source_paragraphs_for_proof(source)
    starts=[i for i,t in enumerate(paragraphs) if re.match(r'^\s*(?:annotated\s+bibliography|references?|works\s+cited|bibliography)\s*$',t,re.I)]
    body=paragraphs[:starts[0]] if starts else paragraphs
    pat=re.compile(r'(?<![A-Za-zÀ-ÿ])'+re.escape(surname)+r'(?![A-Za-zÀ-ÿ])',re.I)
    yr=re.compile(r'(?<!\d)'+re.escape(year)+r'(?!\d)',re.I)
    for i,line in enumerate(body):
        if pat.search(line) and yr.search(line):
            return {'source_paragraph_index':i,'source_paragraph_sha256':hashlib.sha256(line.encode()).hexdigest()}
    return None


def _reference_text(pres):
    """Find final reference slide shapes, retaining source entry text verbatim."""
    return [(i+1,' '.join(s.text for s in slide.shapes if s.has_text_frame))
            for i,slide in enumerate(pres.slides) if REFERENCE_HEAD.match(_slide_title(slide))]


def audit(pres,source,style='IEEE'):
    """Read-only final PPTX (or in-memory presentation) audit, not a stock HOLD."""
    from pptx import Presentation
    if isinstance(pres,(str,Path)):pres=Presentation(str(pres))
    source=Path(source);items=records(source);refs=_reference_text(pres)
    findings={'style':style,'source_records':len(items),'reference_slides':[n for n,_ in refs],
              'source_reference_hashes':[hashlib.sha256(x['citation_text'].encode()).hexdigest() for x in items],
              'reference_entry_checks':[],'numeric_citations':[],'invalid_numeric_citations':[],
              'unconverted_source_citations':[],'source_malformed_citation_fragments':[],
              'cross_textbox_citations':[],'unexplained_truncations':[],
              'certified_source_claims':False,'compliance_certified':False,'issues':[]}
    all_reference_content=' '.join(t for _,t in refs)
    for n,item in enumerate(items,1):
        exact=f'[{n}] {item["citation_text"]}'
        is_present=exact in all_reference_content
        findings['reference_entry_checks'].append({'reference_number':n,'source_paragraph_index':item.get('paragraph_index'),
                    'source_sha256':hashlib.sha256(item['citation_text'].encode()).hexdigest(),
                    'reproduced_exactly':is_present})
        if not is_present:findings['issues'].append(f'SOURCE_REFERENCE_{n}_MISSING_OR_ALTERED')
    for slide_no,slide in enumerate(pres.slides,1):
        if REFERENCE_HEAD.match(_slide_title(slide)):continue
        if re.match(r'(?i)^\s*(?:equation|mathematical expression|source equation)\s*\d+\b',_slide_title(slide)):continue
        texts=[sh.text for sh in slide.shapes if sh.has_text_frame]
        for text in texts:
            for m in _NUMERIC.finditer(text):
                # Only bounded references [1], [1, 2] — never treat [2026] as proof.
                nums=[int(x) for x in re.findall(r'\d+',m.group(1))]
                for num in nums:
                    rec={'slide':slide_no,'number':num,'token':m.group(0)}
                    if num<=len(items):findings['numeric_citations'].append(rec)
                    else:findings['invalid_numeric_citations'].append(rec)
            # Report remaining author-year citations, not generic parenthetical years.
            for m in PAREN_CITE.finditer(text):
                for part in m.group(1).split(';'):
                    a=AUTHOR_YEAR.fullmatch(part.strip())
                    if a:
                        surname,year=a.groups()
                        findings['unconverted_source_citations'].append({'slide':slide_no,'author':surname,'year':year,
                           'source_body_witness':_source_witness_for_key(source,surname,year)})
            for m in NARRATIVE_CITE.finditer(text):
                surname=m.group(1).split()[0];year=m.group(2)
                findings['unconverted_source_citations'].append({'slide':slide_no,'author':surname,'year':year,
                   'source_body_witness':_source_witness_for_key(source,surname,year)})
    fragments=_audit_citation_fragments(pres,source)
    findings['source_malformed_citation_fragments']=fragments['source_malformed']
    findings['cross_textbox_citations']=fragments['cross_textbox_citations']
    findings['unexplained_truncations']=fragments['unexplained_truncations']
    if findings['invalid_numeric_citations']:findings['issues'].append('NUMERIC_REFERENCE_OUTSIDE_VERIFIED_BIBLIOGRAPHY')
    if findings['unexplained_truncations']:findings['issues'].append('GENERATED_CITATION_TRUNCATION')
    if findings['unconverted_source_citations']:findings['issues'].append('UNCONVERTED_AUTHOR_YEAR_CITATIONS')
    if findings['source_malformed_citation_fragments']:findings['issues'].append('ORIGINAL_SOURCE_MALFORMED_CITATION')
    if not items:findings['issues'].append('NO_VERIFIED_SOURCE_BIBLIOGRAPHY')
    if str(style).upper()!='IEEE':findings['issues'].append('STYLE_NOT_AUTOMATICALLY_CERTIFIED')
    # Academic claim verification is beyond typography: never claim it automatically.
    findings['structural_citation_integrity_pass']=not any(x in findings['issues'] for x in (
        'GENERATED_CITATION_TRUNCATION','NUMERIC_REFERENCE_OUTSIDE_VERIFIED_BIBLIOGRAPHY')) and all(
        x['reproduced_exactly'] for x in findings['reference_entry_checks']) and bool(items)
    findings['decision']='CITATION_STRUCTURAL_PASS__ACADEMIC_SOURCE_REVIEW_REQUIRED' if findings['structural_citation_integrity_pass'] else 'CITATION_STRUCTURAL_HOLD'
    findings['issues'].append('EXPERT_SOURCE_CLAIM_AND_STYLE_REVIEW_REQUIRED')
    return findings


_original_rebuild=rebuild

def rebuild(pres,source,style='IEEE'):
    receipt=_original_rebuild(pres,source,style)
    if not receipt.get('source_records') or str(style).upper()!='IEEE':
        receipt['final_deck_citation_audit']=audit(pres,source,style)
        receipt['structural_citation_integrity_pass']=False
        return receipt
    # Any numeric conversion needs a literal source BODY occurrence, in addition
    # to a matched bibliography record; never convert fabricated slide citations.
    unproven=[]
    for entry in receipt.get('converted_citations',[]):
        witness=_source_witness_for_key(source,entry['author'],entry['year'])
        entry['source_body_witness']=witness
        if not witness:unproven.append({'slide':entry.get('slide'),'author':entry['author'],'year':entry['year']})
    # A non-source-anchored conversion cannot be allowed to masquerade as evidence.
    # This raises BEFORE the PowerPoint is saved; caller may rollback the whole
    # candidate generation transaction.
    if unproven:
        raise RuntimeError('GENERATED_CITATION_NOT_IN_SOURCE_BODY:'+str(unproven[:12]))
    final=audit(pres,source,style)
    receipt['final_deck_citation_audit']=final
    receipt['reference_slides']=final['reference_slides']
    receipt['source_reference_hashes']=final['source_reference_hashes']
    if not final['structural_citation_integrity_pass']:
        raise RuntimeError('FINAL_CITATION_STRUCTURE_HOLD:'+str(final['issues'][:8]))
    receipt['structural_citation_integrity_pass']=True
    receipt['compliance_certified']=False
    receipt['source_claim_validation_certified']=False
    return receipt


# G8.12.32 — post-conversion proof ledger. These are acceptance controls,
# not invented references or a source of citation metadata.
from collections import Counter as _Counter


def _source_body_text(source):
    lines = _source_paragraphs_for_proof(Path(source))
    headings = [i for i, x in enumerate(lines) if re.match(
        r'^\s*(?:references?|bibliography|works cited|annotated bibliography)\s*$', x, re.I)]
    return lines[:headings[0]] if headings else lines


def _explicit_author_year_witness(source, surname, year):
    # Require actual citation syntax rather than surname and year merely
    # co-occurring in a paragraph about a different subject.
    who = re.escape(surname)
    yr = re.escape(str(year))
    patterns = [
        re.compile(r'(?<![\w])'+who+r'(?:\s+et\s+al\.?)?\s*\(\s*'+yr+r'\s*\)',re.I),
        re.compile(r'(?<![\w])'+who+r'(?:\s*,?\s*et\s+al\.?)?\s*,\s*'+yr+r'(?!\d)',re.I),
        re.compile(r'\(\s*[^()]{0,280}\b'+who+r'\b[^()]{0,100}\b'+yr+r'\b[^()]*\)',re.I)
    ]
    for idx, line in enumerate(_source_body_text(source)):
        compact = _normalized(line)
        if any(p.search(compact) for p in patterns):
            return {'source_paragraph_index':idx,
                    'source_paragraph_sha256':hashlib.sha256(line.encode('utf8')).hexdigest()}
    return None


def _numerical_claim_counts(pres, source_records):
    counts = _Counter()
    invalid = []
    for number, slide in enumerate(pres.slides,1):
        if REFERENCE_HEAD.match(_slide_title(slide)):
            continue
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            for match in _NUMERIC.finditer(shape.text):
                nums = [int(x) for x in re.findall(r'\d+',match.group(1))]
                if not nums or any(n < 1 or n > source_records for n in nums):
                    invalid.append({'slide':number,'token':match.group(0),'reason':'OUT_OF_RANGE'})
                    continue
                # Ranges have special meaning; the old audit silently accepted
                # [1-5] as just two citations. Require explicit comma-list form.
                if re.search(r'[–-]',match.group(1)):
                    invalid.append({'slide':number,'token':match.group(0),'reason':'UNVERIFIED_NUMERIC_RANGE'})
                    continue
                for n in nums:
                    counts[(number,n)] += 1
    return counts,invalid


_g81225_rebuild = rebuild


def rebuild(pres, source, style='IEEE'):
    source=Path(source)
    bibliography=records(source)
    initial,invalid_initial=_numerical_claim_counts(pres,len(bibliography))
    if invalid_initial:
        raise RuntimeError('PREEXISTING_INVALID_NUMERIC_CITATIONS:'+str(invalid_initial[:12]))
    # A source-native numeric claim is only allowable when literal notation is
    # present in the actual source body, not just on the generated slide.
    body='\n'.join(_source_body_text(source))
    unsupported_initial=[{'slide':slide,'reference':number,'count':count}
                         for (slide,number),count in initial.items()
                         if not re.search(r'(?<!\d)\['+str(number)+r'\](?!\d)',body)]
    if unsupported_initial:
        raise RuntimeError('GENERATED_NUMERIC_CITATION_NOT_IN_MANUSCRIPT:'+str(unsupported_initial[:12]))

    result=_g81225_rebuild(pres,source,style)
    if not bibliography or str(style).upper()!='IEEE':
        result['numeric_provenance_certified']=False
        return result

    expected=_Counter(initial)
    witnessed=[]
    for entry in result.get('converted_citations',[]):
        proof=_explicit_author_year_witness(source,entry['author'],entry['year'])
        if not proof:
            raise RuntimeError('AUTHOR_YEAR_NOT_AN_EXPLICIT_SOURCE_CITATION:'+repr(entry))
        entry['exact_citation_source_witness']=proof
        expected[(entry['slide'],entry['reference'])]+=1
        witnessed.append(entry)
    actual,invalid=_numerical_claim_counts(pres,len(bibliography))
    if invalid or actual!=expected:
        missing={str(k):v for k,v in (expected-actual).items()}
        extra={str(k):v for k,v in (actual-expected).items()}
        raise RuntimeError('FINAL_NUMERIC_CITATION_PROVENANCE_HOLD:'+json.dumps(
            {'invalid':invalid,'missing':missing,'unproven':extra},sort_keys=True))
    result['numeric_provenance_certified']=True
    result['numeric_claim_ledger']=[{'slide':s,'reference':n,'count':c}
                                    for (s,n),c in sorted(actual.items())]
    result['explicit_source_citation_witnesses']=len(witnessed)
    result['source_bibliography_warning_count']=len(result.get('unmatched_author_year',[]))
    # Source-to-number structural integrity is separate from external publication
    # verification and from the truth of a scientific claim.
    result['compliance_certified']=False
    result['source_claim_validation_certified']=False
    return result
