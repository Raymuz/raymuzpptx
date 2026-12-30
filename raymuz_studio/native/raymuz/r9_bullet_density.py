"""Source-preserving PowerPoint bullet density correction.

Only modifies visual geometry on native oval-marker/textbox bullet pairs. Honors
existing user bullet_gap_inches preference; no copy, citations or notes are deleted.
"""
from __future__ import annotations
import math
from pptx.util import Inches, Pt


def _font_pt(shape, fallback):
    for p in shape.text_frame.paragraphs:
        for r in p.runs:
            if r.text.strip() and r.font.size:
                return float(r.font.size.pt)
        if p.font.size:
            return float(p.font.size.pt)
    return float(fallback)


def _minimum_safe_height(shape, fallback_size):
    """Conservative geometry estimate; never use it to truncate words."""
    tf = shape.text_frame
    pt = max(12.0, _font_pt(shape, fallback_size))
    available_pt = max(12.0, (shape.width - tf.margin_left - tf.margin_right) / 12700)
    # Conservative minimum glyph width for the installed presentation font.
    chars_per_line = max(8, int(available_pt / (pt * 0.64)))
    lines = 0
    for p in tf.paragraphs:
        chunks = p.text.splitlines() or ['']
        lines += sum(max(1, math.ceil(len(chunk) / chars_per_line)) for chunk in chunks)
    # 1.35 line height and 0.14in safety cushion for font substitutions.
    margin = tf.margin_top + tf.margin_bottom
    return int(lines * Pt(pt * 1.35) + margin + Inches(.14))


def compact_slide(slide, pairs, gap_inches, body_size, bottom_limit=None):
    """Returns a machine-checkable receipt for moved/resized native bullet rows."""
    gap = int(Inches(float(gap_inches)))
    if not .08 <= gap_inches <= .45:
        raise ValueError('Bullet gap must be between 0.08 and 0.45 inches')
    pairs = sorted(pairs, key=lambda pair: pair[1].top)
    receipt = {'rows':len(pairs), 'resized':0, 'moved':0,
               'gap_inches_requested':float(gap_inches), 'measured_gaps_inches':[],
               'content_panel_resized':0, 'content_panel_centered':0,
               'warnings':[]}
    if not pairs:
        return receipt
    for marker, text in pairs:
        old_height = text.height
        min_h = _minimum_safe_height(text, body_size)
        # Only shrink boxes if conservative text estimate fits; never expand into footer.
        if min_h < old_height - Inches(.10):
            text.height = min_h
            receipt['resized'] += 1
    for index in range(1, len(pairs)):
        marker, text = pairs[index]
        prior_text = pairs[index-1][1]
        desired = prior_text.top + prior_text.height + gap
        if text.top > desired:
            delta = text.top - desired
            text.top -= delta
            marker.top -= delta
            receipt['moved'] += 1
        if text.top < prior_text.top + prior_text.height:
            receipt['warnings'].append('overlap_detected_after_compaction')
        receipt['measured_gaps_inches'].append(round((text.top - (prior_text.top + prior_text.height))/914400, 4))
    if bottom_limit is not None and pairs[-1][1].top + pairs[-1][1].height > bottom_limit:
        receipt['warnings'].append('content_exceeds_lower_boundary')
    # Content-aware composition: a 2-bullet slide should not retain the same
    # 5-inch panel used by a 6-bullet slide. Reposition the original editable
    # native shapes together, preserving the existing user-selected row gap.
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    slide_width = max((sh.left+sh.width for sh in slide.shapes), default=0)
    candidates=[]
    for sh in slide.shapes:
        if (sh.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE and
            not (getattr(sh,'has_text_frame',False) and sh.text.strip()) and
            sh.width >= Inches(7) and sh.height >= Inches(3) and
            sh.width <= slide_width-Inches(.5)):
            candidates.append(sh)
    if candidates and not receipt['warnings']:
        panel=max(candidates,key=lambda sh:sh.width*sh.height)
        # Tight panel + generous internal padding. Keep source caption clear.
        original_top,original_height=panel.top,panel.height
        first=pairs[0][1]
        last=pairs[-1][1]
        occupied=last.top+last.height-first.top
        available_bottom=min(int(bottom_limit or (original_top+original_height)),
                             original_top+original_height-Inches(.16))
        desired_height=max(Inches(2.2),occupied+Inches(.68))
        if desired_height < original_height-Inches(.28) and desired_height <= available_bottom-original_top:
            new_top=original_top+(available_bottom-original_top-desired_height)//2
            delta=new_top+Inches(.34)-first.top
            if (first.top+delta>=original_top and last.top+last.height+delta < available_bottom):
                for marker,txt in pairs:
                    marker.top+=delta
                    txt.top+=delta
                # Resize and move the panel and its narrow decorative rail.
                for sh in slide.shapes:
                    if sh is panel:continue
                    if (sh.shape_type==MSO_SHAPE_TYPE.AUTO_SHAPE and sh.width<=Inches(.15)
                        and abs(sh.top-original_top)<Inches(.08)
                        and abs(sh.height-original_height)<Inches(.08)):
                        sh.top=new_top;sh.height=desired_height
                panel.top=new_top;panel.height=desired_height
                receipt['content_panel_resized']=1
                receipt['content_panel_centered']=1
    return receipt
