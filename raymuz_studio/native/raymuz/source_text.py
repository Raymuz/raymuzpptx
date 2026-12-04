"""Source-faithful, display-safe table cell representation for PowerPoint XML.

The original data is never modified. Invalid XML control characters are
rendered as explicit visible placeholders and always flagged for review.
In particular a PDF text artifact U+0015 must not silently vanish or be
guessed as a punctuation character.
"""
from __future__ import annotations
import unicodedata

def unsafe_source_codepoint(ch: str) -> bool:
    cp = ord(ch)
    # XML 1.0 / ECMA-376-compatible display safety. Keep allowed whitespace.
    if cp < 0x20 and ch not in ('\t', '\n', '\r'):
        return True
    if 0x7f <= cp <= 0x9f:
        return True
    if 0xd800 <= cp <= 0xdfff or cp in (0xfffe, 0xffff):
        return True
    return False

def display_safe_cell(value) -> str:
    text = str(value)
    return ''.join(f'⟦U+{ord(ch):04X}⟧' if unsafe_source_codepoint(ch) else ch
                   for ch in text)

def table_character_audit(rows):
    """One record per original cell; no repeats from pagination bands."""
    entries=[]
    for r, row in enumerate(rows):
        for c, value in enumerate(row):
            text=str(value)
            cps=[f'U+{ord(ch):04X}' for ch in text if unsafe_source_codepoint(ch)]
            if cps:
                entries.append({'source_row':r, 'source_column':c,
                                'source_codepoints':cps,
                                'display_value':display_safe_cell(text),
                                'source_text_preserved_in_inventory':True,
                                'manual_source_review_required':True})
    return entries
