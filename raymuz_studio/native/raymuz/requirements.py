"""Raymuz v0.3 institutional, paper-category, and user requirement governance.

Only structured JSON rules are automatically enforceable; uploading natural-language
school instructions preserves them for review but does not silently infer policy.
"""
from __future__ import annotations
from pathlib import Path
from typing import Any
import hashlib, json, re

PAPER_TYPES = {
    'Research Article': {'kind': 'article', 'description': 'Research paper / journal article'},
    'Conference Paper': {'kind': 'conference', 'description': 'Conference oral presentation'},
    'Master’s Thesis': {'kind': 'thesis', 'description': 'Master’s thesis defense'},
    'Doctoral Dissertation': {'kind': 'dissertation', 'description': 'Doctoral research defense'},
    'Research Proposal': {'kind': 'proposal', 'description': 'Planned research, no fabricated results'},
    'Undergraduate Project': {'kind': 'project', 'description': 'Final year university project'},
    'Capstone / Engineering Project': {'kind': 'capstone', 'description': 'Technical, design, or implementation project'},
    'Literature Review': {'kind': 'literature_review', 'description': 'Review synthesis and research gaps'},
    'Seminar Presentation': {'kind': 'seminar', 'description': 'Teaching / academic seminar'},
    'Academic Report': {'kind': 'report', 'description': 'School / faculty report'},
    'Custom Academic Type': {'kind': 'custom', 'description': 'User-defined section sequence'},
    'Business Review': {'kind': 'business', 'description': 'Quarterly or annual business performance review'},
    'Business Presentation': {'kind': 'business', 'description': 'Business and management presentation'},
    'Executive Briefing': {'kind': 'executive', 'description': 'Executive decision briefing'},
    'Training Workshop': {'kind': 'training', 'description': 'Training and instructional presentation'},
    'Lecture Presentation': {'kind': 'lecture', 'description': 'Lecture or teaching presentation'},
    'Sales Presentation': {'kind': 'sales', 'description': 'Sales and customer presentation'},
    'Investor Presentation': {'kind': 'investor', 'description': 'Investor and funding presentation'},
    'Project Status Report': {'kind': 'project_status', 'description': 'Project delivery report'},
}
ALLOWED_RULES = {
    'institution', 'program', 'department', 'min_slides', 'max_slides',
    'max_minutes', 'min_minutes', 'aspect_ratio', 'required_sections',
    'allowed_themes', 'include_all_exhibits', 'appendix_exempt_from_limit',
    'require_references', 'require_logo', 'organization_type', 'design',
    'citation_style','citation_authority','include_references','cite_tables','cite_figures',
}
OPTIONAL_SETTINGS = {'author', 'supervisor', 'degree', 'course', 'date', 'language',
                     'paper_type', 'custom_sections', 'title', 'q_and_a_minutes',
                     'target_slides', 'exact_slide_count', 'notes_style',
                     'logo_on_every_slide'}
ASPECT_RATIOS = {'16:9', '4:3'}

G8_SUPPORTED_CITATION_STYLES = ('source-as-is', 'IEEE', 'APA 7th', 'MLA 9th', 'Chicago', 'Harvard', 'Vancouver', 'AMA')

class RulesConflict(ValueError):
    """A requested slide plan would violate higher-priority organization rules."""


def _integer(v, name, lo, hi):
    if isinstance(v, bool) or v is None:raise RulesConflict(f'{name} must be a whole number')
    if isinstance(v, float) and not v.is_integer():raise RulesConflict(f'{name} must be a whole number')
    try: n=int(v)
    except (ValueError, TypeError):raise RulesConflict(f'{name} must be a whole number')
    if not lo <= n <= hi:raise RulesConflict(f'{name} must be between {lo} and {hi}')
    return n


def _unbounded_slide_number(v, name):
    """Validate an explicit slide count, without an arbitrary 400-slide ceiling."""
    if isinstance(v, bool) or v is None:
        raise RulesConflict(f'{name} must be a positive whole number')
    if isinstance(v, float) and not v.is_integer():
        raise RulesConflict(f'{name} must be a positive whole number')
    try:
        n = int(v)
    except (TypeError, ValueError, OverflowError):
        raise RulesConflict(f'{name} must be a positive whole number')
    if n < 1:
        raise RulesConflict(f'{name} must be a positive whole number')
    return n


def load_school_rules(path=None):
    if not path: return {},{'source':'none','structured_rules_enforced':False}
    f=Path(path)
    if not f.is_file():raise FileNotFoundError(f'Cannot open school requirements: {f}')
    if f.stat().st_size>15*1024*1024:raise RulesConflict('School requirements file exceeds 15 MB')
    meta={'source':str(f.name),'sha256':hashlib.sha256(f.read_bytes()).hexdigest(),
          'structured_rules_enforced':False,'verification':'user_supplied_unverified'}
    if f.suffix.lower()!='.json':
        meta['warning']='Uploaded instructions preserved for human review; only a JSON policy automatically enforces rules.'
        return {},meta
    if f.stat().st_size>250_000:raise RulesConflict('Organization JSON must be no more than 250 KB')
    raw=json.loads(f.read_text(encoding='utf8'))
    if not isinstance(raw,dict):raise RulesConflict('School JSON must be an object')
    unsupported=set(raw)-ALLOWED_RULES
    if unsupported:raise RulesConflict('Unrecognized institution rule keys: '+', '.join(sorted(unsupported)))
    if 'design' in raw:
        d=raw['design']
        if not isinstance(d,dict):raise RulesConflict('design must be an object with a school-approved theme and optional branding')
        legal={'theme_id','primary','accent','background','ink','muted','panel','font','body_font','composition'}
        if set(d)-legal:raise RulesConflict('Unrecognized design fields: '+', '.join(sorted(set(d)-legal)))
        from .office import THEMES,COMPOSITIONS
        if d.get('theme_id') and d['theme_id'] not in THEMES:
            raise RulesConflict('Unknown institutional theme_id')
        if d.get('composition') and d['composition'] not in set(COMPOSITIONS.values()):
            raise RulesConflict('Unknown institutional composition')
        for k in ('primary','accent','background','ink','muted','panel'):
            if k in d and not re.fullmatch(r'#?[0-9A-Fa-f]{6}',str(d[k])):
                raise RulesConflict(f'Institutional design {k} requires a six-digit hex color')
        for k in ('font','body_font'):
            if k in d and (not isinstance(d[k],str) or len(d[k])>100 or not d[k].strip()):
                raise RulesConflict(f'Invalid institutional font {k}')
    for k in ('required_sections','allowed_themes'):
        if k in raw and (not isinstance(raw[k],list) or not all(isinstance(x,str) for x in raw[k])):
            raise RulesConflict(f'{k} must be a list of strings')
    for k in ('min_slides','max_slides','max_minutes','min_minutes'):
        if k in raw:raw[k]=(_unbounded_slide_number(raw[k],k) if 'slides' in k else _integer(raw[k],k,1,600))
    if 'aspect_ratio' in raw and raw['aspect_ratio'] not in ASPECT_RATIOS:raise RulesConflict('aspect_ratio must be 16:9 or 4:3')
    for k in ('include_all_exhibits','appendix_exempt_from_limit','require_references','require_logo',
              'include_references','cite_tables','cite_figures'):
        if k in raw and not isinstance(raw[k],bool):raise RulesConflict(f'{k} must be true or false')
    if 'citation_style' in raw and raw['citation_style'] not in G8_SUPPORTED_CITATION_STYLES:
        raise RulesConflict('This release supports IEEE only; the institution requires a different style. HOLD rather than mislabel.')
    if 'citation_authority' in raw and raw['citation_authority'] != 'institution':
        raise RulesConflict('Institutional citation authority must be institution')
    meta['structured_rules_enforced']=True
    return raw,meta


def apply_school_rules(request:dict[str,Any], institution_rules:dict|None=None):
    """Explicit user fields are permitted unless contradicted by school JSON.

    The schema must be approved by the user; without external authentication it remains
    marked *user supplied*, never independently verified institutional policy.
    """
    user=dict(request or {}); rules=dict(institution_rules or {})
    result={**user}
    result['paper_type']=str(user.get('paper_type') or 'Research Article')
    if result['paper_type'] not in PAPER_TYPES:raise RulesConflict('Choose a supported paper type')
    result['kind']=PAPER_TYPES[result['paper_type']]['kind']
    result['minutes']=_integer(user.get('minutes',15),'minutes',1,600)
    result['max_slides']=_unbounded_slide_number(user.get('max_slides',400),'max_slides')
    target=user.get('target_slides')
    result['target_slides']=_unbounded_slide_number(target,'target_slides') if target not in (None,'') else None
    result['q_and_a_minutes']=_integer(user.get('q_and_a_minutes',0),'q_and_a_minutes',0,300)
    if result['q_and_a_minutes']>=result['minutes']:raise RulesConflict('Q&A duration must be shorter than total duration')
    result['exact_slide_count']=bool(user.get('exact_slide_count',False))
    result['aspect_ratio']=str(user.get('aspect_ratio') or '16:9')
    if result['aspect_ratio'] not in ASPECT_RATIOS:raise RulesConflict('Use aspect ratio 16:9 or 4:3')
    # Quality-first mode distinguishes a preferred slide budget from an official
    # or expressly mandatory limit. Neither source material nor slide quality is
    # sacrificed simply to hit an advisory number.
    result['quality_first']=bool(user.get('quality_first',False))
    result['strict_slide_limit']=bool(user.get('strict_slide_limit',False))
    # Adaptive means no physical slide ceiling. Only explicit strict/exact
    # choices or a supplied structured institutional maximum are hard limits.
    result['slide_limit_policy']='hard' if (
        rules.get('max_slides') is not None or result['exact_slide_count']
        or result['strict_slide_limit']
    ) else 'advisory'
    result['preferred_max_slides']=int(result['max_slides'])
    result['quality_first_warnings']=[]
    if result['target_slides'] is not None and result['target_slides']>result['max_slides']:
        if result['slide_limit_policy']=='hard':
            raise RulesConflict('Target slide count exceeds user slide limit')
        result['quality_first_warnings'].append(
            f'Preferred target {result["target_slides"]} exceeds advisory maximum {result["max_slides"]}; '
            'source-supported slide count and professional legibility take priority.'
        )
    if rules.get('max_slides') and result['max_slides']>rules['max_slides']:
        # The uploaded specification has priority, but the selected max is a preference.
        result['max_slides']=rules['max_slides']
    if rules.get('min_slides') and result['max_slides']<rules['min_slides']:
        raise RulesConflict('User slide limit is smaller than school minimum')
    if rules.get('max_minutes') and result['minutes']>rules['max_minutes']:
        raise RulesConflict(f"Presentation duration {result['minutes']} exceeds institution maximum {rules['max_minutes']}")
    if rules.get('min_minutes') and result['minutes']<rules['min_minutes']:
        raise RulesConflict(f"Presentation duration is shorter than required institution minimum {rules['min_minutes']}")
    if rules.get('aspect_ratio') and result['aspect_ratio']!=rules['aspect_ratio']:
        raise RulesConflict(f"Institution requires {rules['aspect_ratio']} aspect ratio")
    # Apply institutional style selection after all normal request fields are loaded.
    # A required institution bibliography can be automatically enabled; a missing
    # mandatory logo cannot be synthesized, so that remains a hard conflict.
    if rules.get('require_logo') and not result.get('logo_path'):
        raise RulesConflict('Institution requirement require_logo was not satisfied')
    for k in ('include_all_exhibits','appendix_exempt_from_limit'):
        if k in rules:
            if k=='include_all_exhibits' and rules[k] and result.get(k) is False:
                raise RulesConflict('School requires all exhibits; do not omit them')
            result[k]=rules[k]
    for k in ('institution','department','program'):
        if rules.get(k):
            if user.get(k) and str(user[k]).strip()!=str(rules[k]).strip():
                raise RulesConflict(f'{k} conflicts with the school requirements JSON')
            result[k]=rules[k]
    result['institution_required_sections']=list(rules.get('required_sections',[]))
    result['required_sections']=list(dict.fromkeys(rules.get('required_sections',[]) + [x.strip() for x in str(user.get('additional_sections','')).split(',') if x.strip()]))
    if rules.get('min_slides') and result.get('target_slides') and result['target_slides']<rules['min_slides']:
        raise RulesConflict('Target slide count is below institution minimum')
    if rules.get('max_slides') and result.get('target_slides') and result['target_slides']>rules['max_slides']:
        raise RulesConflict('Target slide count exceeds institution maximum')
    if result['paper_type']=='Custom Academic Type':
        sections=[x.strip() for x in str(user.get('custom_sections','')).split(',') if x.strip()]
        if not sections:raise RulesConflict('Custom type needs section names, comma separated')
        if len(sections)>35:raise RulesConflict('Too many custom academic sections (35 maximum)')
        result['custom_sections']=sections
    # Institution-supplied structured citation rules take priority over user choices.
    user_style=str(user.get('citation_style') or 'source-as-is')
    if user_style not in G8_SUPPORTED_CITATION_STYLES:
        raise RulesConflict('Unsupported citation style: '+user_style)
    result['citation_style']=rules.get('citation_style',user_style)
    result['citation_authority']='institution'
    for option in ('include_references','cite_tables','cite_figures'):
        result[option]=bool(rules.get(option,user.get(option,False)))
    if rules.get('require_references',False):
        result['include_references']=True
    result['publication_policy_source']='user_supplied_institution_rules' if any(k in rules for k in ('citation_style','include_references','cite_tables','cite_figures','require_references')) else 'user_or_default'
    result.update(resolve_organization_design(result,rules))
    result['institution_min_slides']=rules.get('min_slides')
    result['institution_rules_applied']=bool(rules)
    result['institution_rules_verified_independently']=False
    return result


def write_example_rules(path):
    p=Path(path);p.parent.mkdir(parents=True,exist_ok=True)
    ex={'institution':'Example University', 'max_slides':18,'min_slides':6,
        'max_minutes':20,'aspect_ratio':'16:9',
        'required_sections':['Methodology','Conclusion'],
        'include_all_exhibits':True,'appendix_exempt_from_limit':False,
        'require_logo':False,'require_references':False,
        'design':{'theme_id':'university-formal','primary':'153860','accent':'8D6B31','font':'Aptos Display'}}
    p.write_text(json.dumps(ex,indent=2),encoding='utf8');return p


# Generic defaults are recommendations, not verified rules for any named school.
DEFAULT_ORG_THEMES={
    'University':'academic-classic','College':'university-formal',
    'Secondary School':'minimal-white','Research Institute':'modern-research',
    'Professional Body':'conference-paper','Company':'office-neutral','Other':'office-neutral',
}
PAPER_PREFERRED_THEMES={
    'dissertation':'doctoral-defense','capstone':'technical-project',
    'project':'technical-project','conference':'conference-paper',
    'proposal':'modern-research','literature_review':'academic-classic',
}

def default_theme_for(organization_type='University',kind='article'):
    # Explicit degree/paper structure matters for a research defense. These are
    # merely Raymuz recommendations until an institution provides its own design.
    return PAPER_PREFERRED_THEMES.get(kind, DEFAULT_ORG_THEMES.get(organization_type,'office-neutral'))


def resolve_organization_design(request,school_rules=None):
    from .office import THEMES
    req=dict(request or {});rules=dict(school_rules or {})
    design=rules.get('design') or {}
    selected=req.get('theme_id') or 'auto'
    school_theme=design.get('theme_id')
    if school_theme:
        theme=school_theme;source='uploaded_structured_institution_policy'
    elif selected!='auto':
        if selected not in THEMES:raise RulesConflict('Unknown selected Office theme')
        theme=selected;source='user_selected_theme'
    else:
        theme=default_theme_for(req.get('organization_type','University'),req.get('kind','article'))
        source='organization_and_paper_type_default'
    allowed=rules.get('allowed_themes') or []
    if allowed and theme not in allowed:
        if selected=='auto' and not school_theme:
            theme=allowed[0];source='institution_permitted_default'
        else:raise RulesConflict('Selected style conflicts with institution-approved themes')
    overrides={}
    if req.get('custom_colors_enabled'):
        for name,key in (('primary','primary_hex'),('accent','accent_hex')):
            if req.get(key):overrides[name]=str(req[key]).lstrip('#')
    overrides.update({k:str(v).lstrip('#') for k,v in design.items() if k!='theme_id'})
    if req.get('template_path'):
        source='uploaded_institution_master_with_' + source
    return {'theme_id':theme,'design_source':source,'design_overrides':overrides,
            'institution_design_constraints':design,'institution_template_supplied':bool(req.get('template_path'))}
