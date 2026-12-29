"""RouteGraph journal extension. Compile the fixed A–D profile, including its ports."""
import argparse
from copy import deepcopy
import json
from pathlib import Path
import sys

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parents[1] / 'scripts/reconstruction'))
from route_layout import compile_route_spec, _make_junction
from templates import parse_rich_text
from diagram import compile_diagram
from verify_diagram import classify_scene_diagnostics

def read(path):
    return json.loads(path.read_text(encoding='utf8'))

SLOTS = {'features':['A1','A2','A3'], 'response':['A4'], 'models':['MA','MC'],
         'first_comparison':['B1','B2'], 'transferred_response':['C4'],
         'second_comparison':['D1','D2']}

def from_content(data):
    """Expand named roles to stable node and edge IDs. No coordinates are required."""
    spec = read(HERE / 'J03.spec.json')
    if set(data) != set(SLOTS) | {'title','headings','scenario','differences'}:
        raise ValueError('Check the field names against J03.content.json')
    values = {}
    for field,keys in {**SLOTS, 'headings':list('ABCD'), 'differences':['B.result','D.result']}.items():
        seq = data[field]
        if not isinstance(seq,list) or len(seq) != len(keys) or any(not isinstance(v,str) or not v.strip() for v in seq):
            raise ValueError(f'{field} requires {len(keys)} nonempty text values')
        values.update(zip(keys,seq))
    for field in ('title','scenario'):
        if not isinstance(data[field],str) or not data[field].strip():
            raise ValueError('Missing '+field)
    spec['title'] = data['title']
    spec['journal']['headings'] = data['headings']
    spec['journal']['labels'].update({'B.context':data['scenario'], 'B.result':values['B.result'], 'D.result':values['D.result']})
    values.update({'C'+str(i):v for i,v in enumerate(data['features'],1)})
    for n in spec['tiers'][0]['nodes']:
        n['text'] = values[n['id']]
    return spec

def prepare(spec, backend='heuristic'):
    p = read(HERE / 'journal-abcd.profile.json')
    spec = deepcopy(spec)
    journal = spec.pop('journal')
    if journal['profile'] != p['id'] or len(journal['headings']) != 4:
        raise ValueError('Expected journal-abcd and four panel headings')
    if set(journal['labels']) != set(p['labels']):
        raise ValueError('Missing or extra labels')
    nodes = spec['tiers'][0]['nodes']
    if len(spec['tiers']) != 1 or len(nodes) != len(p['items']) or {n['id'] for n in nodes} != set(p['items']):
        raise ValueError('Expected exactly one node per profile item')
    edges = {e['id']:e for e in spec['connections']}
    if len(edges) != len(p['edges']) or len(edges) != len(spec['connections']):
        raise ValueError('Unexpected edge count')
    for e in p['edges']:
        link = edges.get(e['id'], {})
        if any(link.get(k) != e[k] for k in ('source','target','source_port','target_port','connector_type')) or link.get('meaning') != e['relation']:
            raise ValueError('Unexpected topology at ' + e['id'])
    # The reference has non-node ports. Resolve those only after adding the junctions.
    spec['connections'] = []
    fonts = {'typography.latin_font':p['latin_font'], 'typography.east_asian_font':p['east_asian_font']}
    for n in nodes:
        style,x,y,w,h = p['items'][n['id']]
        fill,stroke,color,fs = p['styles'][style]
        if not n['text'].strip():
            raise ValueError('Missing text in ' + n['id'])
        n.update(kind='box', width=w, height=h, fill=fill, stroke=stroke, stroke_width=1.6,
                 color=color, font_size=fs, subtitle_font_size=fs, space_before=0, bold=True, padding=[1,0,1,0])
    sc = compile_route_spec(spec, measure_backend=backend, overrides=fonts)
    sc['canvas'] = p['canvas']
    sc['metadata']['journal_profile'] = p['id']
    for n in sc['nodes']:
        n['box'] = p['items'][n['id']][1:]
    sc['panels'] = [dict(id='panel-'+key, kind='box', box=[x,y,w,h], fill=color, shadow=False, z_order=1)
                    for key,x,y,w,h,color in p['panels']]
    def label(key, value, box, fs, color='000000', bold=False, align=2):
        if not value.strip():
            raise ValueError('Missing text in '+key)
        plain,rich = parse_rich_text(value, font_size=fs, subtitle_font_size=fs, color=color, bold=bold,
                                    align=align, space_before=0, latin_font=p['latin_font'], east_asian_font=p['east_asian_font'])
        sc['texts'].append(dict(id=key, box=box, text=plain, rich_text=rich, font_size=fs, color=color,
                                align=align, bold=bold, font_latin=p['latin_font'], font_east_asian=p['east_asian_font'],
                                padding=[0]*4, vertical_align='middle', z_order=15))
    for k,head,(x,w) in zip('ABCD',journal['headings'],p['heading_bounds']):
        label(k+'.letter',k+'.',[x,8,40,26],p['panel_letter_font'],bold=True,align=1)
        label(k+'.heading',head,[x,32,w,51],p['heading_font'],align=1)
    for key,(x,y,w,h,fs,color,bold) in p['labels'].items():
        label(key,journal['labels'][key],[x,y,w,h],fs,color,bold)
    sc['nodes'].extend(_make_junction(k,x,y,.2,None) for k,(x,y) in p['anchors'].items())
    sc['edge_styles'] = {k:dict(color=c, width=w, dash=d, begin='none', end=tip,
                                end_length='lg', end_width='lg', shadow=False)
                         for k,(c,d,w,tip) in p['edge_styles'].items()}
    for e in edges.values():
        sc['edges'].append(dict(id=e['id'], kind='connector', source=dict(node=e['source'],port=e['source_port']),
                                target=dict(node=e['target'],port=e['target_port']), connector_type=e['connector_type'],
                                style_key=e['meaning'], z_order=5, meaning=e['meaning']))
    sc['expected_inventory'] = {k:[v['id'] for v in sc[k]] for k in ('nodes','edges','texts')}
    return sc

def compile_one(src, out, backend):
    sc = prepare(read(src),backend)
    name = src.name.removesuffix('.spec.json')
    plan = compile_diagram(sc, out/(name+'.scene.json'), {})
    errors = classify_scene_diagnostics(sc)['errors'] + plan['warnings']
    if errors:
        raise ValueError((name,errors))
    for key,data in [('scene',sc),('plan',plan)]:
        (out/(name+'.'+key+'.json')).write_text(json.dumps(data,ensure_ascii=False,indent=2),encoding='utf8')
    print(name,len(sc['nodes']),len(sc['edges']),flush=True)

if __name__ == '__main__':
    ap = argparse.ArgumentParser()
    ap.add_argument('out',type=Path)
    ap.add_argument('--backend',default='com',choices=['com','heuristic'])
    source = ap.add_mutually_exclusive_group()
    source.add_argument('--only',help='Spec stem, e.g. J03')
    source.add_argument('--content',type=Path,help='Content form, e.g. J03.content.json')
    args = ap.parse_args()
    args.out.mkdir(exist_ok=True,parents=True)
    if args.content:
        f = args.out/'Custom.spec.json'
        spec = from_content(read(args.content))
        f.write_text(json.dumps(spec,ensure_ascii=False,indent=2),encoding='utf8')
        compile_one(f,args.out,args.backend)
    else:
        for f in ([HERE/(args.only+'.spec.json')] if args.only else sorted(HERE.glob('*.spec.json'))):
            compile_one(f,args.out,args.backend)
