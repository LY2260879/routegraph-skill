"""Build reproducible examples from accessible project references and an explicit stress fixture."""
import copy
import hashlib
import json
from pathlib import Path
import sys
import xml.etree.ElementTree as ET
import zipfile

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT/'scripts/reconstruction'))
from scene import read_json, write_new
from diagram import digest
from verify import NS, native_bounds, union


def source(path, region):
    return dict(reference=path, pixels=region)


def workflow():
    scene = dict(schema_version="routegraph.diagram.v1", canvas=[1200,600], font="Arial",
                 references=[dict(id="workflow", path=str(ROOT/'assets/examples/reconstruction_workflow/preview.png'), sha256=hashlib.sha256((ROOT/'assets/examples/reconstruction_workflow/preview.png').read_bytes()).hexdigest(), kind="prior_generated_reference", pixel_size=[2400,1200])],
                 panels=[], nodes=[], texts=[], edges=[], groups=[], uncertainties=[])
    scene['texts'] = [dict(id="title", text="From reference figure to editable PowerPoint", box=[36,30,1128,48], font_size=32, bold=True, z_order=20),
                      dict(id="subtitle", text="RouteGraph  /  Agent-guided scientific figure reconstruction", box=[36,91,1128,30], font_size=18, color="52627A", z_order=20)]
    stages = [('reference','Inspect reference','176B8A','EFF7FA','AGENT',['Read labels and arrows','Identify visible components','Record uncertain details']),
              ('structure','Record structure','4B5BB5','F1F2FA','STRUCTURE',['Instrument scene or topology','Geometry, labels and layers','Keep source evidence']),
              ('drawing','Draw native PPT','267466','EFF7F4','POWERPOINT COM',['Shapes, text and connectors','Materials and named groups','Editable component surfaces']),
              ('review','Render and review','9A6419','FBF6ED','CHECK + AGENT REVIEW',['Check structure and labels','Inspect overlap and arrows','Deliver PPTX, PNG and notes'])]
    for i, (name, title, color, fill, tag, details) in enumerate(stages):
        x = 36+292*i
        region = source('workflow',[x*2,316,504,536])
        scene['panels'].append(dict(id=name,box=[x,158,252,268],fill=fill,source_region=region))
        # Native rectangular node is the panel-sized connection target. Text remains separate.
        scene['nodes'].append(dict(id=name+'-module',panel=name,box=[x,158,252,268],z_order=1,source_region=region))
        for suffix, text, y, size, bold in [('number',f'{i+1:02}',176,19,True),('tag',tag,211,11,True),('heading',title,246,21,True)]+[(f'detail-{j}',t,316+31*j,15,False) for j,t in enumerate(details)]:
            scene['texts'].append(dict(id=name+'-'+suffix,panel=name,text=text,box=[x+20,y,221,34 if suffix=='heading' else 28],font_size=size,bold=bold,color=color if suffix in {'number','tag'} else '172B4D',z_order=10,source_region=region))
        scene['groups'].append(dict(id=name+'-group',members=[name,name+'-module']+[t['id'] for t in scene['texts'] if t.get('panel')==name]))
    for a,b in zip(stages, stages[1:]):
        scene['edges'].append(dict(id=a[0]+'-to-'+b[0],source=dict(node=a[0]+'-module',port='right'),target=dict(node=b[0]+'-module',port='left'),kind='connector',cross_panel=True,z_order=5,style=dict(color='73839B',width=2.5)))
    scene['edges'].append(dict(id='repair',source=dict(node='review-module',port='bottom'),target=dict(node='structure-module',port='bottom'),kind='polyline',cross_panel=True,z_order=5,route=dict(orthogonal=True,waypoints=[[1038,491],[454,491]]),style=dict(color='4B5BB5',dash='dash',width=2.5)))
    scene['texts'] += [dict(id='repair-label',text='Local correction: update the affected component, then render again',box=[487,454,539,24],font_size=15,color='4B5BB5',z_order=10),
                       dict(id='footer',text='Structure first. Native editability next. Visual polish after verification.',box=[36,556,1128,25],font_size=16,color='52627A',z_order=10)]
    return scene


def stress():
    scene = dict(schema_version='routegraph.diagram.v1',canvas=[960,540],font='Arial',panels=[],nodes=[],texts=[],edges=[],groups=[],crossings=[],references=[],uncertainties=[])
    for name, box, text in [('input',[40,130,130,54],'Input'),('branch',[235,155,4,4],None),('a',[340,75,140,60],'Model A'),('b',[340,230,140,60],'Model B'),('merge',[565,155,4,4],None),('output',[710,130,170,54],'Output'),('return',[710,370,170,54],'Review')]:
        node=dict(id=name,box=box,z_order=10,kind='junction' if text is None else 'box',fill='243746' if text is None else 'EAF2F8')
        if text: node.update(text=text,font_size=18,align=2)
        scene['nodes'].append(node)
    scene['nodes'].append(dict(id='wide-flow',kind='block_arrow',box=[350,450,150,35],fill='88B8CF',z_order=5))
    scene['nodes'].append(dict(id='decorative-ribbon',kind='ribbon',box=[530,440,120,55],fill='D6C4E8',z_order=5))
    scene['texts'].append(dict(id='title',text='Branch, merge and continuous dashed return',box=[35,20,890,38],font_size=24,bold=True,z_order=20))
    for name, a, ap, b, bp, kind in [('trunk','input','right','branch','left','connector'),('branch-a','branch','top','a','left','polyline'),('branch-b','branch','bottom','b','left','polyline'),('merge-a','a','right','merge','top','polyline'),('merge-b','b','right','merge','bottom','polyline'),('result','merge','right','output','left','connector'),('review','output','bottom','return','top','connector'),('feedback','return','left','input','bottom','polyline')]:
        scene['edges'].append(dict(id=name,source=dict(node=a,port=ap),target=dict(node=b,port=bp),kind=kind,z_order=5,route=dict(orthogonal=True),style=dict(color='476BA0',end='none' if b in {'branch','merge'} else 'triangle')))
    scene['edges'][-1]['route']['waypoints']=[[670,397],[670,330],[105,330]]
    scene['edges'][-1]['style'].update(dash='dash',color='7957A3',width=2)
    next(edge for edge in scene['edges'] if edge['id']=='review')['connector_type']='elbow'
    scene['groups']=[dict(id='models',members=['a','b'])]
    return scene


def optical(project):
    path=project/'output/optical-reconstruction/Optical_system_editable.pptx'
    removed={'beam/laser-to-junction','beam/laser-direction','beam/junction-to-reflection','beam/reflection-direction','beam/sample-incident-reflected','beam/junction-stem','beam/sample-transmission','carrier/entry-flow','carrier/to-oxygenator','carrier/to-ndir','carrier/heated-transfer-flow','spi/beam','spi/direction','rempi/beam','rempi/direction','ions/outgoing-path','ions/return-to-mcp'}
    with zipfile.ZipFile(path) as z:
        tree=ET.fromstring(z.read('ppt/slides/slide1.xml')).find('p:cSld/p:spTree',NS)
        selected=[s for s in tree if s.tag.rsplit('}',1)[-1] in {'sp','grpSp','cxnSp'} and s.find('.//p:cNvPr',NS).get('name') not in removed]
    bounds=union([native_bounds(s) for s in selected])
    instrument=read_json(ROOT/'assets/examples/instrument_reconstruction/charging_collection.reviewed.scene.json')
    instrument.update(canvas=[995,651],references=[dict(reference_id='prior',kind='legacy_output')],assemblies=[dict(id='optical')],annotations=[])
    component=dict(component_id='details',component_type='reviewed_optical_details',geometry_type='NativeReference',geometry_parameters=dict(path=str(path.resolve()),sha256=hashlib.sha256(path.read_bytes()).hexdigest(),slide=1,shape_names=[s.find('.//p:cNvPr',NS).get('name') for s in selected],source_bounds=bounds),relative_position=dict(frame='optical',origin=bounds[:2]),rotation=0,z_order=1,material='steel',label='',label_anchor=None,relationships=[],confidence=.9,source_reference=dict(reference_id='prior',evidence='legacy_output',note='Native detail migration, checked against locally available optical reference'),bounding_box=bounds)
    instrument['components']=[component]
    scene=dict(schema_version='routegraph.diagram.v1',canvas=[995,651],font='Times New Roman',references=[dict(id='optical',path=str(project/'.routegraph-build/optical-reconstruction/reference.png'),kind='scientific_figure')],panels=[],nodes=[],texts=[],edges=[],groups=[],crossings=[],uncertainties=[],instruments=[dict(id='optical',scene=instrument)])
    scene['nodes'].append(dict(id='details',kind='component',component_id='optical.details',box=bounds,z_order=0))
    positions={'laser':(216,124),'junction':(359,166),'reflection':(507,126),'sample-top':(359,257),'sample-bottom':(360,305),'transmission':(360,386),'entry':(208,273),'entry-end':(281,273),'oven-out':(452,292),'oxygenator':(571,292),'oxygenator-out':(634,292),'ndir':(692,292),'transfer-in':(430,296),'ionization':(474,472),'spi':(474,610),'rempi':(558,608),'ion':(474,485),'reflectron':(781,485),'reflectron-out':(781,496),'mcp':(675,519)}
    for name,(x,y) in positions.items():
        scene['nodes'].append(dict(id=name,box=[x-.1,y-.1,.2,.2],z_order=2,ports=dict(anchor=dict(side='top',fraction=.5)),source_region=source('optical',[max(0,x-10),max(0,y-10),20,20])))
    specs=[('incident','laser','junction',[], 'FF0000','none','triangle','solid'),('reflection','junction','reflection',[],'FF0000','none','triangle','solid'),('sample-reflection','junction','sample-top',[],'FF0000','triangle','triangle','solid'),('transmission','sample-bottom','transmission',[],'FF0000','none','triangle','solid'),('entry','entry','entry-end',[],'93B3E6','none','triangle','solid'),('oxygenator','oven-out','oxygenator',[],'93B3E6','none','triangle','solid'),('ndir','oxygenator-out','ndir',[],'93B3E6','none','triangle','solid'),('heated-transfer','transfer-in','ionization',[[430,397],[474,397]],'93B3E6','none','triangle','solid'),('spi','spi','ionization',[],'FF0000','none','triangle','solid'),('rempi','rempi','ionization',[],'00B9ED','none','triangle','solid'),('ions-out','ion','reflectron',[],'527FC9','none','none','dash'),('ions-return','reflectron-out','mcp',[],'527FC9','none','none','dash')]
    for name,a,b,waypoints,color,begin,end,dash in specs:
        scene['edges'].append(dict(id='flow-'+name,source=dict(node=a,port='anchor'),target=dict(node=b,port='anchor'),kind='polyline',z_order=1,route=dict(waypoints=waypoints),style=dict(color=color,width=2.2,begin=begin,end=end,dash=dash),source_region=source('optical',[min(positions[a][0],positions[b][0])-1,min(positions[a][1],positions[b][1])-1,max(2,abs(positions[a][0]-positions[b][0])+2),max(2,abs(positions[a][1]-positions[b][1])+2)])))
    scene['uncertainties']=[dict(source_region=source('optical',[0,0,995,651]),question='Primary publication metadata absent. Flow and optical directions follow the supplied figure. Photographic insets are excluded from native detail migration.')]
    return scene


def tissue_study():
    """Native element study informed by the supplied tutorial, with illustrative biology."""
    scene=dict(schema_version='routegraph.diagram.v1',canvas=[960,600],font='Arial',
               references=[dict(id='tutorial',url='https://www.bilibili.com/video/BV1p96KYaE2t/',kind='video_component_study',time_range_seconds=[5,195])],
               panels=[],nodes=[],texts=[],edges=[],groups=[],uncertainties=[])
    region=source('tutorial',[90,80,460,235])
    def shape(name,box,points,fill,z):
        return dict(id=name,box=box,kind='freeform',path=[dict(command='move' if i==0 else 'line',point=p) for i,p in enumerate(points)],closed=True,fill=fill,stroke='4E574F',z_order=z,source_region=region)
    scene['nodes']=[
        shape('front-stratum',[120,270,590,210],[[0,0],[1,.05],[1,1],[0,.65]],'B49D6B',1),
        shape('side-stratum',[710,190,150,290],[[0,.3],[1,0],[1,.7],[0,1]],'86765B',2),
        shape('top-surface',[120,120,740,260],[[0,.48],[.2,0],[1,.12],[.8,1]],'F0EBD3',3),
        shape('green-region',[120,120,390,220],[[0,.6],[.2,0],[1,.05],[.87,.32],[.65,.46],[.5,.8],[.2,1]],'B4C79B',4),
        shape('channel',[280,170,340,180],[[0,.8],[.17,.63],[.25,.3],[.5,.24],[.67,.1],[1,0],[.96,.16],[.7,.3],[.52,.4],[.37,.46],[.24,.85],[.1,1]],'BDCEE6',5)]
    organic=[dict(command='move',point=[0,.5]),dict(command='cubic',control1=[.05,.1],control2=[.3,.05],point=[.5,0]),dict(command='cubic',control1=[.8,.05],control2=[.95,.1],point=[1,.5]),dict(command='cubic',control1=[.96,.9],control2=[.7,.95],point=[.5,1]),dict(command='cubic',control1=[.2,.95],control2=[.02,.9],point=[0,.5])]
    for i,(x,y) in enumerate([(225,205),(420,240),(575,245),(665,275)]):
        scene['nodes'].append(dict(id=f'cell-{i}',kind='freeform',box=[x,y,48,35],path=copy.deepcopy(organic),closed=True,fill='D76B88',stroke='925064',z_order=8,source_region=region))
        scene['nodes'].append(dict(id=f'nucleus-{i}',kind='ellipse',box=[x+9,y+9,15,14],fill='B55275',z_order=9))
        scene['groups'].append(dict(id=f'cell-unit-{i}',members=[f'cell-{i}',f'nucleus-{i}']))
    for i,(x,y) in enumerate([(360,200),(520,210),(700,200)]):
        scene['nodes'].append(dict(id=f'particle-{i}',kind='ellipse',box=[x,y,22,22],gradient=['EAF4FF','6893C4'],fill='92B7DB',stroke='6B85AE',z_order=10))
    scene['edges']=[dict(id='curved-route',kind='curve',source=dict(node='particle-0',port='bottom'),target=dict(node='cell-1',port='left'),route=dict(controls=[[385,265],[410,270]]),style=dict(color='345677',width=2),z_order=7)]
    scene['texts']=[dict(id='title',text='Native element study from the PPT drawing tutorial',box=[45,28,870,42],font_size=25,bold=True,z_order=20),dict(id='caption',text='Layered surfaces, editable organic contours, repeated components and a curved arrow',box=[45,520,870,35],font_size=16,z_order=20)]
    scene['construction_steps']=[
        dict(id='base',targets=['front-stratum','side-stratum'],operation='closed_native_freeforms',reason='Separate front and side surfaces allow independent fill and depth edits',source_region=region),
        dict(id='surface',targets=['top-surface','green-region','channel'],operation='closed_native_freeforms',depends_on=['base'],reason='Visible top regions and channel overlap the solid base',source_region=region),
        dict(id='cells',targets=[n['id'] for n in scene['nodes'] if n['id'].startswith(('cell-','nucleus-'))],operation='duplicate_composite_components',depends_on=['surface'],reason='One cubic contour and an ellipse form each editable cell unit',source_region=region),
        dict(id='particles',targets=[f'particle-{i}' for i in range(3)],operation='native_ellipse_gradient',depends_on=['cells'],reason='Small round objects use ellipses with editable gradient shading',source_region=region),
        dict(id='flow',targets=['curved-route'],operation='native_open_cubic_with_endpoint_arrow',depends_on=['particles'],reason='The smooth flow uses real cubic controls with a native endpoint arrow',source_region=region),
        dict(id='labels',targets=['title','caption'],operation='editable_text',depends_on=['flow'],reason='Describe the illustrative component study')]
    scene['occlusion']=[dict(front='top-surface',back='front-stratum'),dict(front='channel',back='top-surface'),dict(front='cell-1',back='channel')]
    lessons={'base':'separate-visible-faces','surface':'separate-visible-faces','cells':'prototype-and-repeat','particles':'prototype-and-repeat','flow':'curved-flow','labels':'labels-after-geometry'}
    for step in scene['construction_steps']:
        step['experience_lesson']='bilibili-bv1p96kyae2t/'+lessons[step['id']]
    scene['uncertainties']=[dict(source_region=region,question='This component study demonstrates the observed drawing method. Biological identities, scientific relations and exact Nature figure fidelity are unverified.')]
    return scene


def main():
    out=Path(sys.argv[1]).resolve()
    project=ROOT.parent
    cases=[('workflow',workflow()),('topology',stress()),('tissue-study',tissue_study())]
    if (project/'output/optical-reconstruction/Optical_system_editable.pptx').is_file():
        cases.append(('optical',optical(project)))
    for name,scene in cases:
        scene['expected_inventory']={k:[o['id'] for o in scene.get(k,[])] for k in ('nodes','edges','texts')}
        write_new(out/(name+'.scene.json'),scene)
    scene=read_json(out/'workflow.scene.json')
    write_new(out/'workflow.patch.json',dict(source_scene_sha256=digest(scene),changes=[dict(collection='groups',id='drawing-group',translate=[10,15],reason='Move the module, panel and text together, then refresh attached native connectors'),dict(collection='texts',id='repair-label',set=dict(text='Local correction: verified native connections and continuous routes'),reason='Record the reviewed return route')] ))
    scene=read_json(out/'topology.scene.json')
    write_new(out/'topology.patch.json',dict(source_scene_sha256=digest(scene),changes=[dict(collection='groups',id='models',translate=[15,10],reason='Move both model nodes while preserving branch and merge topology'),dict(collection='edges',id='feedback',set=dict(style=dict(color='7957A3',width=2,dash='dash',begin='diamond',end='open'),route=dict(orthogonal=True,waypoints=[[660,397],[660,340],[105,340]])),reason='Verify endpoint style and bend edits on a continuous dashed route')]))


if __name__=='__main__':
    main()
