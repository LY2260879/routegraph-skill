"""Read native PowerPoint drawing units and plan reproducible presentation waves."""
import math
import posixpath
from pathlib import Path
import xml.etree.ElementTree as ET
import zipfile

from verify import NS, native_bounds

TAGS = {'sp', 'grpSp', 'cxnSp'}


def native_trace(shape, canvas):
    if shape.tag.endswith('}grpSp'):
        return None
    transform=shape.find('p:spPr/a:xfrm',NS)
    path=shape.find('p:spPr/a:custGeom/a:pathLst/a:path',NS)
    if transform is None or path is None:
        return None
    off,ext=transform.find('a:off',NS),transform.find('a:ext',NS)
    x,y,w,h=[int(value)/12700 for value in (off.get('x'),off.get('y'),ext.get('cx'),ext.get('cy'))]
    angle=math.radians(int(transform.get('rot','0'))/60000)
    pw,ph=max(1,int(path.get('w'))),max(1,int(path.get('h')))
    def point(raw):
        px,py=int(raw.get('x'))/pw*w,int(raw.get('y'))/ph*h
        if transform.get('flipH')=='1':px=w-px
        if transform.get('flipV')=='1':py=h-py
        dx,dy=px-w/2,py-h/2
        return [(x+w/2+dx*math.cos(angle)-dy*math.sin(angle))/canvas[0],
                (y+h/2+dx*math.sin(angle)+dy*math.cos(angle))/canvas[1]]
    result=[]
    for command in path:
        kind=command.tag.rsplit('}',1)[-1]
        points=[point(p) for p in command.findall('a:pt',NS)]
        if kind in {'moveTo','lnTo'}:
            result.extend(points)
        elif kind=='cubicBezTo' and result:
            start=result[-1]
            a,b,end=points
            for index in range(1,9):
                t=index/8
                result.append([(1-t)**3*start[j]+3*(1-t)**2*t*a[j]+3*(1-t)*t*t*b[j]+t**3*end[j] for j in range(2)])
        elif kind=='close' and result:
            result.append(result[0])
        else:
            return None
    return result if len(result)>1 else None


def read_units(path, slide=1):
    path = Path(path)
    with zipfile.ZipFile(path) as package:
        presentation = ET.fromstring(package.read('ppt/presentation.xml'))
        size = presentation.find('p:sldSz', NS)
        canvas = [int(size.get(key))/12700 for key in ('cx', 'cy')]
        slide_ids=list(presentation.find('p:sldIdLst',NS))
        if not 1<=slide<=len(slide_ids):
            raise ValueError('Slide number is outside the presentation')
        relationship=slide_ids[slide-1].get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
        relations=ET.fromstring(package.read('ppt/_rels/presentation.xml.rels'))
        target=next(r.get('Target') for r in relations if r.get('Id')==relationship)
        member=target.lstrip('/') if target.startswith('/') else posixpath.normpath('ppt/'+target)
        root = ET.fromstring(package.read(member))
        if root.findall('.//p:pic', NS) or root.findall('.//p:graphicFrame', NS):
            raise ValueError('Playback input requires native shapes, groups and text')
    units = []
    objects = {}
    bindings = []

    def visit(shape, address):
        props = shape.find('.//p:cNvPr', NS)
        source_id = props.get('id')
        if source_id in objects:
            raise ValueError('Duplicate native object ID')
        objects[source_id] = address
        if shape.tag.endswith('}cxnSp'):
            connection = shape.find('p:nvCxnSpPr/p:cNvCxnSpPr', NS)
            for tag, end in (('stCxn', 'source'), ('endCxn', 'target')):
                item = connection.find('a:'+tag, NS)
                if item is not None:
                    bindings.append(dict(address=address, end=end, target_id=item.get('id'), site=int(item.get('idx'))+1))
        if shape.tag.endswith('}grpSp'):
            children = [child for child in shape if child.tag.rsplit('}', 1)[-1] in TAGS]
            for index, child in enumerate(children, 1):
                visit(child, address+[index])

    for shape in root.find('p:cSld/p:spTree', NS):
        if shape.tag.rsplit('}', 1)[-1] not in TAGS:
            continue
        name = shape.find('.//p:cNvPr', NS).get('name')
        if not name or name in {item['name'] for item in units}:
            raise ValueError('Top-level drawing units need unique names')
        x,y,w,h = native_bounds(shape)
        unit = dict(index=len(units), name=name, bounds=[x/canvas[0],y/canvas[1],(x+w)/canvas[0],(y+h)/canvas[1]])
        trace=native_trace(shape,canvas)
        if trace:
            unit['trace']=trace
        units.append(unit)
        visit(shape, [unit['index']])
    if not units:
        raise ValueError('Slide contains no native drawing units')
    for binding in bindings:
        if binding['target_id'] not in objects:
            raise ValueError('Connector refers to a missing native object')
        binding['target'] = objects[binding.pop('target_id')]
    counts=dict(slides=1)
    for tag,key in (('sp','native_shapes'),('grpSp','groups'),('cxnSp','connectors'),('pic','pictures'),('graphicFrame','graphic_frames')):
        counts[key]=len(root.findall('.//p:'+tag,NS))
    texts=[]
    arrows={}
    for shape in root.findall('.//p:sp',NS):
        body=shape.find('p:txBody',NS)
        if body is not None and body.findall('.//a:t',NS):
            texts.append(''.join(t.text or '' for t in body.findall('.//a:t',NS)))
    for shape in root.findall('.//p:sp',NS)+root.findall('.//p:cxnSp',NS):
        end=shape.find('p:spPr/a:ln/a:tailEnd',NS)
        if end is not None and end.get('type') not in {None,'none'}:
            arrows[shape.find('.//p:cNvPr',NS).get('name')]=end.get('type')
    counts['text_shapes']=len(texts)
    return dict(canvas=canvas, units=units, bindings=bindings,counts=counts,texts=texts,arrow_shapes=arrows)


def plan_waves(units, mode='progressive', cursors=12, batch_size=1, max_waves=60):
    if mode not in {'instant', 'progressive', 'swarm'}:
        raise ValueError('Unknown playback mode')
    if not isinstance(cursors, int) or not 2 <= cursors <= 30:
        raise ValueError('cursors must be 2..30')
    if not isinstance(batch_size, int) or batch_size < 1 or not isinstance(max_waves, int) or max_waves < 1:
        raise ValueError('Batch size and wave limit must be positive integers')
    if not units:
        raise ValueError('No drawing units')
    if mode != 'swarm':
        size = len(units) if mode == 'instant' else batch_size
        return [[dict(cursor=0, indices=list(range(start,min(start+size,len(units)))), bounds=units[start]['bounds'],trace=units[start].get('trace'))]
                for start in range(0,len(units),size)]
    # Contiguous spatial slices keep lane workloads balanced and preserve local source order.
    order = sorted(range(len(units)), key=lambda i: ((units[i]['bounds'][0]+units[i]['bounds'][2])/2,
                                                    (units[i]['bounds'][1]+units[i]['bounds'][3])/2))
    lanes = [[] for _ in range(cursors)]
    for rank,index in enumerate(order):
        lane = min(cursors-1,rank*cursors//len(order))
        lanes[lane].append(index)
    for lane in lanes:
        lane.sort()
    count = min(max_waves,max(len(lane) for lane in lanes))
    waves = []
    for step in range(count):
        jobs = []
        for cursor,lane in enumerate(lanes):
            indices = lane[step*len(lane)//count:(step+1)*len(lane)//count]
            if indices:
                jobs.append(dict(cursor=cursor,indices=indices,bounds=units[indices[-1]]['bounds'],trace=units[indices[-1]].get('trace')))
        waves.append(jobs)
    return waves


def perimeter(bounds, progress):
    left,top,right,bottom = bounds
    width,height = max(.001,right-left),max(.001,bottom-top)
    distance = min(1,max(0,progress))*2*(width+height)
    for start,end,length in (((left,top),(right,top),width),((right,top),(right,bottom),height),
                              ((right,bottom),(left,bottom),width),((left,bottom),(left,top),height)):
        if distance <= length:
            fraction = distance/length
            return tuple(a+(b-a)*fraction for a,b in zip(start,end))
        distance -= length
    return left,top


def cursor_position(job, progress):
    points=job.get('trace')
    if not points:
        return perimeter(job['bounds'],progress)
    lengths=[math.dist(a,b) for a,b in zip(points,points[1:])]
    distance=min(1,max(0,progress))*sum(lengths)
    for start,end,length in zip(points,points[1:],lengths):
        if length and distance<=length:
            return tuple(a+(b-a)*distance/length for a,b in zip(start,end))
        distance-=length
    return points[-1]
