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


VALID_ORDERS = {'source', 'top-to-bottom', 'left-to-right', 'auto'}


def _edge_endpoints(bindings):
    endpoints = {}
    for item in bindings or ():
        edge_idx = item['address'][0]
        endpoints.setdefault(edge_idx, {})[item['end']] = item['target'][0]
    return endpoints


def _is_tiny_anchor(unit):
    x0, y0, x1, y1 = unit['bounds']
    return not unit['name'].startswith('edge/') and (x1 - x0) <= 0.003 and (y1 - y0) <= 0.003


def _build_flow_groups(units, bindings):
    by_name = {u['name']: u['index'] for u in units}
    endpoints = _edge_endpoints(bindings)
    parent = {}

    def find_edge_host(prefix):
        if prefix in by_name:
            return by_name[prefix]
        for u in units:
            if u['name'].startswith(prefix + '-'):
                return u['index']
        return None

    for u in units:
        idx = u['index']
        name = u['name']
        if name.startswith('node/') and ('__accent' in name or '__badge' in name or '__icon' in name):
            base = name[len('node/'):].split('__', 1)[0]
            host = by_name.get('node/' + base)
            if host is None:
                host = by_name.get('group/grp-' + base)
            if host is not None and host != idx:
                parent[idx] = host
        elif name.startswith('panel/bg-') or name.startswith('panel/hdr-'):
            base = name.split('-', 1)[1]
            host = by_name.get('node/' + base)
            if host is None:
                host = by_name.get('group/grp-' + base)
            if host is not None and host != idx:
                parent[idx] = host
        elif name.startswith('text/label-'):
            edge_id = name[len('text/label-'):]
            host = find_edge_host('edge/' + edge_id)
            if host is not None and host != idx:
                parent[idx] = host
        elif name.startswith('panel/zonehdr-'):
            zone_id = name[len('panel/zonehdr-'):]
            host = by_name.get('panel/zone-' + zone_id)
            if host is not None and host != idx:
                parent[idx] = host
        elif name.startswith('text/ZoneTitle_'):
            zone_id = name[len('text/ZoneTitle_'):]
            host = by_name.get('panel/zone-' + zone_id)
            if host is not None and host != idx:
                parent[idx] = host
        elif name.startswith('text/leg-') and name.endswith('-text'):
            leg_id = name[len('text/'):-len('-text')]
            host = by_name.get(f'edge/{leg_id}-arrow')
            if host is not None and host != idx:
                parent[idx] = host

    # Bundle zero-area invisible junction/legend anchors with the earliest edge referencing them.
    anchor_edges = {}
    for edge_idx, ep in sorted(endpoints.items()):
        for target_idx in ep.values():
            if _is_tiny_anchor(units[target_idx]):
                anchor_edges.setdefault(target_idx, []).append(edge_idx)
    for u in units:
        idx = u['index']
        if idx in parent or not _is_tiny_anchor(u):
            continue
        if idx in anchor_edges:
            # Prefer stem/collector/arrow edge first so the anchor appears when the first segment draws.
            def edge_pref(ei):
                en = units[ei]['name']
                if en.endswith('-stem') or en.endswith('-collector') or en.endswith('-arrow'):
                    return (0, ei)
                return (1, ei)
            host = min(anchor_edges[idx], key=edge_pref)
            if host != idx:
                parent[idx] = host
        elif u['name'].startswith('node/leg-'):
            parts = u['name'][len('node/'):].rsplit('-', 1)
            host = by_name.get(f'edge/{parts[0]}-arrow')
            if host is not None and host != idx:
                parent[idx] = host

    def root_of(idx):
        seen = set()
        cur = idx
        while cur in parent and cur not in seen:
            seen.add(cur)
            cur = parent[cur]
        return cur

    children = {}
    for u in units:
        idx = u['index']
        r = root_of(idx)
        children.setdefault(r, [])
        if idx != r:
            children[r].append(idx)

    def child_order(idx):
        name = units[idx]['name']
        if _is_tiny_anchor(units[idx]):
            return (0, idx)
        if name.startswith('panel/zonehdr-'):
            return (1, idx)
        if name.startswith('text/ZoneTitle_'):
            return (2, idx)
        if '__accent' in name:
            return (3, idx)
        if '__badge' in name:
            return (4, idx)
        return (5, idx)

    groups = []
    for host_idx, subs in children.items():
        ordered = [host_idx] + sorted(subs, key=child_order)
        groups.append((host_idx, ordered))
    return groups, endpoints


def _edge_span(unit, units, endpoints):
    trace = unit.get('trace')
    if trace and len(trace) >= 2:
        return trace[0], trace[-1]
    ep = endpoints.get(unit['index'])
    x0, y0, x1, y1 = unit['bounds']
    if ep:
        s_idx, t_idx = ep.get('source'), ep.get('target')
        sx = (units[s_idx]['bounds'][0] + units[s_idx]['bounds'][2]) / 2 if s_idx is not None else x0
        sy = units[s_idx]['bounds'][3] if s_idx is not None and not _is_tiny_anchor(units[s_idx]) else y0
        tx = (units[t_idx]['bounds'][0] + units[t_idx]['bounds'][2]) / 2 if t_idx is not None else x1
        ty = units[t_idx]['bounds'][1] if t_idx is not None and not _is_tiny_anchor(units[t_idx]) else y1
        return (sx, sy), (tx, ty)
    return (x0, y0), (x1, y1)


def _resolve_order(units, order, canvas=None):
    if order != 'auto':
        return order
    if any(u['name'].startswith('panel/stagezone-') for u in units):
        return 'left-to-right'
    if canvas and canvas[1] > 0 and (canvas[0] / canvas[1]) >= 1.6:
        return 'left-to-right'
    return 'top-to-bottom'


def _sort_flow_groups(units, bindings, direction):
    groups, endpoints = _build_flow_groups(units, bindings)

    def is_title(u):
        x0, y0, x1, y1 = u['bounds']
        name = u['name']
        return name.startswith('text/Title') or (
            name.startswith('text/') and y0 < 0.14 and (x1 - x0) > 0.35 and not name.startswith('text/ZoneTitle_')
        )

    def is_legend(u):
        name = u['name']
        return name.startswith('edge/leg-') or name.startswith('text/leg-') or name.startswith('node/leg-')

    def ttb_key(item):
        host_idx, _ = item
        u = units[host_idx]
        name = u['name']
        x0, y0, x1, y1 = u['bounds']
        if is_title(u):
            return (0, round(y0, 3), 0, round(x0, 3), host_idx)
        if is_legend(u):
            return (1, round(y0, 3), 0, round(x0, 3), host_idx)
        if name.startswith('panel/'):
            anchor_y, role = y0, 0.0
        elif name.startswith('edge/') or host_idx in endpoints:
            (_, ys), (_, ye) = _edge_span(u, units, endpoints)
            is_feedback = (ys > ye + 0.05) or ('feedback' in name.lower())
            if is_feedback:
                anchor_y, role = max(ys, y1 - 0.015), 3.0
            else:
                anchor_y = ys
                if name.endswith('-collector') or name.endswith('-stem'):
                    role = 2.0
                elif '-out' in name:
                    role = 2.2
                else:
                    role = 2.1
        else:
            anchor_y, role = y0, 1.0
        y_bin = int(round(anchor_y / 0.010))
        return (2, y_bin, role, round(x0, 3), host_idx)

    if direction == 'top-to-bottom':
        return sorted(groups, key=ttb_key)

    # Left-to-right stage/column flow: Title -> Legend -> Columns left-to-right (top-to-bottom within each column).
    stage_panels = sorted(
        [u for u in units if u['name'].startswith('panel/stagezone-')],
        key=lambda u: u['bounds'][0],
    )
    col_ranges = [(u['bounds'][0], u['bounds'][2]) for u in stage_panels]

    def ltr_key(item):
        host_idx, _ = item
        u = units[host_idx]
        name = u['name']
        x0, y0, x1, y1 = u['bounds']
        if is_title(u):
            return (0, 0, round(y0, 3), 0, round(x0, 3), host_idx)
        if is_legend(u):
            return (1, 0, round(y0, 3), 0, round(x0, 3), host_idx)
        is_edge = name.startswith('edge/') or host_idx in endpoints
        if is_edge:
            (xs, ys), (xe, ye) = _edge_span(u, units, endpoints)
            is_feedback = (xs > xe + 0.08) or ('feedback' in name.lower())
            anchor_x = max(xs, x1) if is_feedback else xs
            anchor_y = ys
            role = 3.0 if is_feedback else 2.0
        elif name.startswith('panel/'):
            anchor_x, anchor_y, role = (x0 + x1) / 2, y0, 0.0
        else:
            anchor_x, anchor_y, role = (x0 + x1) / 2, y0, 1.0

        if col_ranges:
            col = min(range(len(col_ranges)), key=lambda i: 0.0 if col_ranges[i][0] <= anchor_x <= col_ranges[i][1]
                      else min(abs(anchor_x - col_ranges[i][0]), abs(anchor_x - col_ranges[i][1])))
            col_rank = col * 2
            if is_edge and not (col_ranges[col][0] - 0.01 <= x0 and x1 <= col_ranges[col][1] + 0.01):
                col_rank = col * 2 + 1
        else:
            col_rank = int(round(anchor_x / 0.08))
        y_bin = int(round(anchor_y / 0.010))
        return (2, col_rank, y_bin, role, round(x0, 3), host_idx)

    return sorted(groups, key=ltr_key)


def plan_waves(units, mode='progressive', cursors=12, batch_size=1, max_waves=60, order='source', bindings=None, canvas=None):
    if mode not in {'instant', 'progressive', 'swarm'}:
        raise ValueError('Unknown playback mode')
    if order not in VALID_ORDERS:
        raise ValueError('Unknown playback order')
    if not isinstance(cursors, int) or not 2 <= cursors <= 30:
        raise ValueError('cursors must be 2..30')
    if not isinstance(batch_size, int) or batch_size < 1 or not isinstance(max_waves, int) or max_waves < 1:
        raise ValueError('Batch size and wave limit must be positive integers')
    if not units:
        raise ValueError('No drawing units')
    resolved_order = _resolve_order(units, order, canvas=canvas)
    if mode == 'instant':
        return [[dict(cursor=0, indices=list(range(len(units))), bounds=units[0]['bounds'], trace=units[0].get('trace'))]]
    if mode != 'swarm':
        if resolved_order == 'source':
            return [[dict(cursor=0, indices=list(range(start, min(start + batch_size, len(units)))),
                          bounds=units[start]['bounds'], trace=units[start].get('trace'))]
                    for start in range(0, len(units), batch_size)]
        groups = _sort_flow_groups(units, bindings, resolved_order)
        waves = []
        for start in range(0, len(groups), batch_size):
            chunk = groups[start:start + batch_size]
            host_idx = chunk[0][0]
            indices = [idx for _, members in chunk for idx in members]
            waves.append([dict(cursor=0, indices=indices, bounds=units[host_idx]['bounds'],
                               trace=units[host_idx].get('trace'))])
        return waves
    # Contiguous spatial slices keep lane workloads balanced and preserve local source or flow order.
    if resolved_order == 'source':
        lane_order = sorted(range(len(units)), key=lambda i: ((units[i]['bounds'][0]+units[i]['bounds'][2])/2,
                                                              (units[i]['bounds'][1]+units[i]['bounds'][3])/2))
        lanes = [[] for _ in range(cursors)]
        for rank, index in enumerate(lane_order):
            lane = min(cursors - 1, rank * cursors // len(lane_order))
            lanes[lane].append(index)
        for lane in lanes:
            lane.sort()
        count = min(max_waves, max(len(lane) for lane in lanes))
        waves = []
        for step in range(count):
            jobs = []
            for cursor, lane in enumerate(lanes):
                indices = lane[step*len(lane)//count:(step+1)*len(lane)//count]
                if indices:
                    jobs.append(dict(cursor=cursor, indices=indices, bounds=units[indices[-1]]['bounds'], trace=units[indices[-1]].get('trace')))
            waves.append(jobs)
        return waves

    # Flow-ordered swarm: sweep wave-by-wave in logical order, assigning cursors spatially within each wave.
    groups = _sort_flow_groups(units, bindings, resolved_order)
    axis = 0 if resolved_order == 'top-to-bottom' else 1
    wave_count = min(max_waves, max(1, math.ceil(len(groups) / cursors)))
    waves = []
    for step in range(wave_count):
        chunk = groups[step * len(groups) // wave_count : (step + 1) * len(groups) // wave_count]
        if not chunk:
            continue
        # Distribute this wave's atomic groups across up to `cursors` cursors ordered left-to-right (or top-to-bottom).
        ordered_chunk = sorted(chunk, key=lambda item: (
            (units[item[0]]['bounds'][axis] + units[item[0]]['bounds'][axis + 2]) / 2,
            units[item[0]]['bounds'][1 - axis],
        ))
        k = min(cursors, len(ordered_chunk))
        jobs = []
        for cursor in range(k):
            sub = ordered_chunk[cursor * len(ordered_chunk) // k : (cursor + 1) * len(ordered_chunk) // k]
            if sub:
                indices = [idx for _, members in sub for idx in members]
                host_idx = sub[-1][0]
                jobs.append(dict(cursor=cursor, indices=indices, bounds=units[host_idx]['bounds'], trace=units[host_idx].get('trace')))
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
