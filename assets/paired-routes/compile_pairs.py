"""Compile the original RouteGraph green and blue layouts with matched page sizes."""
import argparse
import json
from pathlib import Path
import sys
HERE=Path(__file__).resolve().parent
sys.path.insert(0,str(HERE.parents[1]/'scripts/reconstruction'))
from route_layout import compile_route_spec, _make_junction
from diagram import compile_diagram
from verify_diagram import classify_scene_diagnostics

def prepare(spec,backend):
    sc=compile_route_spec(spec,measure_backend=backend)
    is_green=spec["template"]=="modular-zoned"
    if is_green:
        # Links terminate outside the title bands. Never hide a branch behind a banner.
        bands=[p for p in sc["panels"] if p["id"].startswith("zone-zone")]
        for i,(a,b) in enumerate(zip(bands,bands[1:]),1):
            x,y,w,h=a["box"]
            cx=x+w/2
            base=y+h+3
            end=b["box"][1]-3
            if end-base<10:raise ValueError("Insufficient space between stages")
            start,stop=f'phase{i}-start',f'phase{i}-stop'
            sc["nodes"].extend([_make_junction(start,cx,base,.4,None),_make_junction(stop,cx,end,.4,None)])
            sc["edges"].append(dict(id=f"phase-{i}",kind="connector",source=dict(node=start,port="bottom"),
                                    target=dict(node=stop,port="top"),style_key="solid",z_order=5,
                                    meaning="阶段顺序"))
    for g in sc["groups"]:
        if any(k.endswith("__accent") for k in g["members"]):g["native_group"]=True
    # A common canvas for each family, preserving the original font and line widths.
    W,H=(860,790) if is_green else (1152,648)
    w,h=sc["canvas"]
    if w>W or h>H:raise ValueError("Use the standalone route_layout.py compiler for larger specs.")
    dx,dy=(W-w)/2,(H-h)/2
    if is_green: dx=W/2-bands[0]["box"][0]-bands[0]["box"][2]/2
    for obj in sc["nodes"]+sc["texts"]+sc["panels"]:
        obj["box"][0]+=dx
        obj["box"][1]+=dy
        if obj["id"]=="Title_Main":
            obj["box"][1]-=11 if is_green else 13
    for edge in sc["edges"]:
        for pt in edge.get("route",{}).get("waypoints",[]):
            pt[0]+=dx;pt[1]+=dy
    for cr in sc["crossings"]:
        cr["point"][0]+=dx;cr["point"][1]+=dy
    sc["canvas"]=[W,H]
    sc["expected_inventory"]={k:[v["id"] for v in sc[k]] for k in ("nodes","edges","texts")}
    return sc

def run(src,d,backend):
    sc=prepare(json.loads(src.read_text(encoding="utf8")),backend)
    name=src.name.split(".")[0]
    plan=compile_diagram(sc,d/(name+'.scene.json'),{})
    errors=classify_scene_diagnostics(sc)["errors"]+plan["warnings"]
    if errors:raise ValueError((src.name,errors))
    for e in plan["diagram"]["edges"]:
        for a,b in zip(e["points"],e["points"][1:]):
            if min(abs(a[0]-b[0]),abs(a[1]-b[1]))>.1:
                raise ValueError(f"Non-orthogonal edge {name} / {e['id']}")
    for k,data in [('scene',sc),('plan',plan)]:
        (d/(name+'.'+k+'.json')).write_text(json.dumps(data,ensure_ascii=False,indent=2),encoding="utf8")
    print(name,len(sc["nodes"]),len(sc["edges"]),flush=True)

if __name__=="__main__":
    ap=argparse.ArgumentParser()
    ap.add_argument("out",type=Path)
    ap.add_argument("--backend",default="com",choices=["com","heuristic"])
    ap.add_argument("--only",default="")
    args=ap.parse_args()
    args.out.mkdir(exist_ok=True,parents=True)
    for f in sorted(HERE.glob("*.spec.json"),reverse=True):
        if args.only and not f.name.startswith(args.only):continue
        run(f,args.out,args.backend)
