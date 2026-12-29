"""Render-plan generator for the optional black & gray gallery. The specs also compile on their own."""
from pathlib import Path
import argparse
import json
import sys

HERE=Path(__file__).resolve().parent
sys.path.insert(0,str(HERE.parents[1]/"scripts"/"reconstruction"))
from route_layout import compile_route_spec
from diagram import compile_diagram
from verify_diagram import classify_scene_diagnostics


def build(src,out,backend):
    spec=json.loads(src.read_text(encoding="utf8"))
    scene=compile_route_spec(spec,measure_backend=backend)
    width,height=scene["canvas"]
    # Centre without resizing native fonts or changing port assignments.
    dx,dy=(1100-width)/2,76+(580-height)/2
    if min(dx,dy-76)<0:
        raise ValueError("Content exceeds gallery page. Compile the spec directly for a flexible canvas.")
    for obj in scene["nodes"]+scene["texts"]+scene["panels"]:
        obj["box"][0]+=dx
        obj["box"][1]+=dy
    for edge in scene["edges"]:
        for pt in edge.get("route",{}).get("waypoints",[]):
            pt[0]+=dx
            pt[1]+=dy
    for cross in scene["crossings"]:
        cross["point"][0]+=dx
        cross["point"][1]+=dy
    scene["canvas"]=[1100,660]
    def label(key,text,box,size,color,align=1,bold=False):
        scene["texts"].append(dict(id=key,text=text,box=box,font_size=size,color=color,align=align,
              bold=bold,padding=[0]*4,vertical_align="middle",z_order=25,
              font_latin="Times New Roman",font_east_asian="黑体"))
    label("gallery-id",src.name[:2],[35,19,47,35],22,"FFFFFF",2,True)
    label("gallery-title",spec["title"],[100,14,490,44],23,"111111",1,True)
    label("gallery-topic",spec["description"],[590,18,475,38],15,"484848",3)
    for ident,box,fill in [("number",[35,19,47,35],"242424"),("rule",[35,72,1030,.8],"9E9E9E")]:
        scene["nodes"].append(dict(id="gallery-"+ident,box=box,kind="box",fill=fill,decorative=True,z_order=3))
    scene["expected_inventory"]={key:[x["id"] for x in scene[key]] for key in ("nodes","texts","edges")}
    plan=compile_diagram(scene,out/"page.scene.json",{})
    diag=classify_scene_diagnostics(scene)
    if plan["warnings"] or diag["errors"]:
        raise ValueError((src.name,plan["warnings"],diag["errors"]))
    for edge in plan["diagram"]["edges"]:
        for a,b in zip(edge["points"],edge["points"][1:]):
            if min(abs(a[0]-b[0]),abs(a[1]-b[1]))>.05:
                raise ValueError("Diagonal route: "+edge["id"])
    for k,data in [("scene",scene),("plan",plan)]:
        (out/(src.name[:2]+"."+k+".json")).write_text(json.dumps(data,ensure_ascii=False,indent=2),encoding="utf8")
    print(src.name,scene["metadata"]["text_measure_backend"],len(scene["edges"]),flush=True)


if __name__=="__main__":
    ap=argparse.ArgumentParser()
    ap.add_argument("output",type=Path)
    ap.add_argument("--backend",choices=["com","heuristic"],default="com")
    args=ap.parse_args()
    args.output.mkdir(parents=True,exist_ok=False)
    for f in sorted(HERE.glob("*.spec.json")):
        build(f,args.output,args.backend)
