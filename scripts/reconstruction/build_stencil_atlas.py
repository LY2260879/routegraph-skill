"""Compile the component sampler and the eight editable route examples to native render plans."""
import argparse
import json
from pathlib import Path

from diagram import compile_diagram
from route_layout import compile_route_spec
from stencils import PATTERNS, catalog

W, H = 1152, 648
FONTS = {"typography.latin_font": "Segoe UI", "typography.east_asian_font": "微软雅黑"}
INK, MUTED = "142E45", "50687C"
FAMILIES = [
    ("流程图基础形状", "FLOWCHART", "1C628F", "EAF4FA", [
        ("box","处理"), ("round_rect","子任务"), ("pill","起止"), ("diamond","判断"),
        ("parallelogram","输入输出"), ("hexagon","准备"), ("predefined_process","预定义过程"), ("cylinder","数据库"),
        ("document","文档"), ("multi_document","多份文档"), ("merge_node","A"), ("note","注释")]),
    ("人工操作与过程控制", "OPERATIONS", "006E68", "E1F4F0", [
        ("manual_input","人工输入"), ("manual_operation","人工操作"), ("alternate_process","备选处理"), ("delay","延时等待"),
        ("extract","提取"), ("merge","合并"), ("offpage","跨页引用"), ("display","屏幕显示")]),
    ("数据记录与存储", "STORAGE", "5C4C99", "F0EDFA", [
        ("punched_card","记录卡"), ("punched_tape","纸带记录"), ("internal_storage","内部存储"), ("stored_data","存储数据"),
        ("sequential_storage","顺序存储"), ("magnetic_disk","磁盘存储"), ("direct_storage","直接访问"), ("offline_storage","归档")]),
    ("科研分析组合组件", "RESEARCH", "A15122", "FFF2E7",
     [(key, entry["name"]) for key,entry in catalog().items() if key.startswith("sci.")]),
]
NOTES = {
    "calibration":"参考读数与原始读数共同用于拟合，验证样本独立接入评估环节。",
    "cascade":"两个筛选条件依次判断，分别保留每个阶段的排除信息。",
    "contrast":"两组分别计算指标，再将结果汇入同一个效应估计步骤。",
    "fanout":"一份清洗后的数据可供三种分析并行使用。",
    "feedback":"验证未达标时更新参数，虚线表示回到训练步骤。",
    "fusion":"三类来源先完成时空对齐，再写入融合数据集。",
    "handoff":"上排从左到右，转运后在下排从右到左完成接收、检测和报告。",
    "quality":"合格样品直接入库，异常样品进入人工复核流程。",
}


def caption(scene, key, text, box, size, color, align=1, bold=False, font="Segoe UI"):
    scene["texts"].append(dict(id=key, text=text, box=box, font_size=size, color=color, align=align,
                               font_latin=font, font_east_asian="微软雅黑", bold=bold, padding=[0]*4,
                               vertical_align="middle", z_order=35))


def rule(scene, key, box, color):
    scene["nodes"].append(dict(id=key, kind="box", box=box, fill=color, shadow=False, z_order=1, decorative=True))


def frame(scene, index, title, category, accent, footer):
    scene["canvas"] = [W,H]
    caption(scene,"series","ROUTEGRAPH    /    "+category,[50,22,790,21],12,accent,bold=True)
    caption(scene,"heading",title,[48,46,1000,52],29,INK,bold=True)
    caption(scene,"folio",f"{index:02d}   /   12",[956,50,144,40],16,MUTED,3)
    rule(scene,"top-rule",[52,112,W-104,1],"CBD8E1")
    rule(scene,"tab",[52,110,65,4],accent)
    rule(scene,"bottom-rule",[52,583,W-104,1],"CBD8E1")
    caption(scene,"note-line",footer,[50,591,W-100,38],13,MUTED)
    scene["expected_inventory"] = {k:[i["id"] for i in scene[k]] for k in ("nodes","texts","edges")}
    return scene


def sampler(index, backend):
    title,category,accent,fill,items=FAMILIES[index-1]
    rows=len(items)//4
    specs=[]
    for i,(key,label) in enumerate(items):
        specs.append(dict(id=key,stencil=key,cell=[i%4,i//4],text=label,stroke=accent,fill=fill,
                          font_size=15,color=INK,stroke_width=1.6,font_east_asian="微软雅黑"))
    spec=dict(schema_version="routegraph.route-spec.v1",layout_mode="stencil_grid",
              legend={"enabled":False},title=title,connections=[],
              grid=dict(columns=4,rows=rows,cell=[238,112],gap=[24,42],margins=[64,125,64,68]),
              tiers=[dict(type="row",role="default",nodes=specs)])
    scene=compile_route_spec(spec,measure_backend=backend,overrides=FONTS)
    pitch=450/rows
    for i,(key,label) in enumerate(items):
        cx,cy=183+(i%4)*262,123+pitch*((i//4)+.5)-13
        group=[n for n in scene["nodes"] if n["id"]==key or n.get("icon_owner")==key]
        x,y,w,h=group[0]["box"]
        old_center = y+h/2
        if key=="merge_node":
            w=h=56
        elif key.startswith("sci."):
            w,h=198,76
        else:
            w,h=(154,84) if key in {"extract","merge","offline_storage","diamond"} else (164,68)
            if key=="sequential_storage":
                w,h=130,92
        for n in group:
            b=n["box"]
            if n is group[0]:
                n["box"]=[cx-w/2,cy-h/2,w,h]
            else:
                b[0]+=cx-w/2-x
                b[1]+=cy-old_center
        caption(scene,"id-"+key,key,[cx-126,cy+(45 if rows==3 else 61),252,24],12,accent,2)
    for i in range(1,rows):
        rule(scene,"row-"+str(i),[52,124+pitch*i,W-104,0.7],"DFE7EC")
    return frame(scene,index,title,category,accent,"复制图形即可在 PowerPoint 中编辑。下方英文标识可直接填入节点的 stencil 字段。")


def example(index, key, backend):
    spec=json.loads((PATTERNS/(key+".spec.json")).read_text(encoding="utf-8"))
    spec["show_title"]=False
    spec["grid"]["margins"]=[0,0,0,0]
    spec["grid"]["gap"]=[84,74 if spec["grid"]["rows"]==3 else 134]
    for row in spec["tiers"]:
        for node in row["nodes"]:
            node.update(color=INK,stroke="296485",fill="EDF6FA",font_east_asian="微软雅黑")
            if node["stencil"]=="diamond":
                node.update(stroke="A95A1B",fill="FFF1DB")
            elif not any(e["source"]==node["id"] for e in spec["connections"]):
                node.update(stroke="00786F",fill="E0F4ED")
    scene=compile_route_spec(spec,measure_backend=backend,overrides=FONTS)
    width,height=scene["canvas"]
    if width>W-60 or height>440:
        raise ValueError(f"Example exceeds atlas bounds: {key} {width}x{height}")
    for obj in scene["nodes"]+scene["texts"]:
        obj["box"][0]+=(W-width)/2
        obj["box"][1]+=349-height/2
    return frame(scene,index,spec["title"],"PATTERNS    /    "+key.upper(),"006E68",NOTES[key])


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("out",type=Path)
    parser.add_argument("--measure-backend", choices=["heuristic","com"],default="com")
    args=parser.parse_args()
    args.out.mkdir(exist_ok=False,parents=True)
    for i,key in enumerate([None]*4+list(NOTES),1):
        scene=example(i,key,args.measure_backend) if key else sampler(i,args.measure_backend)
        path=args.out/f"{i:02d}.scene.json"
        plan=compile_diagram(scene,path,{})
        for name,obj in (("scene",scene),("plan",plan)):
            (args.out/f"{i:02d}.{name}.json").write_text(json.dumps(obj,ensure_ascii=False,indent=2),encoding="utf-8")
        print(i, key or "components", plan["warnings"], flush=True)


if __name__=="__main__":
    main()
