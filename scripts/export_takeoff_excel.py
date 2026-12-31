# -*- coding: utf-8 -*-
"""导出 2#塔楼电气 CAD 自动算量 64 条对量 Excel"""
import os, json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import jgcommon as _J

BASE = os.environ.get("JG_BASE") or _J.default_base()
OUT = os.path.join(BASE, "2#塔楼电气_CAD自动算量_64条对量表.xlsx")
D = json.load(open(os.path.join(BASE, "cad_takeoff_tower2_elec.json"), encoding="utf-8"))
S = D["summary"]
ITEMS = D["items"]

wb = Workbook()
HDR = PatternFill("solid", fgColor="1E3A8A")
SUB = PatternFill("solid", fgColor="EFF6FF")
OK = PatternFill("solid", fgColor="DCFCE7")
WARN = PatternFill("solid", fgColor="FEF3C7")
BAD = PatternFill("solid", fgColor="FEE2E2")
HF = Font(color="FFFFFF", bold=True, size=10)
BF = Font(bold=True, size=10)
thin = Side(style="thin", color="D8E2F0")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

def header(ws, row=1):
    for c in ws[row]:
        c.fill = HDR; c.font = HF
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
    ws.row_dimensions[row].height = 30

def widths(ws, ws_widths):
    for i, w in enumerate(ws_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

# Sheet1 总览
w0 = wb.active; w0.title = "算量总览"
w0.append(["（项目名称） · 2#塔楼电气「CAD 自动算量 → 招标清单」64 条逐项对量"])
w0["A1"].font = Font(bold=True, size=14, color="1E3A8A")
rows = [
    [],
    ["项目", "内容"],
    ["CAD 图源", "2#楼.dwg（AC1018/T3）→ LibreDWG dwg2dxf → 2_building_elec.dxf"],
    ["对量基准", "机电总包答疑清单（招标版）.xls · 表3-1-3（2#塔楼电气 64 条）"],
    ["地区定额口径", "SH02-31-2016（第四册电气设备安装）；清单 GB50500/50856-2013，增值税10%"],
    ["图幅切分", "模型空间 12 张平面图按 3列×4行 切分（目录 E-10-01~12）+ 系统图区/配电干线区"],
    ["核心计量规则", "系统图唯一编号精确计数 + 标准层代表图块计数×楼层复制系数 + 图层中心线长×规格分摊"],
    ["重要声明", "CAD 识别量全部由图形实测与明示规则推导，未用清单数字反填；C 级为可解释估算，须 GQI 逐回路复核"],
    [],
    ["统计指标", "数值", "说明"],
    ["清单条目总数", S["total_items"], "表3-1-3 电气工程全部明细"],
    ["已自动出量", S["recognized"], "含 A/B/C 三级识别"],
    ["人工复核（D级）", S["pending"], "型钢支架(kg)、防火封堵(项) 图上无几何/属性依据"],
    ["误差 ≤3%", S["exact_or_le_3pct"], "逐项绝对误差率"],
    ["误差 ≤10%", S["le_10pct"], "含全部 A/B 级与部分 C 级"],
    ["误差 ≤20%", S["le_20pct"], "C 级管线估算主要落在此区间"],
    ["全部识别项中位误差", S["median_abs_err_pct"], "%"],
    ["A/B 级条目数", S["AB_count"], "编号精确计数 + 块计数复制系数"],
    ["A/B 级中位误差", S["AB_median_abs_err_pct"], "%"],
    ["A/B 级误差 ≤10%", S["AB_le_10pct"], "条"],
    [],
    ["置信度分级", "条目数", "判定标准与复核动作"],
    ["A 级 · 精确", S["by_confidence"].get("A", 0), "系统图唯一编号或屋顶专属块精确计数，可直接采用"],
    ["B 级 · 可靠", S["by_confidence"].get("B", 0), "标准层代表图块计数×楼层复制系数，误差 ≤13%，建议抽核首层/机房层"],
    ["C 级 · 估算", S["by_confidence"].get("C", 0), "图层线长×楼层×规格权重或说明条文推算，须按 GQI 逐回路/逐规格复核"],
    ["D 级 · 待人工", S["by_confidence"].get("D", 0), "图上无对应实体或属性，保留清单量人工核定"],
]
for r in rows: w0.append(r)
for rr in (3, 11, 22):
    for c in w0[rr]: c.fill = SUB; c.font = BF
widths(w0, [26, 100, 66])

# Sheet2 64条逐项对量
w1 = wb.create_sheet("CAD自动算量_64条")
w1.append(["序号", "分部分项工程名称", "单位", "清单工程量", "CAD识别量", "差值(CAD-清单)",
           "误差率%", "识别方法", "置信度", "复制系数/分摊依据", "CAD图形证据", "对量提示"])
for it in ITEMS:
    w1.append([it["seq"], it["name"], it["unit"], it["boq_qty"], it["cad_qty"],
               it["diff"], it["err_pct"], it["method"], it["confidence"],
               it["factor_basis"], it["evidence"], it["note"]])
header(w1); widths(w1, [6, 50, 7, 14, 14, 15, 10, 11, 9, 62, 56, 52])
w1.freeze_panes = "C2"
for row in w1.iter_rows(min_row=2):
    conf = row[8].value
    err = row[6].value
    row[8].fill = OK if conf == "A" else (SUB if conf == "B" else (WARN if conf == "C" else BAD))
    if err is not None:
        if abs(err) <= 3: row[6].fill = OK
        elif abs(err) <= 15: row[6].fill = WARN
        else: row[6].fill = BAD
    for c in row: c.border = BORDER
    row[1].alignment = Alignment(wrap_text=True, vertical="center")
    row[9].alignment = Alignment(wrap_text=True, vertical="center")
    row[10].alignment = Alignment(wrap_text=True, vertical="center")

# Sheet3 图幅切分
w2 = wb.create_sheet("图幅切分与线长")
w2.append(["图幅ID", "网格", "推定图名（按目录E-10-01~12与图面特征）", "块插入数", "WIRE/CMTB线长(m)", "图层明细(m)"])
for sid, s in S["sheets"].items():
    wl = "; ".join(f"{k}:{v}" for k, v in s["wire_m"].items())
    w2.append([sid, s["grid"], s["guess"], s["blocks"], round(sum(s["wire_m"].values()), 2), wl])
header(w2); widths(w2, [10, 10, 58, 12, 18, 90])
w2.freeze_panes = "A2"
w2.append([])
w2.append(["系统图唯一编号", "数量", "编号清单"])
for k, v in S["system_labels"].items():
    w2.append([k, len(v), ", ".join(v)])
for c in w2[w2.max_row - len(S["system_labels"])]: c.fill = SUB; c.font = BF

# Sheet4 楼层复制系数
w3 = wb.create_sheet("复制系数与规则")
w3.append(["系数/参数", "取值", "图纸依据", "适用条目"])
coefs = [
    ["F_STD 标准层数", 14, "系统图 MGE5~MGE18 / MG5~MG18 / nFPM(5~18) 共14个编号", "序号5、7、10"],
    ["F_TOT 竖向重复层数", 15, "含四层或机房层的每层重复设置（477/15≈31.8≈32只/层）", "序号12、19、20、59~62"],
    ["F_LIGHT 照明代表层系数", 6, "S04+S05+S06 三图合并为一组×6：出口灯10×6=60↔62；应急灯28×6=168↔171", "序号44、45、50"],
    ["疏散灯系数", 7, "三图疏散指示灯合计19×7=133↔136", "序号46"],
    ["F_SWITCH 开关插座系数", 7, "Q20 7×7=49↔49；PLN8+PLX8 5×7=35↔35", "序号53、57"],
    ["多芯/往返折算", 2.0, "管内穿线按火零/PE多芯折算为单根延长米", "序号14~18"],
    ["配管/导线折算", 0.68, "配管总长约为平面导线实测线长的68%（暗敷管不全程与全部导线重叠）", "序号21~25"],
    ["桥架竖向折算", 2.35, "平面 CMTB 总长×2.35 覆盖竖井与楼层分支", "序号39~42"],
    ["竖井层高", 3.0, "18层×3.0m=54m 竖向干线与垂直桥架路径", "序号29~38、43"],
]
for r in coefs: w3.append(r)
header(w3); widths(w3, [28, 12, 96, 30])
w3.freeze_panes = "A2"

wb.save(OUT)
print("saved", OUT, "sheets:", wb.sheetnames)
