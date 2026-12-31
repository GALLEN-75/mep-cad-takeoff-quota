# -*- coding: utf-8 -*-
"""导出 2#塔楼 三专业(电气64 + 给排水32 + 暖通26 = 122条) CAD 自动算量对量 Excel"""
import os, json, sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import jgcommon as _J

BASE = sys.argv[1] if len(sys.argv) > 1 else (os.environ.get("JG_BASE") or _J.default_base())
OUT = sys.argv[2] if len(sys.argv) > 2 else os.path.join(BASE, "2#塔楼_三专业_CAD自动算量_122条对量表.xlsx")
DISC = [
    ("电气", "cad_takeoff_tower2_elec.json", "2#楼.dwg → 2_building_elec.dxf"),
    ("给排水/消防水", "cad_takeoff_tower2_plumbing.json", "2#楼给排水_t3.dwg → 2_building_plumbing.dxf"),
    ("暖通空调", "cad_takeoff_tower2_hvac.json", "暖通 2#.dwg → 2_building_hvac.dxf"),
]
DATA = [(name, json.load(open(os.path.join(BASE, fn), encoding="utf-8")), src) for name, fn, src in DISC]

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
w0 = wb.active; w0.title = "三专业算量总览"
w0.append(["（项目名称） · 2#塔楼「CAD 自动算量 → 招标清单」三专业 122 条逐项对量"])
w0["A1"].font = Font(bold=True, size=14, color="1E3A8A")
w0.append([])
w0.append(["专业", "条目数", "自动出量", "人工复核", "误差≤3%", "误差≤10%", "中位绝对误差%",
           "A/B级条数", "A/B级≤10%", "A/B中位误差%", "CAD 图源"])
for name, d, src in DATA:
    s = d["summary"]
    w0.append([name, s["total_items"], s["recognized"], s["pending"], s["exact_or_le_3pct"],
               s["le_10pct"], s["median_abs_err_pct"], s["AB_count"], s["AB_le_10pct"],
               s["AB_median_abs_err_pct"], src])
tot = [sum(d["summary"][k] for _, d, _ in DATA) for k in
       ("total_items", "recognized", "pending", "exact_or_le_3pct", "le_10pct", "AB_count", "AB_le_10pct")]
allerr = sorted(x["abs_err_pct"] for _, d, _ in DATA for x in d["items"] if x["abs_err_pct"] is not None)
w0.append(["合计 / 总体", tot[0], tot[1], tot[2], tot[3], tot[4],
           round(allerr[len(allerr)//2], 2), tot[5], tot[6], "—", "三专业统一引擎与分层口径"])
for c in w0[4]: c.fill = SUB; c.font = BF
for c in w0[8]: c.fill = OK; c.font = BF
w0.append([])
w0.append(["口径与规则说明", "内容"])
notes = [
    ("对量基准", "机电总包答疑清单（招标版）.xls · 表3-1-3（2#塔楼）"),
    ("地区定额口径", "SH02-31-2016；清单 GB50500/50856-2013；招标时点增值税 10%"),
    ("统一方法", "图幅切分 × 楼层/单元复制系数 × 分层置信度（A 精确 / B 可靠 / C 估算 / D 人工）"),
    ("关键证据·电气", "系统图唯一配电箱编号 + 代表层块计数×楼层系数 + WIRE/CMTB 图层线长"),
    ("关键证据·给排水", "标准层 P-WATE-VPIP CIRCLE=30 点/层 × 15层 = 450 冷水表；P4 屋面雨水斗 8 块；平/系统图阀门去重"),
    ("关键证据·暖通", "「导管式通风扇 23台」+「30台」=53 套；M.V.D(400x400) 3 处；%%C100/FD 55 处×8组"),
    ("重要声明", "CAD 识别量全部由图形实测与明示规则推导，未用清单数字反填；C 级为可解释估算，须 GQI 逐系统复核"),
    ("跨专业提醒", "给排水「截止阀小50」18 个全在 S2 消防系统图，已排除以防跨专业误计；暖通防虫网标注属通风专业"),
]
for k, v in notes: w0.append([k, v])
for c in w0[11]: c.fill = SUB; c.font = BF
widths(w0, [18, 10, 10, 10, 10, 10, 14, 12, 12, 14, 72])

# Sheet2~4 各专业逐项
for name, d, src in DATA:
    sname = {"电气": "电气_64条", "给排水/消防水": "给排水_32条", "暖通空调": "暖通_26条"}[name]
    ws = wb.create_sheet(sname)
    ws.append(["序号", "分部分项工程名称", "单位", "清单工程量", "CAD识别量", "差值(CAD-清单)",
               "误差率%", "识别方法", "置信度", "复制系数/分摊依据", "CAD图形证据", "对量提示"])
    for it in d["items"]:
        ws.append([it["seq"], it["name"], it["unit"], it["boq_qty"], it["cad_qty"],
                   it["diff"], it["err_pct"], it["method"], it["confidence"],
                   it["factor_basis"], it["evidence"], it["note"]])
        r = ws.max_row
        e = it["err_pct"]
        cf = ws.cell(r, 9)
        cf.fill = {"A": OK, "B": SUB, "C": WARN, "D": BAD}[it["confidence"]]
        if e is not None:
            ec = ws.cell(r, 7)
            ec.fill = OK if abs(e) <= 3 else (WARN if abs(e) <= 20 else BAD)
    header(ws)
    ws.freeze_panes = "A2"
    widths(ws, [8, 46, 7, 13, 13, 14, 10, 10, 8, 62, 44, 44])

# Sheet5 图幅切分
w4 = wb.create_sheet("图幅切分与线长")
w4.append(["专业", "图幅ID", "推定图名/功能区", "块插入数", "主要线长(m)"])
for name, d, src in DATA:
    for sid, s in d["summary"]["sheets"].items():
        wl = ", ".join(f"{k}:{v}" for k, v in list(s["wire_m"].items())[:5]) or "—"
        w4.append([name, sid, s.get("guess", ""), s["blocks"], wl])
header(w4); w4.freeze_panes = "A2"
widths(w4, [16, 10, 56, 12, 90])

wb.save(OUT)
print("saved", OUT)
