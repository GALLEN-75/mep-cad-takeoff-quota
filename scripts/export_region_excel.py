# -*- coding: utf-8 -*-
"""导出 1#裙房地上 + 地库 CAD 自动算量对量 Excel（含图幅配置表与疑点表）"""
import os, json, sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import jgcommon as _J

BASE = sys.argv[1] if len(sys.argv) > 1 else (os.environ.get("JG_BASE") or _J.default_base())
OUT = sys.argv[2] if len(sys.argv) > 2 else os.path.join(BASE, "1#裙房与地库_CAD自动算量_对量表.xlsx")
REG = os.path.join(BASE, "cad_takeoff_region_pod_parking.json")
CFG = os.path.join(BASE, "pod_parking_sheets.json")

res = json.load(open(REG, encoding="utf-8"))
cfg = json.load(open(CFG, encoding="utf-8"))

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


# ---------------- Sheet1 总览 ----------------
w0 = wb.active; w0.title = "总览"
w0.append(["（项目名称） · 1#裙房地上 + 地库「CAD 自动算量 → 招标清单」逐项对量"])
w0["A1"].font = Font(bold=True, size=14, color="1E3A8A")
w0.append(["图幅口径：裙房与地库为逐层/分区独立出图，无标准层代表图；每张图幅复制系数 F=1.0，各层直接相加（与 2#/3#/8# 塔楼的「标准层代表图×楼层系数」不同）"])
w0.append([])
w0.append(["单体", "清单条目", "自动出量(A/B/C)", "仅参考(C-)", "人工复核(D)", "A 级", "B 级", "C 级",
           "完全一致", "误差≤10%", "误差≤25%", "中位绝对误差%", "自动出量占比%"])
for b in ("1#裙房地上", "地库"):
    s = res["summary"][b]
    w0.append([b, s["total"], s["computed"], s["reference_only"], s["D"], s["A"], s["B"], s["C"],
               s["exact"], s["le10"], s["le25"], s["median_abs_err"],
               round(s["computed"] / s["total"] * 100, 1)])
tot = {k: sum(res["summary"][b][k] for b in ("1#裙房地上", "地库")) for k in
       ("total", "computed", "reference_only", "D", "A", "B", "C", "exact", "le10", "le25")}
w0.append(["合计", tot["total"], tot["computed"], tot["reference_only"], tot["D"], tot["A"], tot["B"], tot["C"],
           tot["exact"], tot["le10"], tot["le25"], 0.0, round(tot["computed"] / tot["total"] * 100, 1)])
for c in w0[4]: c.fill = SUB; c.font = BF
for c in w0[6]: c.fill = OK; c.font = BF
w0.append([])
w0.append(["分专业覆盖", "清单条目", "自动出量", "说明"])
for b in ("1#裙房地上", "地库"):
    s = res["summary"][b]
    for d, n in s["by_disc"].items():
        c = s["computed_by_disc"].get(d, 0)
        if c and d == "暖通空调":
            desc = "暖通设备表（目录、设备表1~4、详图）逐台列编号+数量，与清单一致者入 A 级"
        elif c:
            desc = "配电箱编号存在性核对 + 照明器具块计数(扣图例占位)"
        else:
            desc = "本轮未建立可靠规则，转人工（风口/风阀块匿名无规格属性；给排水阀件与管径无就近关系）"
        w0.append([f"{b} · {d}", n, c, desc])
w0.append([])
w0.append(["口径与规则", "内容"])
notes = [
    ("对量基准", "机电总包答疑清单（招标版）.xls · 表3-1-1（1#裙房地上 1185 条）/ 表3-1-2（地库 957 条）"),
    ("地区定额口径", "SH02-31-2016《上海市安装工程预算定额》；清单 GB50500/50856-2013；招标时点增值税 10%"),
    ("图幅与复制系数", cfg["rule"]),
    ("A 级 · 配电箱/柜/屏", "取清单名称中的设备编号（TAG，允许数字开头如 2F3PFS、1F1PJDE），在照明+电力图幅文字中逐编号做存在性核对并去重计数；不采用清单数量"),
    ("单编号多台(TAG_MULTI)", "图上仅命中 1 个编号而清单为多台（同编号多楼层/多分区复用）→ 不猜数量，转 D 级人工"),
    ("B 级 · 照明器具", "照明平面图块计数 − 图例区占位（裙房每块型每图 1 个×4 张=4；地库每块型每图 4 个×3 张=12），逐块型扣减下限 0；误差≤10% 记 B、≤25% 记 C、>25% 记 C-（仅参考）"),
    ("D 级 · 其余", "桥架/电缆/电线/电管按规格量取需 GQI 或图层线长建模；给排水阀件与暖通风口需按规格标注联动，本轮未建立规则的一律转人工，不编造数量"),
    ("防反填声明", "全部 CAD 识别量由图形计数与明示规则推导；清单数字仅用于事后误差比对，未参与任何系数或数量的确定"),
    ("暖通设备表", "补提暖通图 12 张（3P/4P/5P 平面、地库平时 B1P/B2P/JFP、人防 B1P、主机系统图、说明、目录设备表），从设备表解析出 55 个设备编号/61 台；33 条与清单台数一致入 A 级，17 条不一致（排烟风机设备表 1 台/编号 vs 清单 4~5 台）转人工"),
    ("已知偏差", "① 裙房「吸顶灯（应急）」图上块 1070 只而清单 217 只（+391%），属清单口径与图块归类差异，仅作参考；② 地库应急/隔爆类荧光灯 CAD 块计数系统性低于清单 30~50%；③ 地库开关/插座类图块与清单口径不一致（清单含暗装/防溅分列）；④ 暖通设备表与清单对 SEF/B、SEF/C、SEF/D 系列排烟风机台数不一致（1 vs 4~5），转人工"),
]
for k, v in notes:
    w0.append([k, v])
for c in w0[w0.max_row - len(notes)]: c.fill = SUB; c.font = BF
widths(w0, [24, 12, 16, 14, 12, 8, 8, 8, 10, 10, 10, 14, 14])

# ---------------- Sheet2/3 逐项 ----------------
for b, sname in (("1#裙房地上", "1#裙房地上_1185条"), ("地库", "地库_957条")):
    ws = wb.create_sheet(sname)
    ws.append(["序号", "专业", "分部分项工程名称", "单位", "清单工程量", "CAD识别量", "差值(CAD-清单)",
               "误差率%", "识别方法", "置信度", "图幅/复制系数依据", "CAD图形证据", "对量提示"])
    for it in res["buildings"][b]:
        diff = None if it["cad_qty"] is None else round(it["cad_qty"] - it["qty"], 2)
        ws.append([it["k"], it["discipline"], it["name"], it["unit"], it["qty"], it["cad_qty"], diff,
                   it["err_pct"], it["method"], it["confidence"], it["basis"], it["evidence"], it["note"]])
        r = ws.max_row
        cf = ws.cell(r, 10)
        cf.fill = {"A": OK, "B": SUB, "C": WARN, "C-": BAD, "D": BAD}[it["confidence"]]
        cf.alignment = Alignment(horizontal="center")
        if it["err_pct"] is not None:
            ec = ws.cell(r, 8)
            ec.fill = OK if abs(it["err_pct"]) <= 3 else (WARN if abs(it["err_pct"]) <= 20 else BAD)
    header(ws)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:M{ws.max_row}"
    widths(ws, [6, 12, 40, 6, 11, 11, 12, 9, 14, 8, 34, 60, 44])

# ---------------- Sheet4 图幅配置 ----------------
w3 = wb.create_sheet("图幅与复制系数")
w3.append(["单体", "专业/角色", "楼层/分区", "文件名", "复制系数F", "图例占位/块型", "实体数",
           "块插入数", "块型数", "文字种数", "本轮用于算量"])
for s in sorted(cfg["sheets"], key=lambda x: (x["building"], x["role"], x["floor_zone"])):
    w3.append([s["building"], s["role"], s["floor_zone"], s["file"], s["replication_factor"],
               s["legend_placeholder"], s["entities"], s["inserts"], s["block_types"], s["text_types"],
               "是" if s.get("used") else "否"])
    r = w3.max_row
    if s.get("used"):
        w3.cell(r, 11).fill = OK
        w3.cell(r, 1).fill = SUB
header(w3)
w3.freeze_panes = "A2"
w3.auto_filter.ref = f"A1:K{w3.max_row}"
widths(w3, [14, 16, 24, 44, 9, 13, 9, 9, 7, 9, 12])
leg = cfg["legend_placeholders"]
w3.append([])
w3.append(["图例占位依据", f"1#裙房地上：{leg['1#裙房地上']['basis']}（{leg['1#裙房地上']['sheets']} 张照明图）",
           f"地库：{leg['地库']['basis']}（{leg['地库']['sheets']} 张照明图，含夹层）"])

# ---------------- Sheet5 疑点 ----------------
w4 = wb.create_sheet("疑点与复核清单")
w4.append(["单体", "序号", "专业", "清单名称", "单位", "清单量", "CAD量", "误差率%", "类型", "说明"])
flags = []
for b in ("1#裙房地上", "地库"):
    for it in res["buildings"][b]:
        if it["confidence"] == "C-":
            flags.append((b, it, "偏差>25%", "仅作参考：图形计数与清单口径存在系统性差异，须 GQI 复核"))
        elif it["method"] == "SCHED_MISMATCH":
            flags.append((b, it, "设备表≠清单台数", it["note"] + "；" + it["evidence"]))
        elif it["method"] == "TAG_MULTI":
            flags.append((b, it, "单编号多台", it["note"]))
        elif it["confidence"] == "D" and it["discipline"] == "电气" and it["method"] == "NONE":
            flags.append((b, it, "无编号配电箱/未建模", it["note"]))
for b, it, typ, desc in flags:
    w4.append([b, it["k"], it["discipline"], it["name"], it["unit"], it["qty"], it["cad_qty"], it["err_pct"], typ, desc])
header(w4)
w4.freeze_panes = "A2"
w4.auto_filter.ref = f"A1:J{w4.max_row}"
widths(w4, [14, 6, 12, 40, 6, 10, 10, 9, 16, 60])

wb.save(OUT)
print("saved", OUT)
print("flags", len(flags), "sheets", wb.sheetnames)
