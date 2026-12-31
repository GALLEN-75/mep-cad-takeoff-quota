# -*- coding: utf-8 -*-
"""2#塔楼电气：业主清单口径 + 上海2016定额口径 + CAD识别证据 双轨成果表"""
import json, os, re
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import jgcommon as _J

BASE = os.environ.get("JG_BASE") or _J.default_base()
OUT = os.path.join(BASE, "2#塔楼电气_双轨工程量与定额对照表.xlsx")

baseline = json.load(open(os.path.join(BASE, "gc_boq_baseline.json"), encoding="utf-8"))
mapping = json.load(open(os.path.join(BASE, "gc_quota_mapping.json"), encoding="utf-8"))
survey = json.load(open(os.path.join(BASE, "2_building_elec_survey.json"), encoding="utf-8"))
blocks = survey["insert_blocks_top"]

items = [x for x in baseline["items"] if x["building"] == "2#塔楼" and x["discipline"] == "电气"]
mmap = {(x["building"], x["seq"], x["name"]): x["mapping"] for x in mapping["items"]}

# CAD 块证据与识别方式
CAD_EVIDENCE = {
    r"配电箱|控制箱|自切箱|电表箱|分线箱": ("Q-照明配电箱 / Q-双电源自切控制箱 / Q-动力配电箱", "块计数+楼层系数",
        "系统图区 Q-双电源自切控制箱 14 个 ↔ MGEn(5~18) 14 台；甲供箱体仅计安装费"),
    r"局部等电位端子箱": ("Q-等电位联结端子箱", "块计数×复制系数",
        "全图 32 个，标准层约 32 只 × 15 层 ≈ 480，与清单 477 差 3 只需核首层/机房层"),
    r"接地端子箱": ("Q-等电位联结端子箱 / 接地系统图", "块计数+人工复核",
        "清单 75 只，与等电位端子箱块名近似，须按图例区分"),
    r"热镀锌接地钢板": ("设计说明文字标注", "规则推算",
        "说明「每层底边离地0.5m处设一块」，须按引下点数×层数核算"),
    r"航空障碍灯": ("Q-航空障碍灯（光电型）", "块精确计数",
        "屋顶专属，复制系数 1，6↔6 精确命中"),
    r"出口指示灯": ("Q-安全出口灯1", "块计数×复制系数", "全图 11 个，分布于代表层图幅，须乘适用楼层数"),
    r"楼层显示灯": ("Q-楼层显示灯", "块计数×复制系数", "全图 7 个，须乘适用楼层数"),
    r"疏散标志灯": ("Q-疏散指示灯（单向）等", "块计数×复制系数", "单向 19 个，另有其它方向/吊装块，汇总后乘楼层系数"),
    r"应急灯|荧光灯|节能灯|壁灯": ("Q-吸顶灯（应急）/ Q-吸顶灯 / Q-平灯座（壁装）", "块计数×复制系数",
        "应急吸顶灯 29 个，须按灯具类型与楼层系数拆分"),
    r"开关|插座|接线盒": ("PLX4 / PLM8 / PLN8 / Q04 / Q20 等", "块计数+点位推算",
        "接线盒按灯头盒+开关盒+插座盒点位汇总核对，558 只"),
    r"^电线|接地线 BV": ("E-LIGT / E-POWE 图层线段 + 标注", "管线待提取",
        "须按管内穿线路径 + 箱柜预留长度计算，当前未自动提取"),
    r"塑料电线管|钢管|^电缆|桥架|扁钢": ("E-POWE / E-CTCC / E-GRND 图层线段 + 标注", "管线待提取",
        "须按中心线长度 + 预留/波形系数计算；桥架内电缆路径须人工确认"),
    r"型钢支架|防火封堵": ("无独立块", "人工复核", "型钢按深化设计质量(kg)，防火封堵按防火分区计项"),
}

def cad_info(name):
    for pat, (b, mode, note) in CAD_EVIDENCE.items():
        if re.search(pat, name, re.I):
            return b, mode, note
    return "待查图例", "人工复核", "未匹配到设备块或图层规则"

def conv_qty(qty, conv):
    if conv == "1:1":
        return round(qty, 4)
    if conv in ("/10", "/100"):
        return round(qty / (10 if conv == "/10" else 100), 4)
    return None

wb = Workbook()
HDR = PatternFill("solid", fgColor="1E3A8A")
SUB = PatternFill("solid", fgColor="EFF6FF")
WARN = PatternFill("solid", fgColor="FEF3C7")
HF = Font(color="FFFFFF", bold=True, size=10)
BF = Font(bold=True, size=10)
thin = Side(style="thin", color="D8E2F0")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

def style_header(ws, row=1):
    for c in ws[row]:
        c.fill = HDR; c.font = HF; c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
    ws.row_dimensions[row].height = 30

def set_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

# Sheet1 对量总览
ws0 = wb.active; ws0.title = "对量总览"
ws0.append(["（项目名称） · 2#塔楼电气「招标清单 → 上海2016定额」双轨对照"])
ws0["A1"].font = Font(bold=True, size=14, color="1E3A8A")
rows0 = [
    [],
    ["项目", "内容"],
    ["数据基准", "机电总包答疑清单（招标版）.xls · 表3-1-3（2#塔楼安装工程）"],
    ["地区定额", "上海市安装工程预算定额 SH02-31-2016（沪建标定〔2016〕1162号）"],
    ["清单/税率", "GB50500/50856-2013；SHT0-33-2016；2018-11 招标增值税 10%"],
    ["本表范围", "2#塔楼 · 电气工程 64 条（表3-1-3 第39–102行）"],
    ["CAD 图源", "2#楼.dwg（AC1018/T3）→ 2_building_elec.dxf；8,164 实体 / 34 图层 / 116 类块 / 823 次插入"],
    ["关键计量规则", "图纸为「标准层代表多楼层」画法（四至十六层=13层；清单 n=5~18=14层），须引入图幅×楼层复制系数"],
    ["定额子目号", "全部留空待绑定广联达上海2016定额库，禁止臆造编号"],
    [],
    ["统计项", "数量", "说明"],
    ["电气清单条目", 64, "表3-1-3 电气工程全部明细"],
    ["甲供项（仅计安装）", sum(1 for x in items if x["brand"] == "甲供"), "型号及品牌列标注「甲供」，主材甲供、仅计安装费"],
    ["CAD 块可直接计数", sum(1 for x in items if cad_info(x["name"])[1].startswith("块")), "须叠加标准层复制系数"],
    ["管线待提取", sum(1 for x in items if cad_info(x["name"])[1] == "管线待提取"), "电线/配管/电缆/桥架/扁钢，中心线+预留长度"],
    ["定额映射 high", sum(1 for x in items if mmap[(x["building"],x["seq"],x["name"])]["confidence"] == "high"), "名称与定额子目族强匹配"],
    ["定额映射 medium", sum(1 for x in items if mmap[(x["building"],x["seq"],x["name"])]["confidence"] == "medium"), "需核规格/归属"],
    ["定额映射 low/none", sum(1 for x in items if mmap[(x["building"],x["seq"],x["name"])]["confidence"] in ("low","none")), "人工复核"],
    ["清单异常", 2, "序号13「分线箱」单位为空；序号61「40X4热镀锌扁钢」单位误填「只」，应为 m"],
]
for r in rows0: ws0.append(r)
for rr in (3, 12):
    for c in ws0[rr]:
        c.fill = SUB; c.font = BF
set_widths(ws0, [26, 96, 60])
ws0.column_dimensions["C"].width = 60

# Sheet2 清单口径（沿用业主表3-1-3 结构）
ws1 = wb.create_sheet("清单口径_表3-1-3")
ws1.append(["序号", "分部分项工程名称", "型号及品牌", "工作内容", "单位", "a:单套工程量",
            "b:不含税综合单价", "c=a×b:不含税小计(元)", "备注"])
for it in items:
    ws1.append([it["seq"], it["name"], it["brand"], it["work_content"], it["unit"], it["qty"], None, None, ""])
style_header(ws1)
set_widths(ws1, [7, 52, 11, 66, 7, 15, 16, 18, 22])
ws1.freeze_panes = "A2"

# Sheet3 定额口径
ws2 = wb.create_sheet("定额口径_上海2016")
ws2.append(["序号", "清单项目名称", "清单单位", "清单工程量", "上海2016分册", "定额子目族",
            "定额编号(待绑定)", "定额单位", "换算规则", "定额工程量", "计量规则要点", "置信度"])
for it in items:
    m = mmap[(it["building"], it["seq"], it["name"])]
    ws2.append([it["seq"], it["name"], it["unit"], it["qty"], m["volume"], m["quota_family"],
                None, m["quota_unit"], m["conversion"], conv_qty(it["qty"], m["conversion"]),
                m["rule_note"], m["confidence"]])
style_header(ws2)
set_widths(ws2, [7, 50, 9, 14, 30, 40, 16, 13, 13, 14, 58, 11])
ws2.freeze_panes = "A2"
for row in ws2.iter_rows(min_row=2):
    if row[11].value in ("none", "low"):
        row[11].fill = WARN

# Sheet4 CAD识别与疑点
ws3 = wb.create_sheet("CAD识别与疑点")
ws3.append(["序号", "清单项目名称", "清单量", "CAD块/图层证据", "识别方式", "对量说明与疑点"])
for it in items:
    b, mode, note = cad_info(it["name"])
    ws3.append([it["seq"], it["name"], it["qty"], b, mode, note])
    if it["seq"] in (13, 61):
        ws3.cell(ws3.max_row, 6).value += " 【清单单位异常，须人工确认】"
        ws3.cell(ws3.max_row, 6).fill = WARN
style_header(ws3)
set_widths(ws3, [7, 50, 14, 44, 20, 76])
ws3.freeze_panes = "A2"

wb.save(OUT)
print("saved", OUT, "sheets:", wb.sheetnames)
