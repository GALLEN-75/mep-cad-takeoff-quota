# -*- coding: utf-8 -*-
"""导出《暖通风口/风阀 图例块→规格 映射表》：Excel 6 sheet + HTML 单页。"""
import os, json, collections
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import jgcommon as _J

BASE = os.environ.get("JG_BASE") or _J.default_base()
DATA = json.load(open(os.path.join(BASE, "hvac_legend_map.json"), encoding="utf-8"))
BOQ = json.load(open(os.path.join(BASE, "gc_boq_baseline.json"), encoding="utf-8"))["items"]
IDX = json.load(open(os.path.join(BASE, "dxf_pod", "_index.json"), encoding="utf-8"))

QR_SHEETS = DATA["meta"]["sheets"]["1#裙房地上"]
DK_SHEETS = DATA["meta"]["sheets"]["地库_平时"]


def text_codes(files):
    c = collections.Counter()
    for f in files:
        for t, n in IDX[f]["texts"].items():
            c[t.strip().upper()] += n
    return c


TC_QR = text_codes(QR_SHEETS)
TC_DK = text_codes(DK_SHEETS)


def boq_sum(building, prefix):
    return sum(x["qty"] for x in BOQ if x["building"] == building and x["discipline"] == "暖通空调" and x["name"].startswith(prefix))


# ---------------- 结论表（块 → 代号/名称/规格/置信度/证据） ----------------
DECISION = {
    "H-DTDFFS-12": dict(code="SD", name="旋流风口，带风阀（D400）", conf="高",
        geom="同心圆 3 圈 + 放射叶片（r=0.5/0.47/0.37/0.09/0.07）",
        ev="块 117 个全为 400×400；清单「旋流风口，带风阀 D400」117 个 → 完全一致；尺寸谱只有 (400,400) 一种"),
    "H-DTDFFS-17": dict(code="（清单未给代号）", name="散流器 200×200", conf="高",
        geom="三层方框（±0.75/±0.5/±0.23）+ 四角斜向箭头",
        ev="块 24 个全为 200×200；清单「散流器 200*200」26 个，重叠 24/24=92%"),
    "H-DTDFFS-3": dict(code="AH", name="单层格栅风口，叶片水平（无风阀）", conf="中高",
        geom="矩形框 + 3 条水平叶片线（y=0,±0.25）",
        ev="fkdh 代号 AH 同尺寸配对 12 次；清单「单层格栅风口，叶片水平」尺寸重叠 12/13=92%"),
    "H-DTDFFS-3-H": dict(code="AH", name="单层格栅风口，叶片水平（无风阀）", conf="中高",
        geom="与 H-DTDFFS-3 完全同几何（7 条线）——天正库双块名",
        ev="fkdh 代号 AH 同尺寸配对 51 次；清单尺寸重叠 37/49=76%"),
    "H-DTDFFS-16-H": dict(code="AH/D", name="单层格栅风口，叶片水平，带风阀", conf="中",
        geom="外框 + 内框(±0.3) + 中部 3 条竖向阀片线",
        ev="清单「单层格栅风口，叶片水平，带风阀」尺寸重叠 175/202=87%；fkdh AH 配对 48 次"),
    "H-DTDFFS-16": dict(code="BH", name="双层格栅风口，前组叶片水平，带风阀", conf="中",
        geom="与 16-H 同几何",
        ev="清单「双层格栅风口，前组叶片水平，带风阀」尺寸重叠 23/27=85%（含 1000*200 14 个完全吻合）"),
    "H-DTDFFS-2": dict(code="C4/D", name="矩形散流器（4 面出风，带风阀）", conf="中",
        geom="外框 ±1.0 + 内方 ±0.5 + 四角斜线（4 面出风）+ 角部安装脚",
        ev="fkdh 代号 C4/D 同尺寸配对 15 次；但清单无「矩形散流器」条目（CAD 181 个）→ 列疑点"),
    "H-DTDFFS-53": dict(code="E*？", name="条缝/条形风口（待核）", conf="低",
        geom="细长条 200×L，两端封头（4 条多段线）", ev="清单无条缝型风口条目；尺寸谱 200×300~2000"),
    "H-DTDFFS-53-H": dict(code="E*？", name="条缝/条形风口（回风，待核）", conf="低",
        geom="同 53，另加 3 条端线", ev="与 HFSX 回风箭头逐一 1:1（391=391）成对出现；清单无对应规格"),
    "H-DTDFFS-67": dict(code="E*？", name="条形风口（100 宽，待核）", conf="低",
        geom="细长条 100×L", ev="清单无对应规格；尺寸 100×400~5100"),
    "H-DTDFFS-67-H": dict(code="E*？", name="条形风口（100 宽，回风，待核）", conf="低",
        geom="同 67", ev="清单无对应规格；尺寸 100×1500/2000"),
    "H-DTDFFS-7": dict(code="E*？", name="条形风口（待核）", conf="低", geom="同 53", ev="仅 2 个，100×400"),
    "H-DTDFFS-1": dict(code="？", name="未判定（地库人防）", conf="低", geom="方框 + 十字 + 四角箭头", ev="仅地库人防 5 个，300×300"),
    "H-DTDFFS-15": dict(code="？", name="未判定（地库人防）", conf="低", geom="方框 + 双向密格栅（蛋格/花板）", ev="地库人防 3 个，1000×1500"),
    "H-DTDFFS-33-H": dict(code="？", name="未判定（地库人防）", conf="低", geom="方框 + 对角线 + 内方", ev="地库人防 3 个，200×250"),
    "HFSX": dict(code="—", name="回风气流方向箭头（附属符号，不计入口径）", conf="高",
        geom="指向左侧的双线箭头 + 内嵌 gcmxx", ev="与 H-DTDFFS-53-H 各图张数完全相等（裙房 123/106 不等，地库 391=391、人防 344=344）"),
    "SFSX": dict(code="—", name="送风气流方向箭头（附属符号，不计入口径）", conf="中",
        geom="指向右侧的双线箭头（与 HFSX 镜像）", ev="镜像几何；伴随送风口出现"),
}

# ---------------- 风阀代号 ↔ 清单 对照 ----------------
DAMPER_MATCH = [
    # 裙房
    ("FD", "裙房", "70°防火防烟风阀", "70℃ 防火阀（常开）", "高"),
    ("FDH", "裙房", "280°防火防烟风阀", "280℃ 防火阀（常开）", "高"),
    ("FVD", "裙房", "70°防火防烟风量调节风阀", "70℃ 防火阀 + 风量调节", "高"),
    ("FVDH", "裙房", "280°防火防烟风量自动调节风阀", "280℃ 防火阀 + 风量调节", "高"),
    ("BECH", "裙房", "280°防火防烟远程手动、电动风阀常闭", "280℃ 常闭 + 远程手动 + 电动", "高"),
    ("FVDK", "裙房", "排油烟风阀", "FVD + K（说明注：带 K 为 150℃ 自动关闭，厨房排油烟）", "高"),
    ("M.D", "裙房", "电动双位调节风阀", "说明：双位电动调节风阀（M.D）", "中"),
    ("M.V.D", "裙房", "电动多叶调节风阀", "电动多叶调节风阀（M.V.D）", "中"),
    ("MVD", "裙房", "电动多叶调节风阀", "同上（无点号写法）", "中"),
    ("N.R.D", "裙房", "止回风阀", "Non-Return Damper 止回", "中"),
    ("MECH", "裙房", "（清单无同名类别）", "280℃ 常闭 + 阀体手动 + 电动", "低"),
    ("FDK", "裙房", "（清单无同名类别）", "FD + K = 150℃ 防火阀", "低"),
    # 地库（仅 B1P/B2P 平时 + JFP 三张图）
    ("MEEH", "地库", "280°防火防烟阀体手动风阀", "280℃ 阀体手动", "中"),
    ("V.D", "地库", "调节风阀，平时打开，战时关闭", "V.D = 平时开 / 战时关（人防）", "中"),
    ("FD", "地库", "70°防火防烟风阀", "70℃ 防火阀（常开）", "中"),
    ("FDH", "地库", "280°防火防烟风阀", "280℃ 防火阀（常开）", "低"),
    ("BECH", "地库", "280°防火防烟远程手动、电动风阀常闭", "同裙房", "中"),
    ("FVDH", "地库", "280°防火防烟风量自动调节风阀", "同裙房", "中"),
    ("FVD", "地库", "70°防火防烟风量调节风阀", "同裙房", "中"),
]


def damper_rows():
    rows = []
    for code, bld, cat, sem, conf in DAMPER_MATCH:
        tc = TC_QR if bld == "裙房" else TC_DK
        plan = tc.get(code, 0)
        q = boq_sum("1#裙房地上" if bld == "裙房" else "地库", cat)
        diff = plan - q
        r = f"{diff / q * 100:+.1f}%" if q else "—"
        rows.append(dict(code=code, bld=bld, cat=cat, sem=sem, plan=plan, boq=q, diff=diff, rate=r, conf=conf))
    return rows


# ---------------- Excel ----------------
THIN = Side(style="thin", color="D0D7E2")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HDR_FILL = PatternFill("solid", fgColor="1F3864")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F3864")
SUB_FONT = Font(size=9, color="64748B")


def style_header(ws, row, ncol):
    for c in range(1, ncol + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HDR_FILL; cell.font = HDR_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
    ws.row_dimensions[row].height = 30


def set_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def sheet_title(ws, title, sub):
    ws["A1"] = title; ws["A1"].font = TITLE_FONT
    ws["A2"] = sub; ws["A2"].font = SUB_FONT
    ws.row_dimensions[1].height = 22


def build_excel(path):
    wb = Workbook()

    # 01 风口代号表
    ws = wb.active; ws.title = "01_风口代号表"
    sheet_title(ws, "风口代号表（29 个）—— 逐字出自 说明.dxf 图例区", "代号 → 名称；风机侧代号 NA 等前缀见注：N、T 冠于所用类型风口代号前")
    hdr = ["序号", "代号", "风口名称（图例原文）", "备注"]
    ws.append([]); ws.append(hdr); style_header(ws, 3, len(hdr))
    for i, r in enumerate(DATA["outlet_codes"], 1):
        ws.append([i, r["code"], r["name"].replace(".", ""), r.get("note", "")])
    set_widths(ws, [6, 8, 46, 52])

    # 02 风阀功能代号表
    ws = wb.create_sheet("02_风阀代号表")
    sheet_title(ws, "防烟防火阀功能代号（13 个）—— 勾选矩阵直接来自 说明.dxf 表格线划分的列",
                "列头：防烟风阀 | 常闭 | 远程手动 | 阀体手动 | 电动 | 风量调节 | 280℃ | 70℃；表注：不带 C 为常开、带 K 为 150℃ 自动关闭")
    hdr = ["代号", "常闭", "远程手动", "阀体手动", "电动", "风量调节", "280℃", "70℃", "功能串", "清单对照类别（裙房）", "清单量", "裙房平面计数", "差异", "置信度"]
    ws.append([]); ws.append(hdr); style_header(ws, 3, len(hdr))
    dmap = {d["code"]: d for d in DATA["damper_codes"]}
    order = ["FD", "FDH", "FVD", "FVDH", "BED", "BEH", "MEV", "MEE", "MEEH", "MEC", "MECH", "BEC", "BECH"]
    drow = {r["code"]: r for r in damper_rows() if r["bld"] == "裙房"}
    for code in order:
        f = dmap[code]["functions"]
        r = drow.get(code, dict(cat="（裙房平面未见）", boq=0, plan=0, diff=0, rate="—", conf="—"))
        ws.append([code] + ["●" if k in f else "" for k in ("常闭", "远程手动", "阀体手动", "电动", "风量调节", "280℃", "70℃")]
                  + ["+".join(f), r["cat"], r["boq"] or "", r["plan"] or "", r["rate"] if r["boq"] else "", r["conf"]])
    set_widths(ws, [8, 6, 8, 8, 6, 8, 7, 7, 30, 34, 8, 10, 8, 7])

    # 03 块映射表
    ws = wb.create_sheet("03_块映射表")
    sheet_title(ws, "风口图例块 → 代号 → 名称 → 规格规则（17 个块，含 2 个附属箭头块）",
                "规格规则：|xscale| = 颈宽 mm，|yscale| = 颈高 mm（长条类取 min/max）；全部为块插入比例实测，不用清单反填")
    hdr = ["块名", "判定代号", "判定名称", "图形特征", "规格规则", "裙房块数", "地库平时块数", "地库人防块数", "fkdh 同尺寸配对", "证据/校验", "置信度"]
    ws.append([]); ws.append(hdr); style_header(ws, 3, len(hdr))
    blocks = DATA["blocks"]
    order = sorted(blocks, key=lambda k: -(blocks[k]["count"]["1#裙房地上"] + blocks[k]["count"]["地库_平时"] + blocks[k]["count"]["地库_人防"]))
    for n in order:
        b = blocks[n]; d = DECISION.get(n, {})
        pairs = "; ".join(f"{c}×{v}" for c, v in b.get("fkdh_pairs", [])) or "—"
        ws.append([n, d.get("code", ""), d.get("name", ""), d.get("geom", ""),
                   "xscale×yscale = 颈宽×颈高 mm" if n.startswith("H-DTDFFS") else "符号尺寸固定（50×50 缩放）",
                   b["count"]["1#裙房地上"], b["count"]["地库_平时"], b["count"]["地库_人防"],
                   pairs, d.get("ev", ""), d.get("conf", "")])
    set_widths(ws, [16, 10, 34, 34, 22, 9, 10, 10, 18, 60, 8])

    # 04 块尺寸谱
    ws = wb.create_sheet("04_块尺寸谱")
    sheet_title(ws, "块 × 颈尺寸 明细（裙房 9 张 + 地库平时 3 张）", "颈宽×颈高 mm；用于反查清单规格与漏项")
    hdr = ["块名", "来源", "颈宽mm", "颈高mm", "数量"]
    ws.append([]); ws.append(hdr); style_header(ws, 3, len(hdr))
    for n in order:
        b = blocks[n]
        for key in ("sizes_裙房", "sizes_地库平时"):
            for (w, h), c in b[key]:
                ws.append([n, "裙房" if key == "sizes_裙房" else "地库平时", w, h, c])
    set_widths(ws, [16, 10, 8, 8, 8])

    # 05 校验表
    ws = wb.create_sheet("05_代号清单校验")
    sheet_title(ws, "风阀代号 ↔ 清单类别 数量校验（平面代号计数 对 清单个）", "差异=平面计数−清单量；±5% 内视为口径一致")
    hdr = ["单体", "代号", "代号语义", "清单对应类别", "平面计数", "清单量", "差异", "差异率", "置信度"]
    ws.append([]); ws.append(hdr); style_header(ws, 3, len(hdr))
    for r in damper_rows():
        ws.append([r["bld"], r["code"], r["sem"], r["cat"], r["plan"], r["boq"], r["diff"], r["rate"], r["conf"]])
    set_widths(ws, [6, 8, 34, 32, 9, 8, 7, 8, 7])

    # 06 说明
    ws = wb.create_sheet("06_说明与疑点")
    notes = [
        ("表名", "暖通风口/风阀 图例块 → 规格 映射表"),
        ("来源 1", "说明.dxf 图例区（M-00-01）：风口代号 29 个 + 防烟防火阀功能代号 13 个，矩阵由表格线列边界判定"),
        ("来源 2", "暖通平面图 INSERT：xscale / yscale = 颈宽 / 颈高 mm（详图注：图纸标注 W 及 H 为百叶风口颈部尺寸）"),
        ("来源 3", "答疑清单 暖通空调：1#裙房地上 687 条、地库 477 条，按名称前缀 + 规格归并后与 CAD 计数比对"),
        ("规格口径", "矩形风口取 (宽, 高)；长条风口（53/67/7）取 (短边, 长边)；圆形风口取 (D, D)"),
        ("不计入口径的块", "HFSX（回风箭头）、SFSX（送风箭头）、fkdh（风口代号标注块，属性 1=代号 2=颈尺寸 3=数量 4=风量）"),
        ("疑点 1", "H-DTDFFS-2（C4/D 矩形散流器）裙房 181 个，清单无“矩形散流器”条目 → 清单漏项或归入其他项"),
        ("疑点 2", "H-DTDFFS-53/53-H/67/67-H/7 共 184 个（裙房）/ 391 个（地库平时），清单无“条缝/条形风口”规格 → 口径待核"),
        ("疑点 3", "地库 平时图仅 B1P/B2P/JFP 三张，FD/FDH 等代号计数与清单差异 30%~80%，需补地库其余暖通平面后再校"),
        ("疑点 4", "fkdh 块 81 个、属性“数量”合计 144，是成组标注，不能按块数当风口个数"),
        ("复算命令", "python build_hvac_legend_map.py → hvac_legend_map.json → python export_hvac_legend_map.py"),
    ]
    ws.append([]); ws.append(["项目", "内容"]); style_header(ws, 3, 2)
    for k, v in notes:
        ws.append([k, v])
    set_widths(ws, [18, 120])

    wb.save(path)
    print("saved", path)


# ---------------- HTML ----------------
def esc(s):
    return str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def build_html(path):
    dm = {d["code"]: d for d in DATA["damper_codes"]}
    order = ["FD", "FDH", "FVD", "FVDH", "BED", "BEH", "MEV", "MEE", "MEEH", "MEC", "MECH", "BEC", "BECH"]
    cols = ["常闭", "远程手动", "阀体手动", "电动", "风量调节", "280℃", "70℃"]
    drow = {r["code"]: r for r in damper_rows() if r["bld"] == "裙房"}
    rows2 = []
    for code in order:
        f = dm[code]["functions"]
        r = drow.get(code)
        rows2.append("<tr><td class='c strong'>%s</td>%s<td class='s'>%s</td><td>%s</td></tr>" % (
            code, "".join("<td class='c'>%s</td>" % ("●" if k in f else "") for k in cols),
            esc(dm[code]["functions"] and "+".join(f)), esc(r["cat"] if r else "（裙房平面未见）")))
    rows1 = "".join("<tr><td class='c'>%d</td><td class='c strong'>%s</td><td>%s</td><td class='s'>%s</td></tr>" % (i, esc(r["code"]), esc(r["name"]), esc(r.get("note", ""))) for i, r in enumerate(DATA["outlet_codes"], 1))
    blocks = DATA["blocks"]
    border = sorted(blocks, key=lambda k: -sum(blocks[k]["count"].values()))
    rows3 = []
    for n in border:
        b = blocks[n]; d = DECISION.get(n, {})
        pairs = "；".join("%s×%d" % (c, v) for c, v in b.get("fkdh_pairs", [])) or "—"
        rows3.append("<tr><td class='mono'>%s</td><td class='c'>%s</td><td>%s</td><td class='s'>%s</td><td class='num'>%d</td><td class='num'>%d</td><td class='num'>%d</td><td class='s'>%s</td><td class='s'>%s</td><td class='c'>%s</td></tr>" % (
            esc(n), esc(d.get("code", "")), esc(d.get("name", "")), esc(d.get("geom", "")),
            b["count"]["1#裙房地上"], b["count"]["地库_平时"], b["count"]["地库_人防"],
            esc(pairs), esc(d.get("ev", "")), esc(d.get("conf", ""))))
    html = """<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8"><title>暖通风口/风阀 图例块→规格 映射表</title>
<style>
body{font-family:"Microsoft YaHei","PingFang SC",sans-serif;margin:0;background:#f5f7fb;color:#1f2937}
.wrap{max-width:1180px;margin:0 auto;padding:28px 22px 60px}
h1{font-size:24px;margin:0 0 6px;color:#1f3864}
h2{font-size:17px;margin:34px 0 10px;color:#1f3864;border-left:5px solid #2563eb;padding-left:10px}
.sub{color:#64748b;font-size:13px;line-height:1.7}
table{border-collapse:collapse;width:100%;background:#fff;font-size:12.5px;box-shadow:0 1px 2px rgba(15,23,42,.08);border-radius:8px;overflow:hidden}
th{background:#1f3864;color:#fff;padding:8px 6px;font-weight:600;font-size:12px}
td{padding:6px 6px;border-bottom:1px solid #e6ebf3;vertical-align:top}
tr:nth-child(even) td{background:#f8fafc}
.c{text-align:center}.num{text-align:right;font-variant-numeric:tabular-nums}.s{color:#475569;font-size:12px;line-height:1.55}
.mono{font-family:Consolas,monospace;font-size:12px}.strong{font-weight:700;color:#1f3864}
.cards{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin:16px 0}
.card{background:#fff;border-radius:10px;padding:14px 16px;box-shadow:0 1px 2px rgba(15,23,42,.08)}
.card .k{font-size:22px;font-weight:800;color:#1f3864}.card .t{font-size:12px;color:#64748b;margin-top:2px}
.note{background:#fff7ed;border-left:4px solid #f59e0b;padding:10px 14px;border-radius:6px;font-size:12.5px;line-height:1.8;margin:12px 0}
.scroll{overflow-x:auto}
</style></head><body><div class="wrap">
<h1>暖通风口 / 风阀：图例块 → 规格 映射表</h1>
<div class="sub">数据源：说明.dxf 图例区（M-00-01）+ 暖通平面图块插入比例 + 答疑清单口径。所有数量均为 CAD 图形计数，未用清单反填。</div>
<div class="cards">
<div class="card"><div class="k">29</div><div class="t">风口代号（说明.dxf 图例）</div></div>
<div class="card"><div class="k">13</div><div class="t">防烟防火阀功能代号</div></div>
<div class="card"><div class="k">17</div><div class="t">风口/箭头图例块</div></div>
<div class="card"><div class="k">5</div><div class="t">块→代号 高置信判定</div></div>
</div>
<h2>一、规格规则（已由详图证实）</h2>
<div class="sub">风口块插入的 <b>xscale / yscale = 颈宽 / 颈高（mm）</b>。依据：<code>目录、设备表1~4、详图.dxf</code> 注「图纸标注 W 及 H 为百叶风口颈部尺寸」，且块图形为 1×1 单位方框（±0.5），插入比例直接等于尺寸。长条风口取 (短边, 长边)，圆形取 (D, D)。</div>
<h2>二、风口代号表（29 个）</h2>
<div class="scroll"><table><thead><tr><th>序号</th><th>代号</th><th>风口名称（图例原文）</th><th>备注</th></tr></thead><tbody>__R1__</tbody></table></div>
<h2>三、防烟防火阀功能代号（13 个，勾选矩阵）</h2>
<div class="sub">矩阵由 说明.dxf 表格竖线定列（-16518/-14911/-13303/-11696/-9553/-7411/-5268/-3660/-1518），星号位置定勾。表注：不带 C 为常开；带 K 为 150℃ 自动关闭；除 MEE/MEEH 外均带动作信号与手动复位。</div>
<div class="scroll"><table><thead><tr><th>代号</th>__COLS__<th>功能串</th><th>清单对照类别（裙房）</th></tr></thead><tbody>__R2__</tbody></table></div>
<h2>四、风口图例块 → 代号 / 名称 / 规格</h2>
<div class="scroll"><table><thead><tr><th>块名</th><th>代号</th><th>判定名称</th><th>图形特征</th><th>裙房</th><th>地库平时</th><th>地库人防</th><th>fkdh 同尺寸配对</th><th>证据 / 校验</th><th>置信</th></tr></thead><tbody>__R3__</tbody></table></div>
<div class="note"><b>两个关键发现：</b>① <code>HFSX</code>/<code>SFSX</code> 是与风口成对出现的<b>气流方向箭头</b>（HFSX 与 H-DTDFFS-53-H 在地库 391=391、人防 344=344 逐一对应），不是风口，不能计入风口数量；<code>fkdh</code> 是<b>成组风口代号标注块</b>（属性：1=代号、2=颈尺寸、3=数量、4=风量，81 个块数量合计 144），也不能按块数当个数。<br>
② 块→代号最硬的证据是 <b>旋流风口 D400 117 个 = 清单 117 个（H-DTDFFS-12，100% 一致）</b>与<b>散流器 200×200 24/24（H-DTDFFS-17）</b>；其次 fkdh 代号 AH 与 H-DTDFFS-3/3-H 配对 63 次、C4/D 与 H-DTDFFS-2 配对 15 次。</div>
<h2>五、风阀代号 ↔ 清单类别 数量校验</h2>
<div class="sub">平面计数 = 9 张裙房图中该代号的文字实例数；清单 = 对应类别条目合计数量。</div>
<div class="scroll"><table><thead><tr><th>单体</th><th>代号</th><th>代号语义</th><th>清单对应类别</th><th>平面计数</th><th>清单量</th><th>差异</th><th>差异率</th><th>置信</th></tr></thead><tbody>__R4__</tbody></table></div>
<h2>六、疑点（须人工复核）</h2>
<div class="note">
① <b>H-DTDFFS-2</b>（C4/D 矩形散流器，带风阀）裙房共 181 个（400×400 135、450×450 35、320×320 11），清单中<b>没有「矩形散流器」条目</b> → 疑清单漏项或已并入其他项。<br>
② <b>条缝/条形风口</b>（H-DTDFFS-53/53-H/67/67-H/7）裙房 184 个、地库平时 391 个，清单同样<b>没有对应规格条目</b> → 口径待核（地库 200×800 共 350 个，清单只有 800*250/800*300 两种单层格栅）。<br>
③ 地库平时暖通图只提取到 B1P/B2P/JFP 三张，FD/FDH 等代号计数与清单差 30%~80%，须补齐地库其余暖通平面后再校验。<br>
④ 裙房 70° / 280° 防火阀类差异 ≤±5%（FVD 185=185、FVDK 29=29 完全一致），说明「代号 ↔ 清单类别」的语义对照可靠。
</div>
<p class="sub" style="margin-top:26px">复算：<code>python build_hvac_legend_map.py</code> → <code>hvac_legend_map.json</code> → <code>python export_hvac_legend_map.py</code>。配套 Excel：<code>phase1/pilot/暖通风口风阀_图例块规格映射表.xlsx</code></p>
</div></body></html>"""
    html = html.replace("__R1__", rows1).replace("__R2__", "".join(rows2)).replace("__R3__", "".join(rows3))
    html = html.replace("__COLS__", "".join("<th>%s</th>" % c for c in cols))
    rows4 = []
    for r in damper_rows():
        rows4.append("<tr><td class='c'>%s</td><td class='c strong'>%s</td><td class='s'>%s</td><td>%s</td><td class='num'>%d</td><td class='num'>%d</td><td class='num'>%+d</td><td class='num'>%s</td><td class='c'>%s</td></tr>" % (
            r["bld"], esc(r["code"]), esc(r["sem"]), esc(r["cat"]), r["plan"], r["boq"], r["diff"], r["rate"], r["conf"]))
    html = html.replace("__R4__", "".join(rows4))
    open(path, "w", encoding="utf-8").write(html)
    print("saved", path, round(len(html) / 1024), "KB")


def save_decisions():
    d = json.load(open(os.path.join(BASE, "hvac_legend_map.json"), encoding="utf-8"))
    d["decisions"] = DECISION
    d["damper_match"] = damper_rows()
    json.dump(d, open(os.path.join(BASE, "hvac_legend_map.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)


if __name__ == "__main__":
    save_decisions()
    build_excel(os.path.join(BASE, "暖通风口风阀_图例块规格映射表.xlsx"))
    build_html(os.path.join(os.path.dirname(BASE), "Phase1_暖通图例块规格映射表.html"))
    for r in damper_rows():
        print(r["bld"], r["code"], r["cat"], "plan", r["plan"], "boq", r["boq"], r["rate"])
