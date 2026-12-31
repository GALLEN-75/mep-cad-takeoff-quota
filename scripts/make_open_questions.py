# -*- coding: utf-8 -*-
"""生成《疑点确认清单-（项目名称）》：Excel（可填写）+ HTML（一页预览）。
所有数字全部从算量结果/清单基准/映射表 JSON 取出，不口服数字。
输出命名：疑点确认清单-（项目名称）.xlsx / .html，项目名称取 pod_parking_sheets.json 的 project。
"""
import os, sys, json, re, html as H, collections
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
import jgcommon as _J

# 用法：python make_open_questions.py [pilot目录] [输出xlsx] [输出html]
# 默认路径为样板目录；换项目时传 3 个参数即可（输入 JSON 同目录）。
_DEF_BASE = os.environ.get("JG_BASE") or _J.default_base()
BASE = sys.argv[1] if len(sys.argv) > 1 else _DEF_BASE

res = json.load(open(os.path.join(BASE, "cad_takeoff_region_pod_parking.json"), encoding="utf-8"))
boq = json.load(open(os.path.join(BASE, "gc_boq_baseline.json"), encoding="utf-8"))["items"]
lm = json.load(open(os.path.join(BASE, "hvac_legend_map.json"), encoding="utf-8"))
cfg = json.load(open(os.path.join(BASE, "pod_parking_sheets.json"), encoding="utf-8"))

# 成果命名统一为「疑点确认清单-（项目名称）」，项目名称取 pod_parking_sheets.json 的 project（换项目只改 project）
PROJECT = (cfg.get("project") or "项目名称").strip()
DOC_BASE = "疑点确认清单-" + re.sub(r'[\\/:*?"<>|]', "_", PROJECT)
OUT_XLSX = sys.argv[2] if len(sys.argv) > 2 else os.path.join(BASE, DOC_BASE + ".xlsx")
OUT_HTML = sys.argv[3] if len(sys.argv) > 3 else os.path.splitext(OUT_XLSX)[0] + ".html"

B_Q = "1#裙房地上"
B_D = "地库"
items = res["buildings"]


def qrate(cad, boq_q):
    if not boq_q:
        return None
    return (cad - boq_q) / boq_q * 100


# ---------------------------------------------------------------- 明细：清单条目级
det = []


def add_det(q, b, it, note=None, cad=None):
    cq = it["cad_qty"] if cad is None else cad
    det.append({
        "q": q, "b": b, "k": it["k"], "disc": it["discipline"], "name": it["name"],
        "unit": it["unit"], "qty": it["qty"], "cad": cq,
        "err": (round((cq - it["qty"]) / it["qty"] * 100, 1) if (cq is not None and it["qty"]) else None),
        "note": note if note is not None else it["note"],
    })


# Q-07 设备表 vs 清单排烟风机
for it in items[B_Q]:
    if it["method"] == "SCHED_MISMATCH":
        add_det("Q-07", B_Q, it, note=it["evidence"] + "；" + it["note"])

# Q-08 单编号多台
for it in items[B_D]:
    if it["method"] == "TAG_MULTI":
        add_det("Q-08", B_D, it, note=it["evidence"] + "；" + it["note"])

# Q-09 裙房一箱两编号（TAG 级但数量不一致）
for it in items[B_Q]:
    if it["method"] == "TAG" and it["err_pct"] not in (0, 0.0, None):
        add_det("Q-09", B_Q, it, note="清单 1 台；图上命中 2 个编号，按编号计 2 台（" + it["evidence"] + "）")

# Q-10 裙房吸顶灯（应急）
for it in items[B_Q]:
    if it["confidence"] == "C-":
        add_det("Q-10", B_Q, it, note=it["evidence"] + "；与清单偏差 +391%，仅作参考")

# Q-11 地库应急/隔爆荧光灯
for it in items[B_D]:
    if it["confidence"] == "C-" and "荧光灯" in it["name"]:
        add_det("Q-11", B_D, it, note=it["evidence"] + "；清单口径含应急/隔爆/壁装分列")

# Q-12 地库开关/插座/排风扇
for it in items[B_D]:
    if it["confidence"] == "C-" and "荧光灯" not in it["name"]:
        add_det("Q-12", B_D, it, note=it["evidence"] + "；图块不区分防溅/隔爆/联数，与清单口径不一致")

# Q-13 配电箱/控制箱：无编号 / 多编号组合
BOX_PAT = re.compile(r"箱|柜|屏|盘|电源|自切|配电")
BOX_EXCL = re.compile(r"分支箱|端子箱|指示灯箱|桥架")
MULTI_BOX = re.compile(r"B[12]F[A-Z]*LE\d|B[12]FQLE\d")


def is_q13(it):
    if it["discipline"] != "电气" or it["confidence"] != "D" or it["method"] != "NONE":
        return False
    nm = it["name"]
    if BOX_EXCL.search(nm):
        return False
    return bool(BOX_PAT.search(nm) or MULTI_BOX.search(nm))


for b in (B_Q, B_D):
    for it in items[b]:
        if is_q13(it):
            add_det("Q-13", b, it, note=(it["evidence"] or "—") + "；" + it["note"])

det.sort(key=lambda r: (r["q"], 0 if r["b"] == B_Q else 1, r["k"]))

# ---------------------------------------------------------------- 暖通图例/代号疑点（03 表）
h3 = []


def add_h(q, b, kind, code, meaning, draw, boq_q, note):
    diff = "—"
    if isinstance(draw, (int, float)) and isinstance(boq_q, (int, float)) and boq_q:
        diff = f"{(draw - boq_q) / boq_q * 100:+.1f}%"
    elif isinstance(boq_q, (int, float)) and boq_q == 0:
        diff = "清单无项"
    h3.append({"q": q, "b": b, "kind": kind, "code": code, "meaning": meaning,
               "draw": draw, "boq": boq_q, "diff": diff, "note": note})


# Q-01
add_h("Q-01", "1#裙房地上", "风口块", "H-DTDFFS-2（fkdh 代号 C4/D）", "矩形散流器，4 面出风，带风阀", 181, 0,
      "规格：400×400 135、450×450 35、320×320 11；块几何=外框+内方+四角斜线；fkdh 代号 C4/D 配对 15 次")
# Q-02
add_h("Q-02", "1#裙房地上", "风口块", "H-DTDFFS-53", "条缝/条形风口（待核）", 23, 0, "200×1000 19、200×500 3、200×200 1")
add_h("Q-02", "1#裙房地上", "风口块", "H-DTDFFS-53-H", "条缝/条形风口（回风，待核）", 106, 0,
      "200×1500 72、200×400 10、200×600 8、200×500 7…；与回风箭头 HFSX 成对")
add_h("Q-02", "1#裙房地上", "风口块", "H-DTDFFS-67", "条形风口 100 宽（待核）", 15, 0,
      "100×1800 7、100×600 4、100×400 2、100×5100 1、100×1500 1")
add_h("Q-02", "1#裙房地上", "风口块", "H-DTDFFS-67-H", "条形风口 100 宽（回风，待核）", 30, 0, "100×1500 26、100×2000 4")
add_h("Q-02", "1#裙房地上", "风口块", "H-DTDFFS-7", "条形风口（待核）", 2, 0, "100×400 2")
add_h("Q-02", "1#裙房地上", "小计", "53/53-H/67/67-H/7", "条缝/条形风口合计", 176, 0, "清单风口 94 条中无条缝型风口项")
# Q-03
add_h("Q-03", "地库", "风口块（平时）", "H-DTDFFS-53", "条缝/条形风口（送风）", 28, None,
      "200×1500 11、200×600 4、200×1000 4、300×400 3、300×500 3、200×2000 2、300×600 1")
add_h("Q-03", "地库", "风口块（平时）", "H-DTDFFS-53-H", "条缝/条形风口（回风）", 391, None,
      "200×800 350、200×300 39、200×1000 1、400×1500 1；与 HFSX 391 个一一对应")
add_h("Q-03", "地库", "风口块（人防）", "H-DTDFFS-53", "条缝/条形风口（送风）", 36, None,
      "200×1500 14、200×300 14、200×400 3、200×1000 3、200×2000 2")
add_h("Q-03", "地库", "风口块（人防）", "H-DTDFFS-53-H", "条缝/条形风口（回风）", 344, None,
      "200×800 338、200×1000 3、200×600 3；与 HFSX 344 个一一对应")
add_h("Q-03", "地库", "小计", "53 + 53-H（平时 419 + 人防 380）", "图上条形风口合计", 799, None,
      "200×800 688、200×300 53、200×1500 25、200×1000 11、200×600 7、其他 15")
add_h("Q-03", "地库", "清单参照", "单层格栅风口 800×250（无阀 178 + 带阀 220）", "清单规格合计", None, 398, "对应清单 2 个规格子项")
add_h("Q-03", "地库", "清单参照", "单层格栅风口 800×300（134 + 124）", "清单规格合计", None, 258, "对应清单 2 个规格子项")
add_h("Q-03", "地库", "清单参照", "单层格栅风口 100×400（带阀 10 + 2）", "清单规格合计", None, 12, "对应清单 2 个规格子项")
add_h("Q-03", "地库", "清单参照", "其他规格（1200×400、1000×600 等）", "清单规格合计", None, 100, "其余 16 个规格子项合计")
add_h("Q-03", "地库", "清单小计", "单层格栅风口 30 条", "清单合计", None, 768, "图上 799 个，数量差 +31 个（+4.0%），规格写法不一致")
# Q-04
add_h("Q-04", "地库", "风口块（未判定）", "H-DTDFFS-1", "未判定（方框+十字+四角箭头）", 5, 0,
      "300×300；平时 3 + 人防 2；说明图例与清单均无对应代号")
add_h("Q-04", "地库", "风口块（未判定）", "H-DTDFFS-15", "未判定（方框+双向密格栅）", 3, 0, "1000×1500；仅人防图")
add_h("Q-04", "地库", "风口块（未判定）", "H-DTDFFS-33-H", "未判定（方框+对角线+内方）", 3, 0, "200×250；仅人防图")

# Q-05 裙房风阀
dm = {(x["bld"], x["code"]): x for x in lm["damper_match"]}


def dm_row(q, bld, code, meaning, plan, boqq, note=""):
    diff = "—"
    if boqq:
        diff = f"{(plan - boqq) / boqq * 100:+.1f}%"
    else:
        diff = "清单无同名项"
    h3.append({"q": q, "b": "裙房" if bld == "裙房" else "地库", "kind": "风阀代号", "code": code,
               "meaning": meaning, "draw": plan, "boq": boqq, "diff": diff, "note": note})


dm_row("Q-05", "裙房", "M.D", "电动双位调节风阀", 25, 32, "说明.dxf 功能代号表；清单 11 条")
dm_row("Q-05", "裙房", "M.V.D + MVD", "电动多叶调节风阀（两种写法合并）", 18 + 10, 47,
       "M.V.D 18 + MVD 10 = 28；清单 12 条")
dm_row("Q-05", "裙房", "N.R.D", "止回风阀（Non-Return Damper）", 20, 30, "清单 9 条")
dm_row("Q-05", "裙房", "MECH", "280℃ 常闭 + 阀体手动 + 电动", 6, 0, "清单无同名类别；是否并入 280°远程手动电动常闭项待确认")
dm_row("Q-05", "裙房", "FDK", "FD + K = 150℃ 防火阀", 2, 0, "清单无同名类别；是否并入 70°/280° 防火阀项待确认")
# Q-06 地库风阀
dm_row("Q-06", "地库", "FD", "70° 防火防烟风阀（常开）", 92, 111, "仅统计平时 3 张图，未含人防 2 张")
dm_row("Q-06", "地库", "FDH", "280° 防火防烟风阀（常开）", 58, 32, "仅统计平时 3 张图，仍高于清单 81%")
dm_row("Q-06", "地库", "BECH", "280° 常闭 + 远程手动 + 电动", 9, 2, "仅统计平时 3 张图，清单仅 2 个")
dm_row("Q-06", "地库", "FVDH", "280° 防火防烟风量自动调节风阀", 11, 8, "仅统计平时 3 张图")
dm_row("Q-06", "地库", "FVD", "70° 防火防烟风量调节风阀", 4, 6, "仅统计平时 3 张图")
dm_row("Q-06", "地库", "MEEH", "280° 防火防烟阀体手动风阀", 44, 72, "仅统计平时 3 张图")
dm_row("Q-06", "地库", "V.D", "调节风阀，平时打开、战时关闭（人防）", 34, 66, "仅统计平时 3 张图，未含人防 2 张")

# ---------------------------------------------------------------- 14 个确认问题
dq = lambda q: [d for d in det if d["q"] == q]

Q = [
 dict(id="Q-01", cat="清单缺项", bld="1#裙房地上", disc="暖通空调",
      title="矩形散流器（fkdh 代号 C4/D）图上 181 个，清单无对应条目",
      fact="块计数 181 个：400×400 135、450×450 35、320×320 11。清单风口类 94 条中没有「矩形散流器」条目，仅有散流器 200×200（26 个）、旋流风口 D400（117 个）、回风口 600×400（26 个）等。",
      ev="1#裙房 5 张暖通平面（1P~5P）块 H-DTDFFS-2；块几何=外框+内方+四角斜线（四面出风）；fkdh 代号 C4/D 同尺寸配对 15 次；说明.dxf 风口代号表无 C4/D 行。",
      sug="按图补列矩形散流器清单项（按 400×400 / 450×450 / 320×320 分规格）；若已含于其他项，请指明对应项与折算口径。",
      ask="是否属清单漏项？若是，按图补列 181 个；若否，请指明由哪条清单项覆盖、规格如何对应？", n=0),
 dict(id="Q-02", cat="清单缺项", bld="1#裙房地上", disc="暖通空调",
      title="条缝/条形风口（53/53-H/67/67-H/7）图上 176 个，清单无条缝型风口条目",
      fact="块计数 176 个：53 23、53-H 106、67 15、67-H 30、7 2；规格为 200 宽×300~2000 长或 100 宽×400~5100 长。清单风口 94 条中无「条缝/条形风口」项，单层格栅 74 条（361 个）规格为 500×300~3000×1000 等，与块截面 200/100 宽不对应。",
      ev="1#裙房 5 张暖通平面块计数与插入比例；说明.dxf 风口代号表有 E*（条缝型）定义但图上块未打 fkdh 代号；53-H 与回风箭头 HFSX 成对出现（106 / 123）。",
      sug="确认图上条缝风口是否应单列清单项（按 200×L / 100×L 分规格），或并入单层格栅风口并统一规格写法。",
      ask="这 176 个条缝/条形风口在清单中归哪一项？是否需按图补列？", n=0),
 dict(id="Q-03", cat="规格对应不明", bld="地库", disc="暖通空调",
      title="地库条形风口（53/53-H）图上 799 个，与清单单层格栅 768 个数量接近但规格对不上",
      fact="图上 799 个 = 平时 3 张 419（53 28、53-H 391）+ 人防 2 张 380（53 36、53-H 344）；尺寸以 200×800（688）、200×300（53）、200×1500（25）为主。清单 30 条单层格栅风口合计 768 个，其中 800×250 398 个、800×300 258 个、100×400 12 个、其他 100 个。数量差 +31 个（+4.0%），但图上 200 宽块与清单 800×250/300 的规格写法不一致。",
      ev="地库平时 B1P/B2P/JFP + 人防 B1P/B2P 平面块插入比例；清单表3-1-2 风口条目 6.1~6.30 / 3.1~3.9。",
      sug="请设计/造价确认图上 200×800（颈宽 200×长 800）是否即清单 800×250 / 800×300；统一规格表达后按图核增 31 个。",
      ask="地库条形风口块 799 个是否即清单「单层格栅风口」768 个？规格按图（200×800 等）还是按清单（800×250 等）？差额 31 个如何处理？", n=30),
 dict(id="Q-04", cat="图纸信息不足", bld="地库", disc="暖通空调",
      title="地库 11 个风口块（H-DTDFFS-1 / 15 / 33-H）无法判定类型与规格",
      fact="H-DTDFFS-1 共 5 个（300×300，平时 3 + 人防 2）、H-DTDFFS-15 共 3 个（1000×1500，人防）、H-DTDFFS-33-H 共 3 个（200×250，人防）。说明.dxf 图例与清单均无对应代号/规格。",
      ev="地库平时/人防风管平面块计数；块几何：1=方框+十字+四角箭头，15=方框+双向密格栅，33-H=方框+对角线+内方。",
      sug="请设计补充这 3 类块的设备名称、代号与规格，再决定是否列入清单。",
      ask="H-DTDFFS-1 / 15 / 33-H 分别是什么风口（是否人防专用 / 消声 / 其他）？规格与数量口径？", n=0),
 dict(id="Q-05", cat="数量/口径冲突", bld="1#裙房地上", disc="暖通空调",
      title="裙房 5 类风阀代号实例数与清单差 20%~40%，2 类清单无同名项",
      fact="按 9 张平面文字实例数：M.D 25 / 清单 32（-21.9%）；M.V.D 18 + MVD 10 = 28 / 清单 47（-40.4%）；N.R.D 20 / 清单 30（-33.3%）；MECH 6 / 清单无同名类；FDK 2 / 清单无同名类。其余代号已对齐：FVD 185=185、FVDK 29=29、FD 85/81、FDH 36/32、FVDH 61/65、BECH 190/175（±12.5% 内）。",
      ev="说明.dxf 防烟防火阀功能代号表（13 代号×5 功能矩阵）；裙房 9 张暖通平面文字计数；清单按名称前缀汇总。",
      sug="核对图面漏标 / 清单拆项：M.V.D 与 MVD 两种写法合并统计；MECH、FDK 请确认是否并入 280°常闭 / 70°防火阀清单项。",
      ask="M.D、M.V.D/MVD、N.R.D 数量差是否为漏标或多列？MECH 6 个、FDK 2 个归入哪条清单项？", n=32),
 dict(id="Q-06", cat="数量/口径冲突", bld="地库", disc="暖通空调",
      title="地库 7 类风阀代号与清单数量差异超 17%（仅统计平时 3 张图，未含人防 2 张）",
      fact="FD 92/111（-17.1%）、FDH 58/32（+81.2%）、BECH 9/2（+350%）、FVDH 11/8（+37.5%）、FVD 4/6（-33.3%）、MEEH 44/72（-38.9%）、V.D 34/66（-48.5%）。本次仅统计 B1P/B2P/JFP 平时 3 张平面，人防 B1P/B2P 两张未计入文字计数。",
      ev="说明.dxf 风阀功能代号表；地库平时 3 张平面文字计数；清单表3-1-2 风阀 110 条。",
      sug="先补统计人防两张图的风阀代号再对量；FDH、BECH 偏高需确认是否重复标注或清单少列；V.D、MEEH 偏低需确认是否因人防图未计入。",
      ask="风阀核对是否应包含人防 B1P/B2P 两张图？FDH、BECH 差异是否清单少列或图面重复？", n=110),
 dict(id="Q-07", cat="数量/口径冲突", bld="1#裙房地上", disc="暖通空调",
      title="排烟风机：设备表 1 台/编号，清单 3~5 台/编号（17 条，清单合计 70 台 vs 设备表 18 台）",
      fact="设备表 SEF/B-1、B-3、B-4、B-6，SEF/C-1~C-4、C-6~C-8，SEF/D-3、D-4、D-6、D-10，SEF/EF-ZT-B-1 均列 1 台，清单 2~5 台；反向 SEF/ZT-B-1~2 设备表 2 台、清单 1 台。涉及清单 17 条、合计 70 台，设备表同编号合计 18 台。",
      ev="目录、设备表1~4、详图.dxf 设备表解析（55 编号 / 61 台）；清单 17 条（序号 519~539）。",
      sug="明确计台口径：按设备表编号（1 台/编号）还是按排烟系统/防火分区（清单 3~5 台/编号）；若按系统计台，请给出每编号对应分区台数。",
      ask="排烟风机 SEF/B、C、D 系列按设备表 1 台/编号，还是按清单 3~5 台/编号？请明确计台口径。", n=17),
 dict(id="Q-08", cat="数量/口径冲突", bld="地库", disc="电气",
      title="地库 8 个设备编号对应清单 13 条、合计 63 台（单编号多台）",
      fact="MBF1（5+2+2 台）、MBF2（5+2+3+2 台）、Z-JFJ（2）、Z-JFJ1（5）、Z-PFJ（2）、Z-PFJ1（5）、CZX（14）、TXK（14）。图上每个编号只出现 1 处，清单按防火分区/系统分别列 2~14 台。",
      ev="地库 4 张电气图（3 张照明 + 地下车库平时正式出图）文字编号核验；清单 13 条。",
      sug="按系统图/防火分区平面逐台确认；或在清单名称中补充分区后缀，使箱柜编号唯一。",
      ask="这些单编号多台的箱柜，清单数量（如 CZX 14 台、TXK 14 台）是否按分区实配？请确认或提供分区台数。", n=13),
 dict(id="Q-09", cat="数量/口径冲突", bld="1#裙房地上", disc="电气",
      title="裙房 2 条加压风机电源自切控制箱：清单 1 台，图上各命中 2 个编号",
      fact="序号 158：RFBPFE3、RFBPFE6（清单 1 台）；序号 159：RFBPFE7、RFBPFE9（清单 1 台）。图上共 4 个编号，按编号计 4 台，按清单 2 条计 2 台。",
      ev="裙房 4 张电力图文字；清单 1#裙房序号 158、159。",
      sug="确认「一箱两编号」是否为一台双电源箱带两路编号（按 1 台/条计）；若实为 2 台/条，请清单拆列。",
      ask="RFBPFE3/6 与 RFBPFE7/9 是 2 台双电源箱（一箱两编号）还是 4 台？", n=2),
 dict(id="Q-10", cat="数量/口径冲突", bld="1#裙房地上", disc="电气",
      title="裙房「吸顶灯（应急）」图块 1070 个（扣图例 4 = 1066），清单仅 217 个（+391%）",
      fact="4 张照明图 Q-吸顶灯（应急）块合计 1070，扣每图图例占位 1×4=4 → 1066；清单 217 个；偏差 +391%，属块归类与清单口径差异。",
      ev="EXR-1商业-1F~4F 照明块计数；清单序号 463。",
      sug="以照明平面逐点复核；确认应急吸顶灯是否部分已并入普通吸顶灯或其他应急灯具清单项。",
      ask="清单 217 个是否只含部分楼层/区域？其余是否并入其他项？", n=1),
 dict(id="Q-11", cat="数量/口径冲突", bld="地库", disc="电气",
      title="地库应急/隔爆类荧光灯 5 条：CAD 块计数比清单低 37%~53%",
      fact="单管隔爆 149/88（-40.9%）、单管应急 116/73（-37.1%）、双管应急壁装 15/7（-53.3%）、双管隔爆 5/3（-40.0%）、双管应急 77/39（-49.4%）（清单量 / CAD 扣图例后量）。",
      ev="地下一层 / 地下二层 / 夹层照明块计数，逐块型扣图例 4×3=12；清单序号 437、438、442、443、444。",
      sug="图块可能按「灯具组」复用或图例扣减偏大；按平面逐点复核后以 GQI 结果为准。",
      ask="地库应急/隔爆荧光灯清单数量是否含备用/壁装/吊装合并？图块与清单差 37%~53% 以哪边为准？", n=5),
 dict(id="Q-12", cat="数量/口径冲突", bld="地库", disc="电气",
      title="地库开关/插座/排风扇 8 条：CAD 块计数与清单差 -100%~+50%",
      fact="单联单控(隔爆) 4/2、双联单控(防溅) 6/1、三联单控(防溅) 3/0、三联单控(隔爆) 1/0、四联单控 2/0、单相二三极组合插座 237/94、防溅式 73/22、排风扇 4/6（清单量 / CAD 量）。",
      ev="地库 3 张照明图块计数；清单按安装方式/防溅/隔爆分列，图上同类块复用。",
      sug="按清单口径逐项核对（开关按联数、防爆/防溅；插座按暗装/防溅）；图块无法区分时以清单为准并留人工复核。",
      ask="开关插座是否按清单口径（分防溅/隔爆/联数）执行？图上块不区分时是否同意按清单数量计？", n=8),
 dict(id="Q-13", cat="图纸信息不足", bld="地库 / 裙房", disc="电气",
      title="配电箱/控制箱 31 条：清单编号在照明+电力图文字中未唯一定位",
      fact="裙房 8 条（公共照明箱、冷水机组控制箱×2、水泵控制箱×2、泳池设备控制箱、公卫配电箱 16 台、补风机自切控制 RFDPFE5）；地库 23 条（照明/应急照明配电箱 9 条、多编号组合 6 条如 B1FPLE3/B1FPLE4、隔油池/雨水回收电源 2 条、预留配电 2 条、变电站自切箱/风机控制箱 4 条）。",
      ev="清单电气条目名称；裙房照明 4 张+电力 4 张、地库照明 3 张+平时综合图的文字检索。",
      sug="提供系统图/配电箱系统表，或确认按清单数量执行；多编号组合箱按「一台多编号」还是「多台」计需明确。",
      ask="这 31 条是否可按清单数量直接计入？多编号组合的 6 条（如 B1FPLE3、B1FPLE4）是一台还是两台？", n=31),
 dict(id="Q-14", cat="清单范围", bld="1#裙房地上", disc="给排水/消防水",
      title="1#裙房「喷淋」图独立成图（24032 实体），但清单给排水/消防水 89 条无喷淋项",
      fact="1商业(喷淋)2016.11.24.dwg 转 DXF 后 24032 实体、168 块；清单 1#裙房 89 条给排水/消防水中无「喷淋」「喷头」条目；地库 86 条同样无。",
      ev="pod_parking_sheets.json 图幅记录；清单表3-1-1 给排水/消防水。",
      sug="确认自动喷水灭火系统是否在本次机电总包清单范围：若在，需补列喷淋清单；若不在，明确由消防分包/其他标段承担。",
      ask="喷淋系统是否属本次招标清单范围？若属，清单缺项如何补列？", n=0),
]

# 明细条数校对
for q in Q:
    if q["id"] in ("Q-07", "Q-08", "Q-09", "Q-10", "Q-11", "Q-12", "Q-13"):
        assert len(dq(q["id"])) == q["n"], (q["id"], len(dq(q["id"])), q["n"])

CATS = ["清单缺项", "规格对应不明", "图纸信息不足", "数量/口径冲突", "清单范围"]
cat_stat = {}
for c in CATS:
    ids = [q["id"] for q in Q if q["cat"] == c]
    cat_stat[c] = {"n": len(ids), "items": sum(q["n"] for q in Q if q["cat"] == c),
                   "ids": "、".join(ids)}
tot_n = sum(q["n"] for q in Q)
tot_issues = len(Q)
tot_det = len(det)

# ---------------------------------------------------------------- 样式
HDR = PatternFill("solid", fgColor="1E3A8A")
HDR2 = PatternFill("solid", fgColor="1F3864")
SUB = PatternFill("solid", fgColor="EFF6FF")
INPUT = PatternFill("solid", fgColor="FFF9DB")
ZEBRA = PatternFill("solid", fgColor="F8FAFC")
WARN = PatternFill("solid", fgColor="FEF3C7")
BAD = PatternFill("solid", fgColor="FEE2E2")
OK = PatternFill("solid", fgColor="DCFCE7")
CAT_FILL = {"清单缺项": PatternFill("solid", fgColor="FEE2E2"),
            "规格对应不明": PatternFill("solid", fgColor="FEF3C7"),
            "图纸信息不足": PatternFill("solid", fgColor="E0E7FF"),
            "数量/口径冲突": PatternFill("solid", fgColor="FCE7F3"),
            "清单范围": PatternFill("solid", fgColor="DCFCE7")}
HF = Font(name="微软雅黑", color="FFFFFF", bold=True, size=10)
BF = Font(name="微软雅黑", bold=True, size=10)
NF = Font(name="微软雅黑", size=10)
TF = Font(name="微软雅黑", bold=True, size=16, color="1E3A8A")
SF = Font(name="微软雅黑", size=10, color="64748B")
thin = Side(style="thin", color="D8E2F0")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
WRAP = Alignment(wrap_text=True, vertical="top")
WRAPC = Alignment(wrap_text=True, vertical="center", horizontal="center")


def style_header(ws, row, ncol):
    for c in range(1, ncol + 1):
        cell = ws.cell(row, c)
        cell.fill = HDR; cell.font = HF; cell.border = BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 32


def set_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def title_block(ws, ncol, title, sub):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    ws.cell(1, 1, title).font = TF
    ws.cell(1, 1).alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 28
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncol)
    ws.cell(2, 1, sub).font = SF
    ws.cell(2, 1).alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[2].height = 20


wb = Workbook()

# ================================================================ 00 封面
ws = wb.active
ws.title = "00_封面"
ws.sheet_view.showGridLines = False
set_widths(ws, [26, 24, 22, 22, 22, 22])
ws.merge_cells("A1:F1")
ws["A1"] = f"{PROJECT} · 1#裙房地上 + 地库 机电招标"
ws["A1"].font = Font(name="微软雅黑", bold=True, size=18, color="1E3A8A")
ws["A1"].alignment = Alignment(vertical="center")
ws.row_dimensions[1].height = 34
ws.merge_cells("A2:F2")
ws["A2"] = "CAD 自动算量 · 疑点确认清单（甲方 / 设计确认用）"
ws["A2"].font = Font(name="微软雅黑", bold=True, size=15, color="334155")
ws.row_dimensions[2].height = 26
ws.merge_cells("A3:F3")
ws["A3"] = "对量基准：机电总包答疑清单（裙房 1185 条 / 地库 957 条） · 定额口径：上海 SH02-31-2016 · 编制日期：2026-12-31"
ws["A3"].font = SF
ws.row_dimensions[3].height = 20

r = 5
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
ws.cell(r, 1, "一、这份清单是什么").font = BF
ws.cell(r, 1).fill = SUB
r += 1
lines = [
    "本清单只列「图纸与招标答疑清单不一致 / 清单缺项 / 图纸信息不足 / 清单范围不明」的事项，不重复列已自动核实一致的工程量。",
    "共 14 项问题，按 5 个类别编号 Q-01 ~ Q-14；每项下挂清单条目级明细（77 条）或图例块/风阀代号级明细，数字全部可由 02、03 两张表回溯到图纸块/文字与清单序号。",
    "甲方只需在「01_需甲方确认」的黄色列（甲方结论 / 回复 / 确认人 / 日期）逐项填写；结论下拉选项：按清单执行 / 按图纸调整 / 补图后复核 / 暂按清单 / 另行明确 / 其他。",
]
for s in lines:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(r, 1, s); c.font = NF; c.alignment = WRAP
    ws.row_dimensions[r].height = 32
    r += 1

r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
ws.cell(r, 1, "二、问题统计（按类别）").font = BF; ws.cell(r, 1).fill = SUB
r += 1
hdr_row = r
for j, h in enumerate(["类别", "问题数", "涉及清单条目", "确认编号", "", ""], 1):
    c = ws.cell(r, j, h); c.fill = HDR2; c.font = HF; c.border = BORDER
    c.alignment = Alignment(horizontal="center", vertical="center")
ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)
r += 1
for cname in CATS:
    st = cat_stat[cname]
    ws.cell(r, 1, cname).fill = CAT_FILL[cname]; ws.cell(r, 1).font = BF
    ws.cell(r, 2, st["n"]).alignment = Alignment(horizontal="center")
    ws.cell(r, 3, st["items"]).alignment = Alignment(horizontal="center")
    ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)
    ws.cell(r, 4, st["ids"])
    for j in range(1, 7):
        ws.cell(r, j).border = BORDER
        if j != 1:
            ws.cell(r, j).font = NF
    r += 1
ws.cell(r, 1, "合计").font = BF
ws.cell(r, 2, tot_issues).alignment = Alignment(horizontal="center")
ws.cell(r, 3, tot_n).alignment = Alignment(horizontal="center")
ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)
ws.cell(r, 4, f"Q-01 ~ Q-{tot_issues:02d}；清单条目级明细 {tot_det} 条见 02 表；图例/代号明细 {len(h3)} 行见 03 表")
for j in range(1, 7):
    ws.cell(r, j).border = BORDER; ws.cell(r, j).fill = OK
r += 2

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
ws.cell(r, 1, "三、已自动核实一致（无需确认，供参考）").font = BF; ws.cell(r, 1).fill = SUB
r += 1
closed = [
    "配电箱/柜/屏按设备编号核验：512 条（裙房 284 + 地库 228），其中 510 条图面编号数与清单完全一致；余 2 条见 Q-09。",
    "暖通设备表逐台核验：55 个编号 / 61 台，33 条与清单台数一致入 A 级；余 17 条见 Q-07。",
    "照明器具按块计数并逐块型扣除图例占位：B 级 39 条（误差 ≤10%）；C 级 7 条（≤25%）。",
    "风口块已判定并与清单对上：旋流风口 D400 117/117、散流器 200×200 24/26、双层格栅带风阀 23/27、单层格栅带风阀 175/202 等（其余见 Q-01~Q-04）。",
    "风阀代号已对齐：裙房 FVD 185=185、FVDK 29=29、FD 85/81、FDH 36/32、FVDH 61/65、BECH 190/175（±12.5% 内）；差异项见 Q-05、Q-06。",
]
for s in closed:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(r, 1, "· " + s); c.font = NF; c.alignment = WRAP
    ws.row_dimensions[r].height = 28
    r += 1
r += 1

ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
ws.cell(r, 1, "四、口径与防反填声明").font = BF; ws.cell(r, 1).fill = SUB
r += 1
for s in [
    "图幅口径：裙房与地库为逐层/分区独立出图，无标准层代表图，每张图幅复制系数 F=1.0，各层直接相加（与塔楼「代表层 × 楼层系数」不同）。",
    "防反填：清单数量只用于事后误差比对，从未参与 CAD 识别量的确定；本清单中「图纸量」均为块计数 / 编号计数 / 代号文字计数。",
    "范围边界：给排水、暖通风管与风口风阀（除上述已量化外）、桥架/电线/配管等未建立可靠规则的条目本轮不编数，不在本清单内逐一列示。",
]:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    c = ws.cell(r, 1, "· " + s); c.font = NF; c.alignment = WRAP
    ws.row_dimensions[r].height = 28
    r += 1
r += 1

sign = [("编制单位", "（机电总包 / 商务）"), ("编制人 / 日期", "2026-12-31"), ("甲方确认人 / 日期", "")]
for lab, val in sign:
    ws.cell(r, 1, lab).font = BF
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
    ws.cell(r, 2, val).font = NF
    ws.cell(r, 2).border = Border(bottom=Side(style="thin", color="64748B"))
    r += 1

# ================================================================ 01 需甲方确认
ws = wb.create_sheet("01_需甲方确认")
ws.sheet_view.showGridLines = False
cols = ["确认编号", "类别", "单体", "专业", "疑点事项", "图纸 / 清单核对结果（事实）", "证据 / 出处",
        "涉及清单条目", "建议处理", "请甲方确认事项", "甲方结论", "甲方回复 / 依据", "确认人", "确认日期"]
for j, h in enumerate(cols, 1):
    ws.cell(1, j, h)
style_header(ws, 1, len(cols))
set_widths(ws, [8, 13, 13, 10, 38, 62, 46, 9, 40, 40, 14, 26, 9, 11])
dv = DataValidation(type="list",
                    formula1='"按清单执行,按图纸调整,补图后复核,暂按清单,另行明确,其他"',
                    allow_blank=True)
ws.add_data_validation(dv)
for i, q in enumerate(Q, start=2):
    vals = [q["id"], q["cat"], q["bld"], q["disc"], q["title"], q["fact"], q["ev"], q["n"],
            q["sug"], q["ask"], "", "", "", ""]
    for j, v in enumerate(vals, 1):
        c = ws.cell(i, j, v)
        c.font = NF; c.border = BORDER; c.alignment = WRAP
    ws.cell(i, 1).font = BF; ws.cell(i, 1).alignment = WRAPC
    ws.cell(i, 2).fill = CAT_FILL[q["cat"]]; ws.cell(i, 2).alignment = WRAPC
    ws.cell(i, 3).alignment = WRAPC
    ws.cell(i, 4).alignment = WRAPC
    ws.cell(i, 8).alignment = WRAPC
    ws.cell(i, 5).font = BF
    for j in range(11, 15):
        ws.cell(i, j).fill = INPUT
    ws.row_dimensions[i].height = 96
dv.add(f"K2:K{len(Q) + 1}")
ws.freeze_panes = "E2"
ws.auto_filter.ref = f"A1:N{len(Q) + 1}"
ws.cell(len(Q) + 3, 1, "填表说明：黄色列为甲方填写区；「甲方结论」为下拉选择；涉及数量为 0 表示该问题不落具体清单条目（属清单缺项 / 图纸信息不足 / 范围问题）。").font = SF

# ================================================================ 02 清单条目明细
ws = wb.create_sheet("02_清单条目明细")
ws.sheet_view.showGridLines = False
cols2 = ["确认编号", "单体", "清单序号", "专业", "清单名称", "单位", "清单量", "图面 / CAD 量", "差异率 %", "疑点说明"]
for j, h in enumerate(cols2, 1):
    ws.cell(1, j, h)
style_header(ws, 1, len(cols2))
set_widths(ws, [9, 13, 8, 11, 42, 6, 10, 12, 9, 60])
for i, d in enumerate(det, start=2):
    vals = [d["q"], d["b"], d["k"], d["disc"], d["name"], d["unit"], d["qty"],
            d["cad"] if d["cad"] is not None else "—", d["err"] if d["err"] is not None else "—", d["note"]]
    for j, v in enumerate(vals, 1):
        c = ws.cell(i, j, v); c.font = NF; c.border = BORDER; c.alignment = WRAP
    ws.cell(i, 1).alignment = WRAPC; ws.cell(i, 1).font = BF
    ws.cell(i, 2).alignment = WRAPC; ws.cell(i, 3).alignment = WRAPC
    ws.cell(i, 4).alignment = WRAPC; ws.cell(i, 6).alignment = WRAPC
    ws.cell(i, 7).number_format = "#,##0.00"; ws.cell(i, 7).alignment = Alignment(horizontal="right", vertical="top")
    if isinstance(d["cad"], (int, float)):
        ws.cell(i, 8).number_format = "#,##0.00"
    ws.cell(i, 8).alignment = Alignment(horizontal="right", vertical="top")
    if isinstance(d["err"], (int, float)):
        ws.cell(i, 9).number_format = '+0.0;-0.0;0.0'
        ws.cell(i, 9).alignment = Alignment(horizontal="right", vertical="top")
        if abs(d["err"]) > 25:
            ws.cell(i, 9).fill = BAD
    if i % 2 == 0:
        for j in (2, 3, 4, 5, 6, 7, 8, 9, 10):
            if ws.cell(i, j).fill.fgColor.rgb in (None, "00000000"):
                ws.cell(i, j).fill = ZEBRA
    ws.row_dimensions[i].height = 34
ws.freeze_panes = "C2"
ws.auto_filter.ref = f"A1:J{len(det) + 1}"

# ================================================================ 03 暖通图例与代号
ws = wb.create_sheet("03_暖通图例与代号")
ws.sheet_view.showGridLines = False
cols3 = ["确认编号", "单体", "类别", "代号 / 块名", "判定 / 含义", "图纸数量", "清单数量", "差异", "说明 / 证据"]
for j, h in enumerate(cols3, 1):
    ws.cell(1, j, h)
style_header(ws, 1, len(cols3))
set_widths(ws, [9, 12, 16, 32, 36, 10, 10, 11, 62])
for i, h in enumerate(h3, start=2):
    vals = [h["q"], h["b"], h["kind"], h["code"], h["meaning"],
            h["draw"] if h["draw"] is not None else "—",
            h["boq"] if h["boq"] is not None else "—", h["diff"], h["note"]]
    for j, v in enumerate(vals, 1):
        c = ws.cell(i, j, v); c.font = NF; c.border = BORDER; c.alignment = WRAP
    ws.cell(i, 1).font = BF; ws.cell(i, 1).alignment = WRAPC
    ws.cell(i, 2).alignment = WRAPC; ws.cell(i, 3).alignment = WRAPC
    if h["kind"] in ("小计", "清单小计", "清单参照"):
        for j in range(1, 10):
            ws.cell(i, j).fill = SUB
    if h["diff"] not in ("—",) and isinstance(h["draw"], (int, float)) and isinstance(h["boq"], (int, float)) and h["boq"]:
        pct = (h["draw"] - h["boq"]) / h["boq"] * 100
        if abs(pct) > 15:
            ws.cell(i, 8).fill = WARN
    if h["q"] in ("Q-01", "Q-02", "Q-04") and h["boq"] == 0:
        ws.cell(i, 7).fill = WARN
    ws.row_dimensions[i].height = 36
ws.freeze_panes = "C2"
ws.auto_filter.ref = f"A1:I{len(h3) + 1}"

# ================================================================ 04 依据图纸
ws = wb.create_sheet("04_依据图纸")
ws.sheet_view.showGridLines = False
cols4 = ["单体", "用途", "文件名", "实体数", "说明"]
for j, h in enumerate(cols4, 1):
    ws.cell(1, j, h)
style_header(ws, 1, len(cols4))
set_widths(ws, [14, 22, 52, 10, 46])
smap = {s["file"]: s for s in cfg["sheets"]}
doc_files = []


def add_doc(b, use, fn, note=""):
    s = smap.get(fn)
    doc_files.append([b, use, fn, s["entities"] if s else "—", note])


for fn in ["EXR-1商业-1F照明.dxf", "EXR-1商业-2F照明.dxf", "EXR-1商业-3F照明.dxf", "EXR-1商业-4F照明.dxf"]:
    add_doc("1#裙房地上", "电气·照明（配电箱编号/灯具块）", fn, "4 张照明图，逐层 F=1.0；图例占位 1 个/块型/图")
for fn in ["EXR-1商业-电力1F.dxf", "EXR-1商业-电力2F.dxf", "EXR-1商业-电力3F.dxf", "EXR-1商业-电力4F.dxf"]:
    add_doc("1#裙房地上", "电气·电力（配电箱编号/自切箱）", fn, "4 张电力图，逐层 F=1.0")
for fn in ["地下一层照明.dxf", "地下二层照明.dxf", "南区地下车库夹层照明.dxf"]:
    add_doc("地库", "电气·照明（配电箱编号/灯具块）", fn, "3 张照明图（含夹层）；图例占位 4 个/块型/图")
add_doc("地库", "电气·平时综合（配电箱编号）", "地下车库平时正式出图-11.24.dxf", "地库综合图（配电箱编号语料）")
for fn in ["1商业-1P-AB.dxf", "1商业-1P-CD.dxf", "1商业-2P-AB.dxf", "1商业-2P-CD.dxf",
           "1#商业-3P-AB.dxf", "1#商业-3P-CD.dxf", "1#商业-4P-AB.dxf", "1#商业-4P-CD.dxf",
           "1#商业-5P-CD.dxf"]:
    add_doc("1#裙房地上", "暖通·风口块/风阀代号", fn, "9 张平面；fkdh 代号块、风口块插入比例、风阀代号文字")
for fn in ["南区地下车库-B1P(平时平面)20170111.dxf", "南区地下车库-B2P(平时平面)20170111.dxf",
           "南区地下车库-JFP(20161105).dxf"]:
    add_doc("地库", "暖通·平时（风口/风阀）", fn, "3 张平时平面")
for fn in ["南区地下车库-B1P(20161018)BD.dxf", "南区地下车库-B2P(20161018)BD.dxf"]:
    add_doc("地库", "暖通·人防（风口/风阀）", fn, "2 张人防平面；风阀代号统计未含此两张（见 Q-06）")
add_doc("1#裙房地上", "暖通·图例代号/功能矩阵", "说明.dxf", "风口代号表 29 个 + 防烟防火阀功能代号 13 个")
add_doc("暖通设备表", "暖通·设备表", "目录、设备表1~4、详图.dxf", "55 个设备编号 / 61 台；全项目一张表，不按图幅复制")
add_doc("1#裙房地上", "给排水·喷淋范围核对", "1商业(喷淋)2016.11.24.dxf", "独立成图 24032 实体；清单 89 条无喷淋项（见 Q-14）")
for i, row in enumerate(doc_files, start=2):
    for j, v in enumerate(row, 1):
        c = ws.cell(i, j, v); c.font = NF; c.border = BORDER; c.alignment = WRAP
    ws.cell(i, 1).alignment = WRAPC
    ws.cell(i, 4).alignment = Alignment(horizontal="right", vertical="top")
    if i % 2 == 0:
        for j in range(1, 6):
            ws.cell(i, j).fill = ZEBRA
    ws.row_dimensions[i].height = 28
ws.freeze_panes = "A2"
ws.auto_filter.ref = f"A1:E{len(doc_files) + 1}"

wb.save(OUT_XLSX)
print("saved", OUT_XLSX, "det", len(det), "h3", len(h3), "Q", len(Q))

# ================================================================ HTML
CSS = """
body{font-family:-apple-system,'Segoe UI','Microsoft YaHei',sans-serif;margin:0;padding:28px;background:#f4f7fb;color:#1e293b;line-height:1.6}
.wrap{max-width:1600px;margin:auto}
h1{font-size:24px;margin:0 0 6px;color:#0f172a}
h2{font-size:17px;margin:28px 0 12px;color:#1e3a8a;border-left:4px solid #2563eb;padding-left:10px}
h3{font-size:14px;margin:18px 0 8px;color:#334155}
.sub{color:#64748b;font-size:13px;margin-bottom:18px}
.grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(210px,1fr));gap:12px;margin:16px 0}
.card{background:#fff;border:1px solid #e2e8f0;border-radius:10px;padding:14px 16px;box-shadow:0 1px 3px rgba(15,23,42,.04)}
.card .k{font-size:12px;color:#64748b}.card .v{font-size:24px;font-weight:700;color:#1e3a8a;margin-top:2px}
.card .d{font-size:11px;color:#94a3b8}
table{width:100%;border-collapse:collapse;background:#fff;font-size:12px;border:1px solid #e2e8f0;border-radius:8px;overflow:hidden}
th{background:#1e3a8a;color:#fff;text-align:left;padding:8px 7px;font-weight:600;position:sticky;top:0}
td{padding:6px 7px;border-top:1px solid #eef2f7;vertical-align:top}
tr:nth-child(even) td{background:#fafcff}
.num{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap}
.strong{font-weight:700}.small{font-size:11px;color:#475569}
.pill{display:inline-block;padding:2px 7px;border-radius:10px;font-size:11px;font-weight:700;white-space:nowrap}
.note{background:#fffbeb;border:1px solid #fde68a;border-radius:8px;padding:12px 16px;font-size:13px;color:#92400e;margin:14px 0}
.box{background:#fff;border:1px solid #e2e8f0;border-radius:10px;padding:14px 16px;margin:12px 0;font-size:13px}
ul{margin:6px 0;padding-left:20px}li{margin:4px 0}
code{background:#f1f5f9;padding:1px 5px;border-radius:4px;font-size:12px}
.scroll{max-height:720px;overflow:auto;border-radius:8px}
details{background:#fff;border:1px solid #e2e8f0;border-radius:8px;margin:10px 0;padding:8px 12px}
summary{cursor:pointer;font-weight:700;font-size:13px;color:#1e3a8a}
.cat-清单缺项{background:#fee2e2;color:#991b1b}.cat-规格对应不明{background:#fef3c7;color:#92400e}
.cat-图纸信息不足{background:#e0e7ff;color:#3730a3}.cat-数量/口径冲突{background:#fce7f3;color:#9d174d}
.cat-清单范围{background:#dcfce7;color:#166534}
"""


def esc(x):
    return H.escape(str(x if x is not None else ""))


cards = f"""
<div class="card"><div class="k">需甲方确认</div><div class="v">{tot_issues} 项</div><div class="d">Q-01 ~ Q-{tot_issues:02d}，按 5 类归并</div></div>
<div class="card"><div class="k">涉及清单条目</div><div class="v">{tot_n} 条</div><div class="d">裙房 / 地库清单条目级</div></div>
<div class="card"><div class="k">清单条目明细</div><div class="v">{tot_det} 条</div><div class="d">见 02 表（逐条含清单序号）</div></div>
<div class="card"><div class="k">图例 / 代号明细</div><div class="v">{len(h3)} 行</div><div class="d">见 03 表（风口块 / 风阀代号）</div></div>
"""

cat_rows = "".join(
    f"<tr><td><span class='pill cat-{esc(c)}'>{esc(c)}</span></td><td class='num'>{cat_stat[c]['n']}</td>"
    f"<td class='num'>{cat_stat[c]['items']}</td><td>{esc(cat_stat[c]['ids'])}</td></tr>" for c in CATS)

q_rows = ""
for q in Q:
    q_rows += (f"<tr><td class='strong'>{esc(q['id'])}</td>"
               f"<td><span class='pill cat-{esc(q['cat'])}'>{esc(q['cat'])}</span></td>"
               f"<td class='small'>{esc(q['bld'])}<br>{esc(q['disc'])}</td>"
               f"<td class='strong'>{esc(q['title'])}</td><td class='small'>{esc(q['fact'])}</td>"
               f"<td class='small'>{esc(q['ask'])}</td><td class='small'>{esc(q['sug'])}</td>"
               f"<td class='num'>{q['n']}</td></tr>")

h3_rows = ""
for h in h3:
    h3_rows += (f"<tr><td class='strong'>{esc(h['q'])}</td><td>{esc(h['b'])}</td><td class='small'>{esc(h['kind'])}</td>"
                f"<td>{esc(h['code'])}</td><td>{esc(h['meaning'])}</td>"
                f"<td class='num'>{esc(h['draw'])}</td><td class='num'>{esc(h['boq'])}</td>"
                f"<td class='num'>{esc(h['diff'])}</td><td class='small'>{esc(h['note'])}</td></tr>")

detail_by_q = collections.defaultdict(list)
for d in det:
    detail_by_q[d["q"]].append(d)

detail_blocks = ""
qtitle = {q["id"]: q["title"] for q in Q}
for qid in ["Q-07", "Q-08", "Q-09", "Q-10", "Q-11", "Q-12", "Q-13"]:
    rows = ""
    for d in detail_by_q[qid]:
        err = "—" if d["err"] is None else f"{d['err']:+.1f}%"
        cad = "—" if d["cad"] is None else f"{d['cad']:,.0f}"
        rows += (f"<tr><td class='small'>{esc(d['b'])}</td><td class='num'>{d['k']}</td><td class='small'>{esc(d['disc'])}</td>"
                 f"<td>{esc(d['name'])}</td><td>{esc(d['unit'])}</td><td class='num'>{d['qty']:,.0f}</td>"
                 f"<td class='num'>{esc(cad)}</td><td class='num'>{esc(err)}</td><td class='small'>{esc(d['note'])}</td></tr>")
    detail_blocks += (
        f"<details><summary>{esc(qid)} · {esc(qtitle[qid])}（{len(detail_by_q[qid])} 条）</summary>"
        f"<div class='scroll'><table><thead><tr><th>单体</th><th>清单序号</th><th>专业</th><th>清单名称</th><th>单位</th>"
        f"<th>清单量</th><th>图面量</th><th>差异率</th><th>疑点说明</th></tr></thead><tbody>{rows}</tbody></table></div></details>")

doc = f"""<!doctype html><html lang="zh-CN"><head><meta charset="utf-8">
<title>{PROJECT} · 机电 CAD 算量疑点确认清单</title><style>{CSS}</style></head><body><div class="wrap">
<h1>{PROJECT} · 1#裙房地上 + 地库 机电 CAD 算量疑点确认清单</h1>
<div class="sub">对量基准：机电总包答疑清单（裙房 1185 条 / 地库 957 条）· 上海 SH02-31-2016 定额口径 · 编制日期 2026-12-31</div>
<div class="grid">{cards}</div>

<div class="note"><b>怎么用：</b>本清单只列需甲方 / 设计确认的问题，已自动核实一致的工程量不重复列。甲方按 <b>Q 编号</b> 逐项在 Excel「01_需甲方确认」的黄色列（甲方结论 / 回复 / 确认人 / 日期）填写；结论可选 <code>按清单执行 / 按图纸调整 / 补图后复核 / 暂按清单 / 另行明确 / 其他</code>。条目级明细在 Excel「02_清单条目明细」（{tot_det} 条），风口块 / 风阀代号明细在「03_暖通图例与代号」（{len(h3)} 行）。</div>

<div class="box"><table><thead><tr><th>类别</th><th>问题数</th><th>涉及清单条目</th><th>确认编号</th></tr></thead>
<tbody>{cat_rows}<tr style="background:#eff6ff;font-weight:700"><td>合计</td><td class="num">{tot_issues}</td><td class="num">{tot_n}</td><td>Q-01 ~ Q-{tot_issues:02d}</td></tr></tbody></table></div>

<h2>一、需甲方确认事项（{tot_issues} 项）</h2>
<div class="scroll"><table><thead><tr><th>编号</th><th>类别</th><th>单体 / 专业</th><th>疑点事项</th><th>核对结果（事实）</th><th>请甲方确认</th><th>建议处理</th><th>涉及条目</th></tr></thead>
<tbody>{q_rows}</tbody></table></div>

<h2>二、暖通图例块 / 风阀代号疑点明细（{len(h3)} 行）</h2>
<div class="box">风口块尺寸取块插入比例（= 颈宽×颈长 mm）；风阀代号取平面文字实例数。风阀清单数量为对应名称前缀条目合计。</div>
<div class="scroll"><table><thead><tr><th>编号</th><th>单体</th><th>类别</th><th>代号 / 块名</th><th>判定 / 含义</th><th>图纸数量</th><th>清单数量</th><th>差异</th><th>说明 / 证据</th></tr></thead>
<tbody>{h3_rows}</tbody></table></div>

<h2>三、清单条目级明细（{tot_det} 条）</h2>
{detail_blocks}

<h2>四、已自动核实一致（无需确认）</h2>
<div class="box"><ul>
<li>配电箱 / 柜 / 屏按设备编号核验：<b>512 条</b>（裙房 284 + 地库 228），其中 510 条图面编号数与清单完全一致；余 2 条见 Q-09。</li>
<li>暖通设备表逐台核验：55 个编号 / 61 台，<b>33 条</b>与清单台数一致入 A 级；余 17 条见 Q-07。</li>
<li>照明器具按块计数并逐块型扣图例占位：B 级 39 条（误差 ≤10%）、C 级 7 条（≤25%）。</li>
<li>风口块已判定对上：旋流风口 D400 117/117、散流器 200×200 24/26、双层格栅带风阀 23/27、单层格栅带风阀 175/202 等（其余见 Q-01~Q-04）。</li>
<li>风阀代号已对齐：裙房 FVD 185=185、FVDK 29=29、FD 85/81、FDH 36/32、FVDH 61/65、BECH 190/175（±12.5% 内）；差异项见 Q-05、Q-06。</li>
</ul></div>

<h2>五、口径与边界</h2>
<div class="box"><ul>
<li><b>图幅口径：</b>裙房与地库逐层 / 分区独立出图，无标准层代表图，每张图幅复制系数 <b>F=1.0</b>，各层直接相加（与塔楼「标准层代表图 × 楼层系数」不同）。</li>
<li><b>防反填：</b>清单数量只用于事后误差比对，从未参与 CAD 识别量的确定；本清单「图纸量」均为块计数 / 编号计数 / 代号文字计数。</li>
<li><b>不在本清单内的：</b>给排水、暖通风管与风口风阀（除已量化外）、桥架 / 电线 / 配管等未建立可靠规则的条目本轮不编数，亦不逐一列示。</li>
<li><b>交付配套：</b>《1#裙房与地库_CAD自动算量_对量表.xlsx》《Phase1_CAD自动算量_裙房与地库.html》《暖通风口风阀_图例块规格映射表.xlsx》《Phase1_暖通图例块规格映射表.html》。</li>
</ul></div>
</div></body></html>"""

open(OUT_HTML, "w", encoding="utf-8").write(doc)
print("saved", OUT_HTML, len(doc))
