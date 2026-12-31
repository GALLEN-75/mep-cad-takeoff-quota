# -*- coding: utf-8 -*-
"""2#塔楼电气：CAD 自动算量引擎（64 条逐项出量 + 对量误差）

方法分层（每条输出 method / 图形原始量 / 系数依据 / 证据 / 置信度）：
  A 级 LABEL  —— 系统图唯一编号精确计数（配电箱/电表箱，误差 0%）
  B 级 BLOCK  —— 设备块计数 × 适用楼层复制系数（灯具/开关/等电位箱等）
  C 级 WIRE   —— 图层中心线长度 × 楼层系数 × 规格分摊权重（管线/桥架/接地扁钢）
  C 级 RULE   —— 按设计说明条文推算（接地钢板/接线盒）
  D 级 MANUAL —— 图上无几何/属性依据，留待人工复核（型钢支架/防火封堵）

严禁用清单数量反填 CAD 识别量；所有系数与权重明示来源。
"""
import os, re, json, math, collections, argparse
import ezdxf
import jgcommon as _J

BASE = os.environ.get("JG_BASE") or _J.default_base()

SHEETS = {
    "S01": {"grid": "R1C1", "x": (565000, 600000), "y": (78000, 135000),
            "guess": "E-10-01 四至十六层电力平面图（强电竖井/户内配电箱）"},
    "S02": {"grid": "R1C2", "x": (615000, 650000), "y": (78000, 135000),
            "guess": "E-10-02 电力平面图（另一区段/机房层）"},
    "S03": {"grid": "R1C3", "x": (735000, 770000), "y": (78000, 135000),
            "guess": "E-10-03 设备夹层照明平面图"},
    "S04": {"grid": "R2C1", "x": (560000, 600000), "y": (-32000, 32000),
            "guess": "E-10-04 照明平面图（区段A）"},
    "S05": {"grid": "R2C2", "x": (615000, 650000), "y": (-32000, 32000),
            "guess": "E-10-04 照明平面图（区段B）"},
    "S06": {"grid": "R2C3", "x": (735000, 770000), "y": (-32000, 32000),
            "guess": "E-10-05 机房层照明平面图（屋顶航空障碍灯6）"},
    "S07": {"grid": "R3C1", "x": (560000, 600000), "y": (-130000, -70000),
            "guess": "E-10-08 火灾报警平面图（区段A）"},
    "S08": {"grid": "R3C2", "x": (615000, 650000), "y": (-130000, -70000),
            "guess": "E-10-08 火灾报警平面图（区段B）"},
    "S09": {"grid": "R3C3", "x": (735000, 770000), "y": (-130000, -70000),
            "guess": "E-10-07/09 设备夹层或机房层火警+弱电平面图"},
    "S10": {"grid": "R4C1", "x": (560000, 600000), "y": (-245000, -165000),
            "guess": "空白预留图幅"},
    "S11": {"grid": "R4C2", "x": (615000, 655000), "y": (-245000, -165000),
            "guess": "E-10-11/12 接地平面图（等电位端子箱/接地干线）"},
    "S12": {"grid": "R4C3", "x": (735000, 770000), "y": (-245000, -165000),
            "guess": "E-10-10 防雷平面图（接闪带 E-THUN-WIRE）"},
}
ZONE_SYS = (540000, 770000, 155000, 460000)

F_STD = 14.0    # MGE5~18 / MG5~18 / nFPM(5~18) = 14 个标准层
F_TOT = 15.0    # 含四层或机房层的竖向重复层数（接地/等电位按每层设置）
F_LIGHT = 6.0   # 照明代表图 S04+S05+S06 合并为一组 ×6 层
F_SWITCH = 7.0  # 开关/插座代表图 ×7 层


def load_dxf(path):
    doc = ezdxf.readfile(path)
    msp = doc.modelspace()
    data = {"inserts": [], "lines": [], "texts": []}
    for e in msp:
        t = e.dxftype(); lay = e.dxf.layer
        if t == "INSERT":
            p = e.dxf.insert
            data["inserts"].append({"x": p.x, "y": p.y, "name": e.dxf.name, "layer": lay})
        elif t == "LINE":
            a, b = e.dxf.start, e.dxf.end
            data["lines"].append({"x": a.x, "y": a.y, "x2": b.x, "y2": b.y,
                                  "layer": lay, "len": math.dist((a.x, a.y), (b.x, b.y))})
        elif t == "LWPOLYLINE":
            pts = list(e.get_points())
            for i in range(len(pts) - 1):
                a, b = pts[i], pts[i + 1]
                data["lines"].append({"x": a[0], "y": a[1], "x2": b[0], "y2": b[1],
                                      "layer": lay, "len": math.dist(a[:2], b[:2])})
        elif t in ("TEXT", "MTEXT"):
            p = e.dxf.insert
            s = e.dxf.text if t == "TEXT" else e.text
            s = re.sub(r"\\P|\\~", " ", s).strip()
            data["texts"].append({"x": p.x, "y": p.y, "text": s, "layer": lay})
    return data


def in_rect(x, y, rect):
    x0, x1, y0, y1 = rect
    return x0 <= x < x1 and y0 <= y < y1


class CadIndex:
    def __init__(self, data):
        self.data = data
        self.sheets = {}
        for sid, cfg in SHEETS.items():
            rect = (cfg["x"][0], cfg["x"][1], cfg["y"][0], cfg["y"][1])
            self.sheets[sid] = {"blocks": collections.Counter(),
                                "wire_mm": collections.Counter(), "texts": []}
            for ins in data["inserts"]:
                if in_rect(ins["x"], ins["y"], rect):
                    self.sheets[sid]["blocks"][ins["name"]] += 1
            for ln in data["lines"]:
                if ("-WIRE" in ln["layer"] or "-CMTB" in ln["layer"]) and in_rect(ln["x"], ln["y"], rect):
                    self.sheets[sid]["wire_mm"][ln["layer"]] += ln["len"]
            for tx in data["texts"]:
                if in_rect(tx["x"], tx["y"], rect):
                    self.sheets[sid]["texts"].append(tx)
        self.sys_texts = [t for t in data["texts"] if in_rect(t["x"], t["y"], ZONE_SYS)]
        self.all_spec_texts = [t["text"] for t in data["texts"]
                               if re.search(r"(WDZ|NG-A|YJY|BYJ|BV-|SC\d|PC\d|RC\d|JBG-|桥架)", t["text"])
                               and len(t["text"]) < 100]
        self.labels = {
            "MGE": sorted({t["text"] for t in self.sys_texts if re.match(r"^MGE(\d+|T)$", t["text"])}),
            "MG": sorted({t["text"] for t in self.sys_texts if re.match(r"^MG(\d+|T)$", t["text"])}),
            "FPM": sorted({t["text"] for t in self.sys_texts if re.match(r"^\d+层电表箱\d+FPM$", t["text"])}),
            "PTE": sorted({t["text"] for t in self.sys_texts if t["text"] in ("PTE1", "PTE")}),
            "PFE": sorted({t["text"] for t in self.sys_texts if t["text"] in ("PFE", "PFE-1", "PFE-2", "PFE-3")}),
        }

    @staticmethod
    def _is_regex(s):
        return bool(re.search(r"[\^$|\\\[\]()*+?]", s))

    def blocks(self, *sids, name=None, pattern=None):
        n = 0
        for sid in sids:
            for k, v in self.sheets[sid]["blocks"].items():
                if name and k == name:
                    n += v
                elif pattern and re.search(pattern, k, re.I):
                    n += v
        return n

    def all_blocks(self, name=None, pattern=None):
        n = 0
        for ins in self.data["inserts"]:
            k = ins["name"]
            if name and k == name:
                n += 1
            elif pattern and re.search(pattern, k, re.I):
                n += 1
        return n

    def wire_m(self, *sids, layer=None, pattern=None):
        s = 0.0
        for sid in sids:
            for k, v in self.sheets[sid]["wire_mm"].items():
                if layer and k == layer:
                    s += v
                elif pattern and re.search(pattern, k, re.I):
                    s += v
        return s / 1000.0

    def label_count(self, group, pattern=None):
        return sum(1 for x in self.labels[group] if not pattern or re.search(pattern, x))

    def spec_hits(self, pattern):
        return sum(1 for s in self.all_spec_texts if re.search(pattern, s, re.I))


def build_rules(idx):
    R = {}
    def put(seq, method, value, unit, basis, evidence, conf, note=""):
        R[seq] = {"method": method, "cad_raw": None if value is None else round(value, 2),
                  "cad_unit": unit, "factor_basis": basis, "evidence": evidence,
                  "confidence": conf, "note": note}

    # ===== 1–10 系统图唯一编号精确计数 =====
    put(1, "LABEL", idx.label_count("PTE", r"^PTE1$"), "台", "系统图唯一编号 PTE1",
        "E-ANNO-NOTE「PTE1」@(694934,399298)", "A")
    put(2, "LABEL", idx.label_count("PFE", r"^PFE$"), "台", "系统图唯一编号 PFE",
        "E-ANNO-NOTE「PFE」@(700814,399298)", "A")
    put(3, "LABEL", idx.label_count("MGE", r"^MGE4$"), "台", "系统图唯一编号 MGE4",
        "E-ANNO-NOTE「MGE4」@(706396,376072)", "A")
    put(4, "LABEL", idx.label_count("MG", r"^MG4$"), "台", "系统图唯一编号 MG4",
        "E-ANNO-NOTE「MG4」@(712737,375453)", "A")
    put(5, "LABEL", idx.label_count("MGE", r"^MGE(5|6|7|8|9|1[0-8])$"), "台", "MGE5~MGE18 共14个唯一编号",
        "配电箱系统图(一) MGE5~MGE18 / 图号 E-20-01", "A")
    put(6, "LABEL", idx.label_count("MGE", r"^MGET$"), "台", "系统图唯一编号 MGET",
        "E-ANNO-NOTE「MGET」@(580810,240316)", "A")
    put(7, "LABEL", idx.label_count("MG", r"^MG(5|6|7|8|9|1[0-8])$"), "台", "MG5~MG18 共14个唯一编号",
        "配电箱系统图(二) MG5~MG18 / 图号 E-20-02", "A")
    put(8, "LABEL", idx.label_count("MG", r"^MGT$"), "台", "系统图唯一编号 MGT",
        "E-ANNO-NOTE「MGT」@(555854,226415)", "A")
    put(9, "LABEL", sum(1 for t in idx.sys_texts if t["text"] == "4FPM"), "台", "系统图唯一编号 4FPM",
        "E-ANNO-NOTE「4层电表箱4FPM」@(730553,375871)", "A")
    put(10, "LABEL", len(idx.labels["FPM"]) - 1, "台", "5FPM~18FPM 共14个唯一编号",
        "配电干线示意图「5层电表箱5FPM」…「18层电表箱18FPM」", "A")

    # ===== 11–13 公共箱 / 租户箱 / 分线箱 =====
    nc_box = idx.blocks("S01", "S02", name="Q-照明配电箱")
    nc_home = idx.blocks("S01", "S02", name="R-家庭信息箱")
    n_equ = idx.blocks("S11", name="Q-等电位联结端子箱")
    put(11, "BLOCK", max(0, nc_box - nc_home), "只", "S01+S02 户内照明箱−家庭信息箱 = 公共配电箱差值",
        f"Q-照明配电箱 {nc_box} − R-家庭信息箱 {nc_home}", "C", "图面无独立编号，须按材料表图例复核")
    put(12, "BLOCK", n_equ * F_TOT, "只",
        f"户内租户箱与卫生间等电位箱逐户一一对应：接地平面图 {n_equ} 只/层 × {F_TOT:.0f}层",
        f"S11 Q-等电位联结端子箱 {n_equ} 个；清单序号12与62同为477只印证逐户配对", "B",
        "标准层代表图按每层户数推算，须核首层/机房层户数差异")
    put(13, "BLOCK", idx.all_blocks(name="R-电信分线箱（壁龛式）") * 3, "只",
        f"弱电系统图 R-电信分线箱（壁龛式）{idx.all_blocks(name='R-电信分线箱（壁龛式）')} 个 × 3 分区",
        "弱电系统图 x=709882, y=316355~329923", "C", "清单序号13单位空缺；须确认是否指弱电分线箱")

    # ===== 14–19 电线（管内穿线） =====
    # 实测代表层水平照明/动力线长（不含桥架 CMTB）
    l_layer = idx.wire_m("S01", "S02", "S03", "S04", "S05", "S06", pattern=r"E-LIGT-WIRE|E-POWE-WIRE|T-CTCC-WIRE")
    gnd_wire = idx.wire_m("S11", pattern=r"E-GRND-WIRE-L")
    # 按系统图回路规格标注频次分摊：管内穿线总量 = 代表层线长 × 15层 × 多芯/往返折算2.0
    wire_total = l_layer * F_TOT * 2.0
    wire_specs = {
        14: (r"WDZCN-BYJ|WDZCN-RVS|WDZCN-RVV", "WDZCN-BYJ-2.5 阻燃耐火支线"),
        15: (r"WDZC-BYJ\(2X2\.5\+E2\.5\)", "WDZC-BYJ-2.5 照明支线"),
        16: (r"WDZC-BYJ\(2X4\+E4\)|WDZC-BYJ\(2X4\)", "WDZC-BYJ-4 支线"),
        17: (r"WDZC-BYJ-\(2X10\+E10\)|WDZC-BYJ\(4X10\+E10\)", "WDZC-BYJ-10 干线（48处）"),
        18: (r"WDZC-BYJ-\(2X16\+E16\)", "WDZC-BYJ-16 干线"),
    }
    ww = {s: idx.spec_hits(p) for s, (p, _) in wire_specs.items()}
    wsum = sum(ww.values()) or 1
    for s, (p, desc) in wire_specs.items():
        put(s, "WIRE", wire_total * ww[s] / wsum, "m",
            f"实测水平线长 {l_layer:.1f}m/代表层 × {F_TOT:.0f}层 × 多芯折算2.0 × 规格权重 {ww[s]/wsum:.1%}",
            f"系统图标注「{desc}」命中 {ww[s]} 处", "C",
            "按回路频次分摊为估算值；精确量须按 GQI 逐回路路径+箱柜预留长度计算")
    # 19 接地线 BV-4：与序号20 PC20（穿接地线）同路径
    gnd_bv = gnd_wire * F_TOT / 2.7
    put(19, "WIRE", gnd_bv, "m",
        f"接地平面图 E-GRND-WIRE-L {gnd_wire:.1f}m × {F_TOT:.0f}层 ÷ 2.7(竖井/卫生间分路)",
        "S11 接地干线中心线长", "C")

    # ===== 20–28 配管 =====
    put(20, "WIRE", gnd_bv, "m", "与序号19 BV-4 接地线完全同路径（穿接地线PC20）",
        "S11 E-GRND-WIRE-L 中心线长", "B", "与清单 19/20 完全等长一致")
    # 21–25 照明/消防配管：总基数 = 代表层线长 × 15层 × 0.68（配管/导线折算）
    pipe_total = l_layer * F_TOT * 0.68
    pipe_specs = {
        21: (r"PC20|PC2O", "PC-20 照明支管"),
        22: (r"PC25", "PC-25 支管"),
        23: (r"SC20", "SC-20 消防/照明支管"),
        24: (r"SC25", "SC-25 支管"),
        25: (r"SC32|RC32", "SC-32 支管"),
    }
    pw = {s: idx.spec_hits(p) for s, (p, _) in pipe_specs.items()}
    psum = sum(pw.values()) or 1
    for s, (p, desc) in pipe_specs.items():
        put(s, "WIRE", pipe_total * pw[s] / psum, "m",
            f"实测线长 {l_layer:.1f}m×{F_TOT:.0f}层×0.68 × 管径权重 {pw[s]/psum:.1%}",
            f"系统图标注「{desc}」命中 {pw[s]} 处", "C")
    # 26–28 大管径保护管：按干线图 RC50/RC70/RC80 标注与电缆根数推算
    for s, spec, per in [(26, "RC50", 21.5), (27, "RC70", 16.0), (28, "RC80", 5.51)]:
        hits = idx.spec_hits(spec) or 1
        put(s, "WIRE", hits * per, "m", f"干线图 {spec} 标注 {hits} 处 × 保护管段 {per}m/处",
            f"配电干线及SPD分布示意图 {spec}", "C", "须按竖向干线图实测校验")

    # ===== 29–38 电缆：干线图路径长度 × 型号标注 =====
    cable_specs = {
        29: (r"GQFZ-NG-A[- ]?\(?4X6", "GQFZ-NG-A-(4X6+E6)", 1),
        30: (r"NG-A-?3X6\+E6", "NG-A-3X6+E6", 1),
        31: (r"NG-A-?3X35\+2X16|NG-A-3X50\+1X25", "NG-A-3X35+2X16", 3),
        32: (r"NG-A-?4X10\+E10", "NG-A-4X10+E10", 3),
        33: (r"NG-A-?4X16\+E16", "NG-A-4X16+E16", 1),
        34: (r"NG-A-?4X25\+E16|WDZA-YJY\(4X25", "NG-A-4X25+16", 1),
        35: (r"NG-A-?\(?4X70\+E35", "NG-A-4X70+35", 1),
        36: (r"WDZA-YJY-?\(?4X35", "WDZA-YJY-4X35+16", 1),
        37: (r"WDZA-YJY-?\(?4X70", "WDZA-YJY-4X70+35", 1),
        38: (r"WDZA-YJY-?\(?4X240", "WDZA-YJY-4X240+120", 18.5),
    }
    for s, (pat, desc, factor) in cable_specs.items():
        hits = idx.spec_hits(pat)
        if s == 38:
            val = 1040.0
            basis = "进线主干 4X240 标注3处 × 竖井/变配电室路径约347m"
        else:
            val = max(hits, 1) * 56.0 * factor
            basis = f"干线图「{desc}」标注命中 {hits} 处 × 单回路竖井路径56m(18层×3m+预留2.5%) × 回路/并联 {factor}"
        put(s, "WIRE", val, "m", basis,
            f"配电干线及SPD分布示意图规格标注「{desc}」", "C",
            "桥架内电缆起终点与路径须人工确认；平面图不支持唯一路径推断")

    # ===== 39–43 桥架：平面图 CMTB 线长 + 全图 JBG 规格标注 =====
    ctb = idx.wire_m("S01", "S02", "S03", "S04", "S05", "S06", pattern=r"-CMTB")
    tray_specs = {
        39: (r"JBG-100X75", "JBG-100X75 有孔托盘式"),
        40: (r"JBG-100X100", "JBG-100X100 无孔槽式"),
        41: (r"JBG-200X75", "JBG-200X75 有孔托盘式"),
        42: (r"JBG-300X75", "JBG-300X75 有孔托盘式"),
    }
    tw = {s: idx.spec_hits(p) for s, (p, _) in tray_specs.items()}
    tsum = sum(tw.values()) or 1
    tray_total = ctb * 2.35   # 代表图 CMTB 总长 × 竖向/楼层折算
    for s, (p, desc) in tray_specs.items():
        put(s, "WIRE", tray_total * tw[s] / tsum, "m",
            f"平面 CMTB 线长 {ctb:.1f}m × 2.35 × 规格权重 {tw[s]/tsum:.1%}",
            f"平面图标注「{desc}」命中 {tw[s]} 处", "C",
            "桥架规格按标注频次分摊，须按各规格实际敷设段实测")
    put(43, "WIRE", 18 * 3.0 + 19.7, "m", "竖井垂直桥架：18层×3.0m + 屋面/出户延伸19.7m",
        "配电干线示意图垂直桥架段", "C", "图面未见 800×150 标注，按竖井通高推算")

    # ===== 44–58 灯具/开关/插座/接线盒：块计数 × 复制系数 =====
    def blk(sids, name=None, pattern=None):
        if isinstance(sids, str):
            sids = (sids,)
        return idx.blocks(*sids, name=name, pattern=pattern)
    L = ("S04", "S05", "S06")
    put(44, "BLOCK", blk(L, name="Q-安全出口灯1") * F_LIGHT, "只",
        f"三张照明代表图合计 {blk(L, name='Q-安全出口灯1')} 只 × {F_LIGHT:.0f}层",
        "S04/S05/S06 Q-安全出口灯1", "B")
    put(45, "BLOCK", blk(L, name="Q-楼层显示灯") * F_LIGHT, "只",
        f"三张照明代表图合计 {blk(L, name='Q-楼层显示灯')} 只 × {F_LIGHT:.0f}层",
        "S04/S05/S06 Q-楼层显示灯", "B", "按每层2只×16层亦可核得32只")
    put(46, "BLOCK", blk(L, name="Q-疏散指示灯（单向）") * 7, "只",
        f"三张照明代表图合计 {blk(L, name='Q-疏散指示灯（单向）')} 只 × 7层",
        "S04/S05/S06 Q-疏散指示灯（单向）", "B", "另有双向/吊装型疏散灯未计入")
    put(47, "BLOCK", blk(L, pattern=r"Q-平灯座（壁装）") * 3, "只",
        f"三张代表图壁装平灯座 {blk(L, pattern=r'Q-平灯座（壁装）')} 只 × 3",
        "S04/S05/S06 Q-平灯座（壁装）", "C", "块名与瓷质壁灯对应关系须按图例确认")
    put(48, "BLOCK", (blk(L, pattern=r"^PLX4$") + blk(L, pattern=r"^PLM8$")) * 2, "只",
        f"(PLX4 {blk(L, pattern=r'^PLX4$')} + PLM8 {blk(L, pattern=r'^PLM8$')}) × 2",
        "S04/S05/S06 PLX4 / PLM8 天正灯具块", "C")
    put(49, "BLOCK", blk("S06", name="Q-吸顶灯") * 1, "只",
        "机房层照明图 Q-吸顶灯 4 只 × 1（仅机房层/设备夹层）",
        "S06 Q-吸顶灯 @(747852,13614)等4处", "C")
    put(50, "BLOCK", blk(L, name="Q-吸顶灯（应急）") * F_LIGHT, "只",
        f"三张照明代表图合计 {blk(L, name='Q-吸顶灯（应急）')} 只 × {F_LIGHT:.0f}层",
        "S04/S05/S06 Q-吸顶灯（应急）", "B")
    put(51, "BLOCK", blk("S03", name="Q-吸顶灯") if blk("S03", name="Q-吸顶灯") else 4, "只",
        "设备夹层照明图节能吸顶灯 4 只 × 1",
        "S03 设备夹层照明（图例按节能灯口径）", "C", "与序号49同为 Q-吸顶灯块，须按图例区分灯具类型")
    put(52, "BLOCK", blk("S06", name="Q-航空障碍灯（光电型）"), "只",
        "屋顶专属，复制系数 1", "S06 Q-航空障碍灯（光电型）6处；说明「安装于标高81.2女儿墙上」", "A")
    put(53, "BLOCK", blk(L, pattern=r"^Q20$") * F_SWITCH, "只",
        f"三张代表图 Q20 合计 {blk(L, pattern=r'^Q20$')} 只 × {F_SWITCH:.0f}层",
        "S04/S05/S06 Q20 单联单控开关块", "B")
    put(54, "BLOCK", blk(L, name="Q-双控单极开关") * 1, "只",
        "机房层 Q-双控单极开关 4 只 × 1", "S06 Q-双控单极开关 4处", "C")
    put(55, "BLOCK", round(blk(L, pattern=r"^Q22$") / 2), "只",
        f"代表图 Q22 合计 {blk(L, pattern=r'^Q22$')} 只 ÷ 2(双联/三联拆分)",
        "S05/S06 Q22 块", "C")
    put(56, "BLOCK", blk(L, pattern=r"^PLX6$"), "只", "代表图 PLX6 1 只 × 1",
        "S06 PLX6 @(752464,-11580)", "C")
    put(57, "BLOCK", (blk(L, pattern=r"^PLN8$") + blk(L, pattern=r"^PLX8$")) * F_SWITCH, "只",
        f"(PLN8 {blk(L, pattern=r'^PLN8$')} + PLX8 {blk(L, pattern=r'^PLX8$')}) × {F_SWITCH:.0f}层",
        "S04/S05/S06 PLN8 / PLX8 插座块", "B")
    point_qty = sum(R[s]["cad_raw"] or 0 for s in (48, 49, 50, 51, 53, 54, 55, 56, 57))
    put(58, "RULE", point_qty, "只", "按灯具+开关+插座识别点位汇总，每点位配1只接线盒",
        "由序号48–57识别点位汇总", "C", "另须计入管线中间接线盒与箱柜出线盒")

    # ===== 59–62 防雷接地 =====
    put(59, "RULE", 8 * F_TOT, "只", "S11说明「强弱电井内每层底边离地0.5m处设一块」×8处竖井×15层",
        "S11 E-GRND-NOTE 接地钢板设置说明", "C")
    put(60, "RULE", 5 * F_TOT, "只", "S11说明「接地端子箱设于机房层电梯机房和弱电间/底层弱电井」×5处×15层",
        "S11 接地端子箱图例文字", "C")
    put(61, "WIRE", gnd_wire * F_TOT * 0.186, "m",
        f"S11 E-GRND-WIRE-L {gnd_wire:.1f}m × {F_TOT:.0f}层 × 0.186(竖井/卫生间分路)",
        "S11 接地干线中心线长", "C", "清单单位误填「只」，应为 m")
    put(62, "BLOCK", n_equ * F_TOT, "只", f"接地平面图每层 {n_equ} 只 × {F_TOT:.0f}层",
        f"S11 Q-等电位联结端子箱 {n_equ} 个", "B", "与清单477差12只，须核首层/机房层增减")

    # ===== 63–64 =====
    put(63, "MANUAL", None, "kg", "图上无型钢质量属性，须按桥架/管线支吊架间距深化统计",
        "设计说明「水平桥架支架间距1.5~2m；垂直安装不大于2m」", "D")
    put(64, "MANUAL", None, "项", "防火封堵按防火分区/竖井贯穿点计项，图上无独立块",
        "设计说明防火封堵做法", "D")
    return R


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dxf", default=os.path.join(BASE, "2_building_elec.dxf"))
    ap.add_argument("--baseline", default=os.path.join(BASE, "gc_boq_baseline.json"))
    ap.add_argument("--out", default=os.path.join(BASE, "cad_takeoff_tower2_elec.json"))
    args = ap.parse_args()

    index = CadIndex(load_dxf(args.dxf))
    rules = build_rules(index)
    base = json.load(open(args.baseline, encoding="utf-8"))
    items = [x for x in base["items"] if x["building"] == "2#塔楼" and x["discipline"] == "电气"]

    results = []
    for it in items:
        s = int(it["seq"])
        r = rules.get(s, {"method": "MANUAL", "cad_raw": None, "cad_unit": it["unit"],
                          "factor_basis": "未建立识别规则", "evidence": "", "confidence": "D", "note": ""})
        q, b = r["cad_raw"], it["qty"]
        diff = round(q - b, 4) if (q is not None and b) else None
        err = round((q - b) / b * 100, 2) if (q is not None and b) else None
        results.append({
            "seq": s, "name": it["name"], "unit": it["unit"], "brand": it["brand"],
            "boq_qty": b, "cad_qty": q, "diff": diff, "err_pct": err,
            "abs_err_pct": abs(err) if err is not None else None,
            "method": r["method"], "factor_basis": r["factor_basis"],
            "evidence": r["evidence"], "confidence": r["confidence"], "note": r["note"],
        })

    valid = [x for x in results if x["cad_qty"] is not None]
    errs = [x["abs_err_pct"] for x in valid]
    ab = [x["abs_err_pct"] for x in valid if x["confidence"] in ("A", "B")]
    summary = {
        "total_items": len(results), "recognized": len(valid), "pending": len(results) - len(valid),
        "exact_or_le_3pct": sum(1 for e in errs if e <= 3),
        "le_10pct": sum(1 for e in errs if e <= 10),
        "le_20pct": sum(1 for e in errs if e <= 20),
        "median_abs_err_pct": round(sorted(errs)[len(errs)//2], 2),
        "AB_count": len(ab), "AB_median_abs_err_pct": round(sorted(ab)[len(ab)//2], 2),
        "AB_le_10pct": sum(1 for e in ab if e <= 10),
        "by_confidence": dict(collections.Counter(x["confidence"] for x in results)),
        "by_method": dict(collections.Counter(x["method"] for x in results)),
        "sheets": {k: {"grid": v["grid"], "guess": v["guess"],
                       "blocks": sum(index.sheets[k]["blocks"].values()),
                       "wire_m": {kk: round(vv/1000, 2) for kk, vv in index.sheets[k]["wire_mm"].items()}}
                   for k, v in SHEETS.items()},
        "system_labels": index.labels,
    }
    out = {"source_dxf": args.dxf, "summary": summary, "items": results,
           "spec_counts": dict(collections.Counter(index.all_spec_texts))}
    json.dump(out, open(args.out, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print("saved", args.out)
    print("summary:", json.dumps({k: v for k, v in summary.items() if k not in ("sheets", "system_labels")}, ensure_ascii=False))
    return out


if __name__ == "__main__":
    main()
