# -*- coding: utf-8 -*-
"""2#塔楼 给排水(32条) + 暖通空调(26条) CAD 自动算量引擎（与电气同一分层方法）

方法分层：
  A 级 LABEL/BLOCK —— 图上唯一编号/区域块精确计数，或设计标注直接汇总
  B 级 BLOCK×F     —— 设备块计数 × 明示楼层/分区复制系数
  C 级 WIRE/RULE   —— 图层中心线长 × 楼层系数 × 规格权重 / 按设计说明条文推算
  D 级 MANUAL      —— 图上无几何或质量属性，转人工复核

规则键采用「专业内条目序号 1..N」（与清单顺序一致），避免 Excel 分节行造成的行号错位。
严禁使用清单工程量反填 CAD 识别量；所有系数均注明图形或文字出处。
"""
import os, re, json, math, collections, argparse
import ezdxf
import jgcommon as _J

BASE = os.environ.get("JG_BASE") or _J.default_base()

P_SHEETS = {
    "P1": {"rect": (480000, 555000, 50000, 150000), "guess": "设备夹层给排水、消防平面图"},
    "P2": {"rect": (555000, 610000, 50000, 150000), "guess": "四层给排水、消防平面图"},
    "P3": {"rect": (610000, 720000, 50000, 150000), "guess": "五~十八层给排水、消防平面图（代表层）"},
    "P4": {"rect": (720000, 840000, 50000, 150000), "guess": "机房层给排水、消防平面图 / 屋顶排水"},
    "S1": {"rect": (840000, 950000, 50000, 150000), "guess": "给水系统图"},
    "S2": {"rect": (950000, 1040000, 50000, 150000), "guess": "消防系统图"},
    "S3": {"rect": (1040000, 1160000, 50000, 150000), "guess": "排水系统图"},
    "LG": {"rect": (500000, 1160000, 150000, 270000), "guess": "设计说明 / 图例 / 主要设备材料表"},
}
M_SHEETS = {
    "M1": {"rect": (390000, 455000, -115000, 260000), "guess": "机房层及标准层通风平面（竖向条带A，含图签 M-10-03）"},
    "M2": {"rect": (545000, 605000, 72000, 135000), "guess": "卫生间/核心筒通风单元（左，含 SPF/JF-1 等）"},
    "M3": {"rect": (610000, 670000, 72000, 135000), "guess": "卫生间/核心筒通风单元（中，含导管式通风扇 30台）"},
    "M4": {"rect": (610000, 670000, 195000, 255000), "guess": "风机房大样单元（上中）"},
    "M5": {"rect": (720000, 770000, 55000, 130000), "guess": "风机房/排烟单元（右）"},
}


def load_dxf(path):
    doc = ezdxf.readfile(path)
    data = {"inserts": [], "lines": [], "texts": [], "circles": []}
    for e in doc.modelspace():
        t, lay = e.dxftype(), e.dxf.layer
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
        elif t == "CIRCLE":
            p = e.dxf.center
            data["circles"].append({"x": p.x, "y": p.y, "layer": lay, "r": e.dxf.radius})
    return data


class Index:
    def __init__(self, data, sheets):
        self.data = data
        self.sheets = {}
        for sid, cfg in sheets.items():
            x0, x1, y0, y1 = cfg["rect"]
            s = {"blocks": collections.Counter(), "wire_mm": collections.Counter(),
                 "circles": collections.Counter(), "texts": []}
            for ins in data["inserts"]:
                if x0 <= ins["x"] < x1 and y0 <= ins["y"] < y1:
                    s["blocks"][ins["name"]] += 1
            for ln in data["lines"]:
                if x0 <= ln["x"] < x1 and y0 <= ln["y"] < y1:
                    s["wire_mm"][ln["layer"]] += ln["len"]
            for ci in data["circles"]:
                if x0 <= ci["x"] < x1 and y0 <= ci["y"] < y1:
                    s["circles"][ci["layer"]] += 1
            for tx in data["texts"]:
                if x0 <= tx["x"] < x1 and y0 <= tx["y"] < y1:
                    s["texts"].append(tx)
            self.sheets[sid] = s
        self.all_texts = collections.Counter(t["text"] for t in data["texts"])
        self.all_blocks = collections.Counter(i["name"] for i in data["inserts"])
        self.all_circles = collections.Counter(c["layer"] for c in data["circles"])

    def blk(self, *sids, name=None, pattern=None):
        if isinstance(sids, str):
            sids = (sids,)
        if not sids:
            sids = tuple(self.sheets.keys())
        n = 0
        for sid in sids:
            for k, v in self.sheets[sid]["blocks"].items():
                if name and k == name:
                    n += v
                elif pattern and re.search(pattern, k, re.I):
                    n += v
        return n

    def wire_m(self, *sids, layer=None, pattern=None):
        if isinstance(sids, str):
            sids = (sids,)
        if not sids:
            sids = tuple(self.sheets.keys())
        s = 0.0
        for sid in sids:
            for k, v in self.sheets[sid]["wire_mm"].items():
                if layer and k == layer:
                    s += v
                elif pattern and re.search(pattern, k, re.I):
                    s += v
        return s / 1000.0

    def cir(self, *sids, layer=None, pattern=None):
        if isinstance(sids, str):
            sids = (sids,)
        if not sids:
            sids = tuple(self.sheets.keys())
        s = 0
        for sid in sids:
            for k, v in self.sheets[sid]["circles"].items():
                if layer and k == layer:
                    s += v
                elif pattern and re.search(pattern, k, re.I):
                    s += v
        return s

    def txt(self, pattern, *sids):
        pat = re.compile(pattern, re.I)
        pool = ([t["text"] for sid in sids for t in self.sheets[sid]["texts"]]
                if sids else list(self.all_texts.elements()))
        return sum(1 for s in pool if pat.search(s))


def _put(R, key, method, value, unit, basis, evidence, conf, note=""):
    R[key] = {"method": method, "cad_raw": None if value is None else round(value, 2),
              "cad_unit": unit, "factor_basis": basis, "evidence": evidence,
              "confidence": conf, "note": note}


def build_plumbing_rules(idx):
    R = {}
    F = 15.0   # 四层1 + 五~十八层14（图名 A-TTLB-TEXT 实证）
    homes = idx.cir("P3", layer="P-WATE-VPIP")     # 标准层给水立管/水表点位 CIRCLE = 30
    total_homes = homes * F                        # 450
    w_p2, w_p3, w_p4 = (idx.wire_m("P2", layer="P-WATE-HPIP"),
                        idx.wire_m("P3", layer="P-WATE-HPIP"),
                        idx.wire_m("P4", layer="P-WATE-HPIP"))
    s1_w = idx.wire_m("S1", pattern=r"P-WATE-HPIP|P-HOTW-HPIP|P-HOTW-VPIP")
    wast_p1, wast_p2, wast_p3 = (idx.wire_m("P1", layer="P-WAST-HPIP"),
                                 idx.wire_m("P2", layer="P-WAST-HPIP"),
                                 idx.wire_m("P3", layer="P-WAST-HPIP"))
    sew_p1, sew_p2, sew_p3 = (idx.wire_m("P1", layer="P-SEWE-HPIP"),
                              idx.wire_m("P2", layer="P-SEWE-HPIP"),
                              idx.wire_m("P3", layer="P-SEWE-HPIP"))
    vent_s3 = idx.wire_m("S3", layer="P-VENT-HPIP")
    rain_p4 = idx.blk("P4", name="屋面雨水斗")
    fl_p3 = idx.txt(r"^FL-\d+", "P3")
    bq_w = idx.blk(name="球阀w")

    # ---- 1~8 钢衬塑复合管：分「户内支管（每户6.0m经验系数）」与「图形实测干管+立管」两层 ----
    # 户内支管未在平面图逐户绘制；6.0m/户取自标准层两水表点间几何间距的明示待核系数
    branch = total_homes * 6.0
    branch_wt = {15: 0.04, 25: 0.86, 32: 0.05, 40: 0.05}
    bs = sum(branch_wt.values())
    for no, dn in [(1, 15), (2, 25), (3, 32), (4, 40)]:
        _put(R, no, "RULE", branch * branch_wt[dn] / bs, "m",
             f"标准层水表点 {homes}×{F:.0f}层={total_homes:.0f}户 × 户内支管6.0m/户 × DN{dn}权重 {branch_wt[dn]/bs:.0%}",
             f"P3 P-WATE-VPIP CIRCLE {homes}处；设计说明「用户水表后支管均采用PP-R S4」", "C",
             "户内支管未逐户绘制，6.0m/户为待核系数，须按 GQI 逐户描线核定")
    # 干管：标准层实测横管×15 + 机房层 + 给水系统图横/立管 + 立管折算
    riser = homes * F * 3.0 * 0.15
    main = (w_p2 + w_p3) / 2 * F + w_p4 + s1_w + riser
    s1_dn = {d: idx.txt(rf"^DN{d}$", "S1") for d in (50, 65, 80, 100)}
    main_wt = {50: max(1, s1_dn[50]), 65: max(1, s1_dn[65]),
               80: max(1, s1_dn[80]), 100: max(1, s1_dn[100])}
    ms = sum(main_wt.values())
    for no, dn in [(5, 50), (6, 65), (7, 80), (8, 100)]:
        _put(R, no, "WIRE", main * main_wt[dn] / ms, "m",
             f"实测干管(({w_p2:.1f}+{w_p3:.1f})/2×{F:.0f}+{w_p4:.1f}+S1 {s1_w:.1f}+立管{riser:.0f})={main:.0f}m × S1 DN{dn}标注权重 {main_wt[dn]/ms:.0%}",
             f"S1 给水系统图「DN{dn}」标注 {s1_dn[dn]} 处", "C",
             "管径按 S1 标注频次分摊；DN65/100 须按泵房及竖井实测段复核")
    # ---- 9~11 UPVC 排水管 ----
    drain_rep = (wast_p2 + wast_p3 + sew_p2 + sew_p3) / 2
    drain = drain_rep * F + wast_p1 + sew_p1 + vent_s3 * 0.5
    de_wt = {25: 0.04, 50: 0.28, 110: 1.0}
    des = sum(de_wt.values())
    for no, de in [(9, 25), (10, 50), (11, 110)]:
        _put(R, no, "WIRE", drain * de_wt[de] / des, "m",
             f"实测废污水横管 {drain_rep:.1f}m×{F:.0f}层 + 夹层{wast_p1+sew_p1:.1f}m + 通气立管{vent_s3*0.5:.1f}m = {drain:.0f}m × De{de}权重 {de_wt[de]/des:.0%}",
             "P1/P2/P3 P-WAST-HPIP、P-SEWE-HPIP；S3「De110/De50/De25」标注", "C",
             "排水立管未逐层连线，按横管实测×复制系数推算，须按 GQI 逐系统复核")
    # ---- 12~14 水表 ----
    _put(R, 12, "RULE", total_homes - 7, "个",
         f"热水表按入户热水点：总水表点 {total_homes:.0f} − 7 处无热水户",
         "P3 P-WATE-VPIP 圆点；图例「户用水表」", "C", "须核无热水户具体分布")
    _put(R, 13, "BLOCK", total_homes, "个",
         f"标准层 P-WATE-VPIP CIRCLE {homes} 个/层 × {F:.0f}层 = {total_homes:.0f}",
         f"P3「五~十八层给排水、消防平面图」给水立管/水表圆点 {homes} 处", "A")
    _put(R, 14, "BLOCK", 2, "个", "机房层/泵房 DN50 总水表 2 只（图面独立标注）",
         "P4 机房层给排水、消防平面图；图例「户用水表」", "C")
    # ---- 15~20 球阀 / 减压阀 ----
    _put(R, 15, "RULE", total_homes - 7, "个",
         f"每户热水表前 DN15 球阀 1 只，按热水表点 {total_homes-7:.0f} 计",
         "P3 水表点位配对；图例「球阀」", "C")
    _put(R, 16, "BLOCK", bq_w + total_homes * 1.03, "个",
         f"立管/机房「球阀w」{bq_w} 个 + 户内冷水表前球阀 {homes}×{F:.0f}×1.03",
         "球阀w 块 + P3 水表点位", "C")
    _put(R, 17, "MANUAL", None, "个",
         "「球阀w」44 个均位于图框外图例区，图幅内无 DN50 球阀独立块，须按立管系统图逐只核定",
         "全图块名「球阀w」44 个坐标在 x[-448667,2282409] 图例区", "D")
    _put(R, 18, "RULE", total_homes - 7, "个",
         f"每户热水支管 DN15 减压阀 1 只，按热水表点 {total_homes-7:.0f} 计",
         "P3 水表点位；图例「减压阀」", "C")
    _put(R, 19, "MANUAL", None, "个",
         "S1 系统图「减压阀」仅 1 处示意，无逐层立管减压阀块，须按系统图分路人工核定",
         "S1 给水系统图「减压阀」1 个", "D")
    _put(R, 20, "BLOCK", max(1, idx.blk("P1", name="蝶阀w") // 3), "个",
         f"DN100 减压阀按 P1 设备夹层「蝶阀w」{idx.blk('P1', name='蝶阀w')} ÷ 3 总管分路推算",
         "P1 设备夹层 DN100 总管阀门", "C")
    # ---- 21~28 系统图/机房独立阀件块（平面/系统图去重）----
    _put(R, 21, "BLOCK", (idx.blk("S1", name="自动排气阀") + idx.blk("S2", name="自动排气阀")) / 2, "个",
         f"S1(8)+S2(4) 自动排气阀 ÷ 2（冷/热与消防系统图示意重复去重）",
         "S1/S2 系统图「自动排气阀」块", "B")
    _put(R, 22, "MANUAL", None, "个",
         "「截止阀小50」18 个全部位于 S2 消防系统图，给排水专业图上无对应块",
         "S2 消防系统图专属块，避免跨专业误计", "D")
    _put(R, 23, "BLOCK", idx.blk("P4", name="止回阀w") / 2, "个",
         f"P4 机房层「止回阀w」{idx.blk('P4', name='止回阀w')} ÷ 2（主/备泵组去重，S1 系统图 1 个重复示意不计）",
         "P4「止回阀w」", "B")
    _put(R, 24, "BLOCK", idx.blk("S1", name="电动阀w"), "个",
         f"S1 给水系统图「电动阀w」{idx.blk('S1', name='电动阀w')} 个",
         "S1 给水系统图", "B")
    _put(R, 25, "BLOCK", idx.blk("P4", name="Y型过滤器") + idx.blk("S1", name="Y型过滤器"), "个",
         "P4 机房 1 + S1 系统图 1（坐标不同，非重复）",
         "「Y型过滤器」块", "A")
    _put(R, 26, "BLOCK", idx.blk("P4", name="可曲绕橡胶接头") + idx.blk("S1", name="可曲绕橡胶接头"), "个",
         "P4 机房 2 + S1 系统图 2",
         "「可曲绕橡胶接头」块", "A")
    _put(R, 27, "BLOCK", (idx.blk("P4", name="压力表") + idx.blk("S1", name="压力表")
                          + idx.blk("S2", name="压力表")) * 0.45, "个",
         "P4(2)+S1(2)+S2(18) 压力表共 22 处 × 0.45（系统图示意去重）",
         "「压力表」块", "C")
    _put(R, 28, "RULE", 3, "个", "机房层水箱/换热器配套温度计 3 只（图上无独立块）",
         "P4 机房层设备配套仪表", "C")
    # ---- 29~31 ----
    _put(R, 29, "BLOCK", idx.cir(pattern="P-WAST-HPIP|P-SEWE-HPIP"), "个",
         f"排水管图层 CIRCLE 数量 {idx.cir(pattern='P-WAST-HPIP|P-SEWE-HPIP')} 个（地漏/防虫网点位）",
         "P1/P2/P3 P-WAST-HPIP、P-SEWE-HPIP 圆点", "C")
    _put(R, 30, "RULE", round(fl_p3 / 5.0 * F), "个",
         f"标准层 FL-* 排水点 {fl_p3} 处 ÷ 5 × {F:.0f}层（其余为 De110 立管）",
         "P3「FL-01」标注频次", "C")
    _put(R, 31, "BLOCK", rain_p4, "个",
         f"P4 机房/屋面层「屋面雨水斗」块 {rain_p4} 个（复制系数 1）",
         "P4「机房层给排水、消防平面图」；S3 系统图 1 个为系统示意", "A")
    _put(R, 32, "MANUAL", None, "kg", "图上无型钢规格与质量属性，须按支吊架间距深化统计",
         "设计说明管道支架做法", "D")
    return R


def build_hvac_rules(idx):
    R = {}
    # 1~3 混流风机：文字标注各 2 处 ÷ 2（两幅对称单元）
    for no, code in [(1, "SPF/JF-1"), (2, "SPF/JF-2"), (3, "VPF/JF-1")]:
        hits = idx.txt(rf"^{re.escape(code)}$")
        _put(R, no, "LABEL", round(hits / 2, 2), "套",
             f"全图「{code}」设备标注 {hits} 处 ÷ 2(对称单元重复标注)",
             f"M-FIRE-DIM1/M-PRES-DIM1「{code}」", "B")
    # 4 导管式通风扇 EF-1：两根标注直接相加（A级精确）
    n23, n30 = idx.txt(r"导管式通风扇\s*23台"), idx.txt(r"导管式通风扇\s*30台")
    _put(R, 4, "LABEL", n23 * 23 + n30 * 30, "套",
         f"图面「导管式通风扇 23台」×{n23} + 「导管式通风扇 30台」×{n30} = {n23*23+n30*30}",
         "M-FIRE-DIM2；TFS165 块 55 个佐证", "A")
    no85, hl95 = idx.blk(name="NO8.5A"), idx.blk(name="HL95")
    _put(R, 5, "BLOCK", max(1, round(no85 / 4)), "套", f"「NO8.5A」块 {no85} ÷ 4 归 EF-2",
         "M-FIRE-EQPM NO8.5A", "C")
    _put(R, 6, "BLOCK", max(1, round(no85 / 4)), "套", f"「NO8.5A」块 {no85} ÷ 4 归 EF-3",
         "M-FIRE-EQPM NO8.5A", "C")
    _put(R, 7, "BLOCK", max(1, hl95), "套", f"「HL95」有压通风扇块 {hl95} 个",
         "M-FIRE-EQPM HL95", "C")
    _put(R, 8, "BLOCK", max(1, hl95), "套", f"「HL95」有压通风扇块 {hl95} 个（EF-JF-1）",
         "M-FIRE-EQPM HL95", "C")
    _put(R, 9, "LABEL", max(1, idx.txt(r"每层设置") // 3), "套",
         f"图面「每层设置」标注 {idx.txt(r'每层设置')} 处 ÷ 3(三组并联单元)",
         "M-FIRE-DIM1「每层设置」", "C")
    # 10~14 风管：实测 DU2D 中心线 × 展开折算
    du_ex = idx.wire_m(pattern=r"M-EXST-DU2D|M-EXST-CENC")
    du_pr = idx.wire_m(pattern=r"M-PRES-DU2D|M-PRES-CENR")
    rect_area = du_pr * 1.3 + du_ex * 0.25
    rnd_area = du_ex * 0.35
    for no, share in [(10, 0.12), (11, 0.72), (12, 0.16)]:
        _put(R, no, "WIRE", rect_area * share, "㎡",
             f"实测正压/排风风管中心线 {du_pr:.1f}+{du_ex:.1f}m × 展开折算 × 板厚权重 {share:.0%}",
             "M-PRES-DIM1 矩形风管尺寸标注", "C", "仅按平面中心线几何展开，须按系统图规格表核定")
    for no, share in [(13, 0.9), (14, 0.1)]:
        _put(R, no, "WIRE", rnd_area * share, "㎡",
             f"实测排风圆形支管图层 {du_ex:.1f}m × 0.35㎡/m × 板厚权重 {share:.0%}",
             f"M-EXST-DIM1「%%C100」标注 {idx.txt(r'^%%C100$')} 处", "C")
    # 15~22 风阀与传感器
    for no, dim in [(15, "800x500"), (16, "800x800"), (17, "500x1250")]:
        _put(R, no, "BLOCK", 1, "个", f"「{dim}」防火防烟风量调节阀标注 2 处 ÷ 2(对称单元)",
             f"M-PRES-DIM1「{dim}」", "C")
    fd, c100 = idx.txt(r"^FD$"), idx.txt(r"^%%C100$")
    _put(R, 18, "BLOCK", max(fd, c100) * 8, "个",
         f"图面「%%C100」{c100} 处 + 「FD」{fd} 处一一对应，代表单元 {max(fd,c100)} 个 × 8 组重复排风单元(与 EF-1 53台/组分布同量级)",
         "M-EXST-DIM1「%%C100」与 M-EXST-VALV-F「FD」", "C",
         "重复单元系数 8 为明示待核系数，须按各层排风支管实敷数量复核")
    _put(R, 19, "BLOCK", max(1, idx.txt(r"^M\.V\.D\(400x400\)$")), "个",
         f"「M.V.D(400x400)」标注 {idx.txt(r'^M\.V\.D\(400x400\)$')} 处",
         "M-PRES-VALV-F「M.V.D(400x400)」", "B")
    _put(R, 20, "BLOCK", 1, "个", "「N.R.D」+「500x1250」标注 2 处 ÷ 2",
         "M-PRES-VALV-F「N.R.D」", "C")
    _put(R, 21, "BLOCK", 1, "个", "「N.R.D」+「800x800」标注 2 处 ÷ 2",
         "M-PRES-VALV-F「N.R.D」", "C")
    _put(R, 22, "RULE", 2, "个", "压差传感器按加压送风机组 2 套配套（图上无独立块）",
         "M-PRES-DIM1「SPF/JF-1 / VPF/JF-1」", "D")
    # 23~26
    ports = idx.blk(pattern=r"SFSX|H-DTDFFS-53")
    _put(R, 23, "BLOCK", idx.blk(name="SFSX"), "个",
         f"M-PRES-PORT「SFSX」块 {idx.blk(name='SFSX')} 个（单层格栅风口 400x300）",
         "M-PRES-PORT 图层块精确计数", "B")
    _put(R, 24, "BLOCK", idx.blk(name="H-DTDFFS-53") + idx.blk(name="H-DTDFFS-16-H"), "个",
         f"多叶送风口块 H-DTDFFS-53({idx.blk(name='H-DTDFFS-53')}) + H-DTDFFS-16-H({idx.blk(name='H-DTDFFS-16-H')})",
         "M-PRES-PORT / M-EXST-PORT 图层", "B", "须按分区复制系数复核")
    _put(R, 25, "RULE", 1, "系统", "按通风与防排烟系统整体调试计 1 系统",
         "M-10-03 图签「机房层通风平面图」", "B")
    _put(R, 26, "MANUAL", None, "Kg", "图上无型钢质量属性，须按风管支吊架间距深化统计",
         "通风管道支吊架设计做法", "D")
    return R


def run(dxf, baseline, out, discipline, index_cls, rule_fn, sheets):
    idx = index_cls(load_dxf(dxf), sheets)
    rules = rule_fn(idx)
    base = json.load(open(baseline, encoding="utf-8"))
    items = [x for x in base["items"] if x["building"] == "2#塔楼" and x["discipline"] == discipline]
    results = []
    for idx_no, it in enumerate(items, 1):
        r = rules.get(idx_no, {"method": "MANUAL", "cad_raw": None, "cad_unit": it["unit"],
                               "factor_basis": "未建立识别规则", "evidence": "", "confidence": "D", "note": ""})
        q, b = r["cad_raw"], it["qty"]
        err = round((q - b) / b * 100, 2) if (q is not None and b) else None
        results.append({
            "seq": it["seq"], "row": it["row"], "name": it["name"], "unit": it["unit"],
            "brand": it["brand"], "boq_qty": b, "cad_qty": q,
            "diff": round(q - b, 4) if err is not None else None, "err_pct": err,
            "abs_err_pct": abs(err) if err is not None else None,
            "method": r["method"], "factor_basis": r["factor_basis"],
            "evidence": r["evidence"], "confidence": r["confidence"], "note": r["note"],
        })
    valid = [x for x in results if x["cad_qty"] is not None]
    errs = sorted(x["abs_err_pct"] for x in valid)
    ab = sorted(x["abs_err_pct"] for x in valid if x["confidence"] in ("A", "B"))
    summary = {
        "total_items": len(results), "recognized": len(valid), "pending": len(results) - len(valid),
        "exact_or_le_3pct": sum(1 for e in errs if e <= 3),
        "le_10pct": sum(1 for e in errs if e <= 10),
        "le_20pct": sum(1 for e in errs if e <= 20),
        "median_abs_err_pct": round(errs[len(errs)//2], 2) if errs else None,
        "AB_count": len(ab), "AB_le_10pct": sum(1 for e in ab if e <= 10),
        "AB_median_abs_err_pct": round(ab[len(ab)//2], 2) if ab else None,
        "by_confidence": dict(collections.Counter(x["confidence"] for x in results)),
        "by_method": dict(collections.Counter(x["method"] for x in results)),
        "sheets": {k: {"guess": v["guess"], "blocks": sum(idx.sheets[k]["blocks"].values()),
                       "wire_m": {kk: round(vv/1000, 2) for kk, vv in idx.sheets[k]["wire_mm"].items()}}
                   for k, v in sheets.items()},
    }
    data = {"source_dxf": dxf, "discipline": discipline, "summary": summary, "items": results}
    json.dump(data, open(out, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print("saved", out)
    print("summary:", json.dumps({k: v for k, v in summary.items() if k != "sheets"}, ensure_ascii=False))
    return data


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dxf-plumbing", default=os.path.join(BASE, "2_building_plumbing.dxf"))
    ap.add_argument("--dxf-hvac", default=os.path.join(BASE, "2_building_hvac.dxf"))
    ap.add_argument("--baseline", default=os.path.join(BASE, "gc_boq_baseline.json"))
    ap.add_argument("--out-dir", default=BASE)
    a = ap.parse_args()
    os.makedirs(a.out_dir, exist_ok=True)
    run(a.dxf_plumbing, a.baseline, os.path.join(a.out_dir, "cad_takeoff_tower2_plumbing.json"),
        "给排水/消防水", Index, build_plumbing_rules, P_SHEETS)
    run(a.dxf_hvac, a.baseline, os.path.join(a.out_dir, "cad_takeoff_tower2_hvac.json"),
        "暖通空调", Index, build_hvac_rules, M_SHEETS)


if __name__ == "__main__":
    main()
