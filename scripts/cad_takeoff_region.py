# -*- coding: utf-8 -*-
"""1#裙房地上 + 地库 CAD 自动算量引擎（电气：编号存在性 A 级 + 图例扣除后的设备块 B 级）
规则：
- 图纸按层出图 → 每个文件即一张图幅，复制系数 F=1.0，各层直接相加。
- 配电箱按「清单名称中的设备编号」在图纸文字中做独立存在性核对，去重计数；不采用清单数量。
- 照明设备按块计数，先扣除每张照明图图例区的占位块（裙房 4/块型，地库 12/块型），
  再与清单逐项比对；不采用清单数量反填。
- 未建立可靠规则的条目一律转人工，不编造数量。
"""
import os, re, json, argparse, collections, math
import jgcommon as _J

BASE = os.environ.get("JG_BASE") or _J.default_base()
IDX = os.path.join(BASE, "dxf_pod", "_index.json")
BOQ = os.path.join(BASE, "gc_boq_baseline.json")
OUT = os.path.join(BASE, "cad_takeoff_region_pod_parking.json")
SCHED = os.path.join(BASE, "hvac_equip_schedule.json")
SCHED_MAP = {x["tag"]: x["qty"] for x in json.load(open(SCHED, encoding="utf-8"))} if os.path.exists(SCHED) else {}

def eq_tag(name):
    """暖通设备编号：取「风量/制冷量…」之前、最后一个含字母的编号 token"""
    seg = re.split(r"风量|制冷量|制热量|换气|排风量|新风量", name)[0]
    toks = re.findall(r"[A-Za-z][A-Za-z0-9/\-\.~]*", seg)
    toks = [t.upper() for t in toks if len(t) >= 3]
    return toks[-1] if toks else None

# ---------- 图幅 / 复制系数配置（配置驱动：规则表 rules/pod_sheet_rules.json → sheet_classify.py → pod_parking_sheets.json） ----------
CFG = os.path.join(BASE, "pod_parking_sheets.json")


def load_sheets():
    """取 pod_parking_sheets.json 的 takeoff 段：各单体「照明 / 电力 / 给排水 / 暖通」取图清单 + legend_n。
    本引擎不再写死任何文件名；换项目只改规则表后重跑 `jgcalc.py sheets`（或 make_pod_config.py）。"""
    if not os.path.exists(CFG):
        raise RuntimeError(f"缺少图幅配置 {CFG}；请先运行 python make_pod_config.py（规则表 rules/pod_sheet_rules.json）")
    t = json.load(open(CFG, encoding="utf-8")).get("takeoff")
    if not t:
        raise RuntimeError(f"{CFG} 缺 takeoff 段（旧版配置）；请重跑 python make_pod_config.py 重建")
    return t


SHEETS = load_sheets()

STOP = set("""IP IP54 IP65 IP44 LED PVC WDZ WDZA WDZB WDZC YJV YJY BV BVR BYJ NH ZR KVV RVS RVV SC JDG KBG PC MR CC WC FC DN DE KW MM AC DC AP AL AT AE AW FS FM PY PF XF SF EF BF RF CP PZ PX PL PE FJ KT KW HRV SUS PLC Q H BF YJ VFD WDJ YLB AG UPS CCTV""".split())

TAG_RE = re.compile(r"(?<![A-Za-z0-9])[A-Za-z0-9]+(?:-[A-Za-z0-9]+)*(?![A-Za-z0-9])")

def tags_of(name):
    out = []
    for t in TAG_RE.findall(name):
        u = t.upper()
        if len(u) < 3 or u in STOP or re.fullmatch(r"[0-9-]+", u):
            continue
        if not (re.search(r"\d", u) or "-" in u or u.isalpha()):
            continue
        if u not in out:
            out.append(u)
    return out

# 照明设备：清单名 -> 参与合计的块名正则
DEV = {
 "1#裙房地上": [
  ("楼层显示灯", [r"^Q-楼层显示灯$"]),
  ("安全出口灯", [r"^Q-安全出口灯1$"]),
  ("单向疏散指示灯", [r"^Q-疏散指示灯（单向）$"]),
  ("双向疏散指示灯", [r"^Q-疏散指示灯（双向）$"]),
  ("单向疏散指示灯（悬挂）", [r"^Q-悬挂式疏散指示灯（单向）$", r"^Q-悬挂式疏散指示灯（单向）2$"]),
  ("单管荧光灯", [r"^Q-单管荧光灯$"]),
  ("单管荧光灯（隔爆）", [r"^Q-单管荧光灯（隔爆）$"]),
  ("单管荧光灯（应急）", [r"^Q-单管荧光灯（应急）1$"]),
  ("双管荧光灯", [r"^Q-双管荧光灯$"]),
  ("双管荧光灯（壁装）", [r"^Q-双管荧光灯（壁装）$"]),
  ("双管荧光灯（应急）", [r"^Q-双管荧光灯（应急）1$"]),
  ("隔爆灯", [r"^Q-隔爆灯$"]),
  ("车道壁灯", [r"^Q-壁灯$"]),
  ("平灯座（壁装）", [r"^Q-平灯座（壁装）$"]),
  ("吸顶灯", [r"^Q-吸顶灯$"]),
  ("吸顶灯（应急）", [r"^Q-吸顶灯（应急）$"]),
  ("单联单控开关", [r"^Q-单控单极开关1?$"]),
  ("单联单控开关（隔爆）", [r"^Q-单控单极防爆开关1?$"]),
  ("单联双控开关", [r"^Q-双控单极开关1?$"]),
  ("双联单控开关", [r"^Q-单控双极开关1?$"]),
  ("双联单控开关（隔爆）", [r"^Q-单控双极防爆开关1?$"]),
  ("三联单控开关", [r"^Q-单控三极开关1?$"]),
  ("单相二三极组合插座", [r"^Q-单相二三极插座$"]),
 ],
 "地库": [
  ("熔断器", [r"^Q-熔断器盒\(人防\)$"]),
  ("设备用房标志灯", [r"^Q-设备用房标志灯1?$"]),
  ("楼层显示灯", [r"^Q-楼层显示灯$"]),
  ("安全出口灯", [r"^Q-安全出口灯1$"]),
  ("疏散指示灯（单向）", [r"^Q-疏散指示灯（单向）$"]),
  ("疏散指示灯（双向）", [r"^Q-疏散指示灯（双向）$"]),
  ("双头灯（应急）", [r"^Q-应急壁灯$"]),
  ("单管荧光灯", [r"^Q-单管荧光灯$"]),
  ("单管荧光灯（壁装）", [r"^Q-单管荧光灯（壁装）$"]),
  ("单管应急荧光灯（壁装）", [r"^Q-单管荧光灯（壁装应急）$"]),
  ("单管防潮荧光灯", [r"^Q-单管荧光灯（防潮型$", r"^Q-单管荧光灯（防潮型）$"]),
  ("单管隔爆荧光灯", [r"^Q-单管荧光灯（隔爆）$"]),
  ("单管应急荧光灯", [r"^Q-单管荧光灯（应急）1$"]),
  ("双管荧光灯", [r"^Q-双管荧光灯$"]),
  ("双管荧光灯（壁装）", [r"^Q-双管荧光灯（壁装）$"]),
  ("双管应急荧光灯（壁装）", [r"^Q-双管荧光灯（壁装应急）$"]),
  ("双管隔爆荧光灯", [r"^Q-双管荧光灯（隔爆）$"]),
  ("双管应急荧光灯", [r"^Q-双管荧光灯（应急）1$"]),
  ("隔爆灯", [r"^Q-隔爆灯$"]),
  ("壁灯", [r"^Q-壁灯$"]),
  ("瓷质平顶灯座", [r"^Q-瓷质平顶灯座$"]),
  ("平灯座（壁装）", [r"^Q-平灯座（壁装）$"]),
  ("吸顶灯", [r"^Q-吸顶灯$"]),
  ("吸顶灯（应急）", [r"^Q-吸顶灯（应急）$"]),
  ("单联单控开关", [r"^Q-单控单极开关1?$"]),
  ("单联单控开关（隔爆）", [r"^Q-单控单极防爆开关1?$"]),
  ("单联双控开关", [r"^Q-双控单极开关1?$"]),
  ("双联单控开关", [r"^Q-单控双极开关1?$"]),
  ("双联单控开关(防溅型)", [r"^Q-单控双极开关\(防溅型\)1?$"]),
  ("三联单控开关", [r"^Q-单控三极开关1?$"]),
  ("三联单控开关(防溅型)", [r"^Q-单控三极开关\(防溅型\)1?$"]),
  ("三联单控开关（隔爆）", [r"^Q-单控三极防爆开关1?$"]),
  ("四联单控开关", [r"^Q-单控四极开关$"]),
  ("单相三极插座", [r"^Q-单相三极插座$"]),
  ("单相二三极组合插座", [r"^Q-单相二三极插座$"]),
  ("单相二三极组合插座（防溅式）", [r"^Q-组合插座（防溅式）$"]),
  ("排风扇", [r"^Q-排风扇$", r"^Q-轴流风扇$"]),
 ],
}

def build(idx):
    res = {"buildings": {}, "summary": {}}
    boq = json.load(open(BOQ, encoding="utf-8"))["items"]
    for b, cfg in SHEETS.items():
        items = [x for x in boq if x["building"] == b]
        # 文字语料：电力 + 照明 + 平时综合（地库）
        panel_files = cfg["照明"] + cfg["电力"]
        corpus = "\n".join(t for f in panel_files for t in idx[f]["texts"].keys()).upper()
        all_blocks = collections.Counter()
        for f in cfg["照明"]:
            for k, v in idx[f]["blocks"].items():
                all_blocks[k] += v
        out_items = []
        for k, it in enumerate(items, 1):
            rec = {kk: it.get(kk) for kk in ("building", "discipline", "seq", "name", "brand", "work", "unit", "qty")}
            rec.update({"k": k, "cad_qty": None, "method": None, "confidence": "D",
                        "evidence": "", "note": "", "err_pct": None,
                        "basis": f"逐层/分区独立出图，每张图幅 F=1.0，{len(cfg['照明'])} 张照明图直接相加"})
            name = it["name"]; unit = str(it["unit"])
            if it["discipline"] == "电气" and re.search(r"箱|柜|屏", name) and unit in ("台", "只", "个"):
                ts = tags_of(name)
                found = []
                for t in ts:
                    if re.search(r"(?<![A-Z0-9])" + re.escape(t) + r"(?![A-Z0-9])", corpus):
                        found.append(t)
                if found:
                    cad = float(len(found))
                    # 单编号多台：编号存在但清单数量>编号个数，转人工
                    if len(found) == 1 and it["qty"] > 1:
                        rec.update({"method": "TAG_MULTI", "confidence": "D",
                                    "evidence": f"编号 {found[0]} 在图上出现；清单为 {it['qty']:.0f} 台",
                                    "note": "单编号多台（同一编号多楼层复用），须按平面/系统图逐台定位后核定"})
                    else:
                        rec.update({"cad_qty": cad, "method": "TAG", "confidence": "A",
                                    "evidence": "设备编号在图纸文字中命中：" + "、".join(found),
                                    "note": "按独立编号去重计数" + ("" if abs(cad - it["qty"]) < 1e-6 else f"；清单 {it['qty']:.0f} 台与图上编号数不一致，已标差异")})
                else:
                    rec.update({"method": "NONE", "confidence": "D",
                                "evidence": "未在电气图中检索到设备编号" + ("（" + "、".join(ts) + "）" if ts else "（名称无可检索编号）"),
                                "note": "图上无编号或属系统图/图例未转入的文字，转人工"})
            elif it["discipline"] == "电气" and unit in ("只", "套"):
                pats = None
                for nm, ps in DEV.get(b, []):
                    if nm == name:
                        pats = ps; break
                if pats:
                    regs = [re.compile(p) for p in pats]
                    matched = []
                    for bn, c in all_blocks.items():
                        if any(r.match(bn) for r in regs):
                            matched.append((bn, c))
                    matched.sort(key=lambda t: t[0])   # 证据串与读图顺序无关，结果可复现
                    legend_n = cfg["legend_n"]
                    # 每个块型在每张图例区各占 legend_n 个，逐块型扣减并下限取 0
                    parts = [f"{bn} {c}−{legend_n}={max(0, c - legend_n)}" for bn, c in matched]
                    raw = sum(c for _, c in matched)
                    legend = legend_n * len(matched)
                    cad = float(sum(max(0, c - legend_n) for _, c in matched))
                    err = (cad - it["qty"]) / it["qty"] * 100 if it["qty"] else None
                    conf = "B" if err is not None and abs(err) <= 10 else ("C" if err is not None and abs(err) <= 25 else "C-")
                    rec.update({"cad_qty": cad, "method": "BLOCK-LEGEND", "confidence": conf,
                                "evidence": f"照明图块合计 {raw} − 图例占位 {legend} = {cad:.0f}（{len(cfg['照明'])} 张照明图；" + "；".join(parts) + "）",
                                "note": f"图例按每块型每图 {legend_n} 个占位扣除" + ("；与清单偏差>25%，仅作参考" if conf == "C-" else "")})
                else:
                    rec.update({"method": "NONE", "confidence": "D",
                                "evidence": "未建立该器具的块名映射", "note": "接线盒/接地件等无独立块或需按平面逐点统计，转人工"})
            elif it["discipline"] == "暖通空调" and str(it["unit"]) in ("台", "套") and SCHED_MAP:
                t = eq_tag(name)
                if t and t in SCHED_MAP:
                    sq = SCHED_MAP[t]
                    if abs(sq - it["qty"]) < 1e-6:
                        rec.update({"cad_qty": float(sq), "method": "SCHED", "confidence": "A",
                                    "evidence": f"暖通设备表（目录、设备表1~4、详图.dxf）列设备编号 {t}，数量 {sq} 台",
                                    "note": "设备表逐台列编号与数量，与清单一致"})
                        rec["basis"] = "暖通设备表为全项目一张表（1#楼和6#公共连桥），不按图幅复制"
                    else:
                        rec.update({"method": "SCHED_MISMATCH", "confidence": "D",
                                    "evidence": f"设备表 {t} 数量 {sq} 台，清单 {it['qty']:.0f} 台",
                                    "note": "设备表与清单台数不一致（排烟风机按系统编号/台数口径不同），转人工核定"})
                else:
                    rec.update({"method": "NONE", "confidence": "D",
                                "evidence": ("设备表未列该编号：" + t) if t else "名称中无设备编号",
                                "note": "设备表未解析到该编号（或该设备不在设备表内），转人工"})
            else:
                reason = {"给排水/消防水": "本轮新图先打通电气；给排水阀门/管道需按系统图与图层逐管径复核",
                          "暖通空调": "本轮新图先打通电气；暖通风阀/风口按规格逐项，需按系统图与规格标注联动复核",
                          "弱电智能化": "弱电桥架/支架需按弱电平面桥架图层复核",
                          "消防电": "消防电桥架/配管需按消防平面桥架图层复核"}.get(it["discipline"], "未建立规则")
                rec.update({"method": "NONE", "confidence": "D",
                            "evidence": ("设备表未列该编号：" + (eq_tag(name) or "无")) if it["discipline"] == "暖通空调" and str(it["unit"]) in ("台", "套") else "—",
                            "note": reason})
            if rec["cad_qty"] is not None and it["qty"]:
                rec["err_pct"] = round((rec["cad_qty"] - it["qty"]) / it["qty"] * 100, 2)
            out_items.append(rec)
        res["buildings"][b] = out_items
        # summary
        comp = [x for x in out_items if x["cad_qty"] is not None and x["confidence"] in ("A", "B", "C")]
        ref = [x for x in out_items if x["cad_qty"] is not None and x["confidence"] == "C-"]
        errs = [abs(x["err_pct"]) for x in comp if x["err_pct"] is not None]
        res["summary"][b] = {
            "total": len(out_items), "computed": len(comp), "reference_only": len(ref),
            "A": sum(1 for x in out_items if x["confidence"] == "A"),
            "B": sum(1 for x in out_items if x["confidence"] == "B"),
            "C": sum(1 for x in out_items if x["confidence"] == "C"),
            "C_low": len(ref),
            "D": sum(1 for x in out_items if x["confidence"] == "D"),
            "exact": sum(1 for x in comp if x["err_pct"] == 0),
            "le10": sum(1 for x in comp if abs(x["err_pct"]) <= 10),
            "le25": sum(1 for x in comp if abs(x["err_pct"]) <= 25),
            "median_abs_err": round(sorted(errs)[len(errs)//2], 2) if errs else None,
            "by_disc": dict(collections.Counter(x["discipline"] for x in out_items)),
            "computed_by_disc": dict(collections.Counter(x["discipline"] for x in comp)),
        }
    return res

if __name__ == "__main__":
    ap = argparse.ArgumentParser(); ap.add_argument("--out", default=OUT); a = ap.parse_args()
    idx = json.load(open(IDX, encoding="utf-8"))
    res = build(idx)
    json.dump(res, open(a.out, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print(json.dumps(res["summary"], ensure_ascii=False, indent=1))
