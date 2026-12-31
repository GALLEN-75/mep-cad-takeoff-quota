# -*- coding: utf-8 -*-
"""构建暖通 风口/风阀 图例块 → 规格 映射表。
数据源（全部可追溯）：
  1) 说明.dxf 图例区：风口代号→名称 两列表；防烟防火阀功能代号表（13 个代号 + 勾选矩阵）
  2) 暖通平面图：风口块插入的 xscale/yscale（= 颈尺寸 mm，依据详图“图纸标注 W 及 H 为百叶风口颈部尺寸”）
                 与 fkdh 标注块（属性 1=代号 2=颈尺寸 3=数量 4=风量）
  3) 答疑清单：暖通风口/风阀类条目按“名称前缀 + 规格”汇总数量
输出：phase1/pilot/hvac_legend_map.json
"""
import os, re, json, collections
import ezdxf
import jgcommon as _J

BASE = os.environ.get("JG_BASE") or _J.default_base()
DXF = os.path.join(BASE, "dxf_pod")
SM = os.path.join(DXF, "说明.dxf")

QR_SHEETS = ["1商业-1P-AB.dxf", "1商业-1P-CD.dxf", "1商业-2P-AB.dxf", "1商业-2P-CD.dxf",
             "1#商业-3P-AB.dxf", "1#商业-3P-CD.dxf", "1#商业-4P-AB.dxf", "1#商业-4P-CD.dxf",
             "1#商业-5P-CD.dxf"]
DK_PS = ["南区地下车库-B1P(平时平面)20170111.dxf", "南区地下车库-B2P(平时平面)20170111.dxf",
         "南区地下车库-JFP(20161105).dxf"]
DK_BD = ["南区地下车库-B1P(20161018)BD.dxf", "南区地下车库-B2P(20161018)BD.dxf"]


def clean(s):
    s = re.sub(r"\\P|\\~", " ", s).strip()
    s = s.encode("utf-8", "ignore").decode("utf-8", "ignore")
    def _ut(m):
        try: return chr(int(m.group(1), 16))
        except Exception: return m.group(0)
    s = re.sub(r"\\U\+([0-9A-Fa-f]{4})", _ut, s)
    s = re.sub(r"\{\\[^;]*;|\}|\{", "", s)
    s = s.replace("%%%", "%").replace("%%d", "°").replace("%%D", "°").replace("%%c", "Φ").replace("%%C", "Φ")
    return s.strip()


def read_texts(path):
    doc = ezdxf.readfile(path)
    out = []
    for e in doc.modelspace().query("TEXT MTEXT"):
        s = clean(e.dxf.text if e.dxftype() == "TEXT" else e.text)
        if not s: continue
        p = e.dxf.insert
        out.append((round(p.y, 1), round(p.x, 1), s))
    return doc, out


# ---------- 1) 风口代号表 ----------
def parse_outlet_codes():
    doc, ts = read_texts(SM)
    rows = []
    for y, x, s in ts:
        if -42000 <= x <= -40500 and 360000 < y < 418000 and len(s) <= 6:
            # 名称在同 y 右侧
            cand = [(abs(yy - y), xx, ss) for yy, xx, ss in ts if -40300 <= xx <= -36500 and abs(yy - y) <= 100]
            cand.sort()
            name = cand[0][2] if cand else ""
            note = ""
            if cand and len(cand) > 1:
                note = " ".join(c[2] for c in sorted(cand[1:], key=lambda c: c[1]))
            if name.startswith("（") and note:
                name, note = note, name
            rows.append({"code": s, "name": name, "note": note, "y": y})
    # 去重（同代号多行取第一条）
    seen = {}
    for r in rows:
        if r["code"] not in seen:
            seen[r["code"]] = r
    res = [r for r in sorted(seen.values(), key=lambda r: -r["y"]) if r["name"]]
    return res


# ---------- 2) 风阀功能代号表 ----------
DAMPER_COLS = [("防烟", -16518), ("风阀", -14911), ("常闭", -13303), ("远程手动", -11696),
               ("阀体手动", -9553), ("电动", -7411), ("风量调节", -5268), ("280℃", -3660), ("70℃", -1518)]


def parse_damper_codes():
    doc, ts = read_texts(SM)
    # 代号列
    codes = [(y, s) for y, x, s in ts if -19800 <= x <= -17000 and 377000 < y < 393000
             and re.fullmatch(r"[A-Za-z]{2,6}", s) and s.upper() == s]
    codes.sort(key=lambda t: -t[0])
    # 去掉可能的非代号词
    codes = [(y, s) for y, s in codes if s not in ("ETS",)]
    res = []
    for y, s in codes:
        marks = []
        for yy, xx, ss in ts:
            if abs(yy - (y - 104)) <= 120 and ss.strip() == "*":
                marks.append(xx)
        cols = []
        for mx in marks:
            idx = 0
            for i, (nm, bx) in enumerate(DAMPER_COLS):
                if mx >= bx: idx = i
                else: break
            cols.append(idx)
        res.append({"code": s, "cols": sorted(set(cols)),
                    "functions": [DAMPER_COLS[i][0] for i in sorted(set(cols))]})
    return res


# ---------- 3) 平面块统计 ----------
def scan_blocks(files):
    cnt = collections.Counter()
    sizes = collections.defaultdict(collections.Counter)
    layers = collections.defaultdict(collections.Counter)
    fkdh = []
    pairs = collections.Counter()
    for fn in files:
        doc = ezdxf.readfile(os.path.join(DXF, fn))
        m = doc.modelspace()
        ins = []
        for e in m.query("INSERT"):
            n = e.dxf.name
            p = e.dxf.insert
            if n == "fkdh":
                d = {a.dxf.tag: a.dxf.text.strip() for a in e.attribs}
                fkdh.append({"sheet": fn, "code": d.get("1", ""), "size": d.get("2", ""),
                             "qty": d.get("3", ""), "flow": d.get("4", ""), "x": p.x, "y": p.y})
            elif n in ("HFSX", "SFSX") or n.startswith("H-DTDFFS"):
                w = round(abs(e.dxf.xscale)); h = round(abs(e.dxf.yscale))
                ins.append((n, p.x, p.y, min(w, h), max(w, h)))
                cnt[n] += 1
                sizes[n][(min(w, h), max(w, h))] += 1
                layers[n][e.dxf.layer] += 1
        # fkdh 同尺寸最近块（证据：代号↔块）
        for fk in fkdh:
            if not fk["size"]: continue
            try:
                a, b = [int(float(v)) for v in fk["size"].lower().replace("*", "x").split("x")]
            except Exception:
                continue
            k = (min(a, b), max(a, b))
            cand = []
            for n, x, y, w, h in ins:
                if (w, h) == k:
                    cand.append(((x - fk["x"]) ** 2 + (y - fk["y"]) ** 2, n))
            if cand:
                pairs[(fk["code"].upper(), min(cand)[1])] += 1
    return cnt, sizes, layers, fkdh, pairs


# ---------- 4) 清单统计 ----------
def boq_stats(building):
    boq = json.load(open(os.path.join(BASE, "gc_boq_baseline.json"), encoding="utf-8"))["items"]
    out = collections.defaultdict(lambda: {"qty": 0.0, "n": 0, "by_size": collections.Counter()})
    for x in boq:
        if x["building"] != building or x["discipline"] != "暖通空调": continue
        nm = x["name"]
        if "风阀" in nm or "排烟口" in nm or "调节阀" in nm:
            m = re.match(r"^(.*?阀)\s*(?=[0-9D])", nm)
            cat = m.group(1) if m else nm
            out[cat]["qty"] += x["qty"]; out[cat]["n"] += 1
            mm = re.search(r"(\d+)[\*xX](\d+)|D\s*(\d+)", nm[len(cat):])
            if mm:
                if mm.group(3): a = b = int(mm.group(3))
                else: a, b = int(mm.group(1)), int(mm.group(2))
                out[cat]["by_size"][(min(a, b), max(a, b))] += x["qty"]
        elif any(k in nm for k in ("风口", "散流", "百叶")):
            mm = re.search(r"(\d+)[\*xX](\d+)|D(\d+)|([0-9.]+)平?方?米?", nm)
            if mm and (mm.group(1) or mm.group(3)):
                if mm.group(3): a = b = int(mm.group(3)); cut = mm.start(3)
                else: a, b = int(mm.group(1)), int(mm.group(2)); cut = mm.start(1)
                cat = nm[:cut].strip()
                size = (min(a, b), max(a, b))
            else:
                cat = re.sub(r"[0-9.]+平?方?米?$", "", nm).strip()
                size = None
            out[cat]["qty"] += x["qty"]; out[cat]["n"] += 1
            if size: out[cat]["by_size"][size] += x["qty"]
    return out


def main():
    outlet_codes = parse_outlet_codes()
    damper_codes = parse_damper_codes()
    c_qr, s_qr, l_qr, fk_qr, p_qr = scan_blocks(QR_SHEETS)
    c_dk, s_dk, l_dk, fk_dk, p_dk = scan_blocks(DK_PS)
    c_bd, s_bd, l_bd, fk_bd, p_bd = scan_blocks(DK_BD)
    bq_qr = boq_stats("1#裙房地上")
    bq_dk = boq_stats("地库")

    # fkdh 统计
    fk_summary = {
        "1#裙房地上": {"n": len(fk_qr),
                     "code": dict(collections.Counter(f["code"].upper() for f in fk_qr)),
                     "qty_sum": sum(int(f["qty"]) for f in fk_qr if f["qty"].isdigit()),
                     "size_n": sum(1 for f in fk_qr if f["size"])},
        "地库": {"n": len(fk_dk)},
    }
    pair_evidence = {}
    for (code, blk), v in p_qr.items():
        pair_evidence.setdefault(blk, []).append([code, v])

    data = {
        "meta": {
            "title": "暖通风口/风阀 图例块 → 规格 映射表",
            "source": {
                "风口代号表/风阀功能代号表": "说明.dxf（通用详图 M-00-01）",
                "块与尺寸": "暖通平面图 INSERT 的 xscale/yscale（mm）；详图注明“图纸标注 W 及 H 为百叶风口颈部尺寸”",
                "清单口径": "答疑清单 1#裙房地上 687 条 / 地库 477 条（暖通空调）",
            },
            "sheets": {"1#裙房地上": QR_SHEETS, "地库_平时": DK_PS, "地库_人防": DK_BD},
            "note": "所有数量均为 CAD 图形计数，未用清单反填；清单仅用于口径比对与校验。",
        },
        "outlet_codes": outlet_codes,
        "damper_codes": damper_codes,
        "fkdh": fk_summary,
        "block_pair_evidence": pair_evidence,
        "blocks": {},
        "boq_outlet": {b: {k: {"qty": v["qty"], "n": v["n"], "by_size": [[list(kk), vv] for kk, vv in v["by_size"].items()]} for k, v in bq.items()}
                       for b, bq in (("1#裙房地上", bq_qr), ("地库", bq_dk))},
    }
    for n in sorted(set(c_qr) | set(c_dk) | set(c_bd), key=lambda k: -(c_qr[k] + c_dk[k] + c_bd[k])):
        data["blocks"][n] = {
            "count": {"1#裙房地上": c_qr.get(n, 0), "地库_平时": c_dk.get(n, 0), "地库_人防": c_bd.get(n, 0)},
            "sizes_裙房": [[list(k), v] for k, v in s_qr[n].most_common()],
            "sizes_地库平时": [[list(k), v] for k, v in s_dk[n].most_common()],
            "layers": dict(l_qr[n].most_common(4)),
            "fkdh_pairs": pair_evidence.get(n, []),
        }
    out = os.path.join(BASE, "hvac_legend_map.json")
    json.dump(data, open(out, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print("saved", out)
    print("风口代号", len(outlet_codes), "风阀代号", len(damper_codes))
    for d in damper_codes:
        print("  ", d["code"], d["functions"])
    print("块", len(data["blocks"]))
    for n, b in data["blocks"].items():
        print("  ", n, b["count"], "pairs", b["fkdh_pairs"])
    print("fkdh", fk_summary)


if __name__ == "__main__":
    main()
