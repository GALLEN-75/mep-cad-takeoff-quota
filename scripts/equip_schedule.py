# -*- coding: utf-8 -*-
"""暖通设备表解析：目录、设备表1~4、详图.dxf → hvac_equip_schedule.json（设备编号 → 台数）
规则：行聚类(y±25) → 行内最左编号(TAG) → 数量取「编号右侧紧邻小整数」否则取「最右中文备注前一个整数」。
仅作设备台数的独立证据源；与招标清单不一致的（如排烟风机）在引擎内标 SCHED_MISMATCH 转人工，不硬改数。
"""
import ezdxf, re, json, collections, os
import jgcommon as _J

BASE = os.environ.get("JG_BASE") or _J.default_base()
DXF = os.path.join(BASE, "dxf_pod", "目录、设备表1~4、详图.dxf")
OUT = os.path.join(BASE, "hvac_equip_schedule.json")

doc = ezdxf.readfile(DXF); m = doc.modelspace()
ts = []
for e in m.query("TEXT MTEXT"):
    s = (e.dxf.text if e.dxftype() == "TEXT" else e.text)
    s = re.sub(r"\\P|\\~", " ", s).strip()
    s = s.encode("utf-8", "ignore").decode("utf-8", "ignore")
    if e.dxftype() == "MTEXT":
        s = re.sub(r"\{\\[^;]*;|\}|\{", "", s)
    try:
        pt = e.dxf.insert
    except Exception:
        continue
    if s:
        ts.append((round(pt.y, 1), round(pt.x, 1), s))

ts.sort(key=lambda t: -t[0])
rows = []
for y, x, s in ts:
    if rows and abs(rows[-1][0] - y) <= 25:
        rows[-1][1].append((x, s))
    else:
        rows.append([y, [(x, s)]])

TAG_RE = re.compile(r"[A-Z0-9/\-\.~]+")
def looks_tag(t):
    return 3 <= len(t) <= 22 and re.fullmatch(r"[A-Z0-9/\-\.~]+", t) and re.search(r"[A-Z]{2,}", t) and re.search(r"[-/]", t)

recs = []
BADTAG = re.compile(r"HL3-2A-[0-9.]+|HL[0-9]-[0-9A-Z]+-[0-9.]+|PYHL-14A-[0-9.]+|BFS-[0-9]+T|FV-[0-9]+[A-Z0-9]+|A[0-2]\+?|M-\d+-\d+")
for y, cells in rows:
    cells = sorted(cells)
    # 一行可能并排多张表：按「编号型 TAG」切段，每段单独取数量
    tag_idx = []
    for i, (x, st) in enumerate(cells):
        t = st.strip().upper().replace(" ", "")
        if looks_tag(t) and not BADTAG.fullmatch(t):
            tag_idx.append(i)
    for k, i0 in enumerate(tag_idx):
        i1 = tag_idx[k + 1] if k + 1 < len(tag_idx) else len(cells)
        t = cells[i0][1].strip().upper().replace(" ", "")
        seg = cells[i0 + 1:i1]
        qty = None
        # 1) 编号右侧紧邻小整数（冷水机组表：编号 | 数量 | 冷媒 …）
        if seg and re.fullmatch(r"\d{1,2}", seg[0][1]) and 0 < int(seg[0][1]) < 100:
            qty = int(seg[0][1])
        # 2) 段内最右中文备注前一个整数（风机表：… | 重量 | 数量 | 备注）
        if qty is None:
            anchor = None
            for x, st in reversed(seg):
                if re.search(r"[\u4e00-\u9fff]", st) and st not in ("台", "套"):
                    anchor = x; break
            if anchor is not None:
                for x, st in reversed([c for c in seg if c[0] < anchor - 300]):
                    if re.fullmatch(r"\d{1,2}", st) and 0 < int(st) < 100:
                        qty = int(st); break
                    if re.search(r"[\u4e00-\u9fff]", st):
                        break
        if qty:
            recs.append({"tag": t, "qty": qty, "y": y})

# 同 tag 多行（多张表重复）合并
agg = collections.OrderedDict()
for r in recs:
    agg.setdefault(r["tag"], {"tag": r["tag"], "qty": r["qty"], "rows": []})
    if r["qty"] not in [x for x in agg[r["tag"]]["rows"]]:
        agg[r["tag"]]["rows"].append(r["qty"])
out = [{"tag": k, "qty": v["qty"], "seen": v["rows"]} for k, v in agg.items()]
json.dump(out, open(OUT, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("设备表行", len(recs), "唯一编号", len(out), "合计台数", sum(x["qty"] for x in out))
for x in out:
    print("  ", x["tag"], x["qty"], x["seen"] if len(x["seen"]) > 1 else "")
