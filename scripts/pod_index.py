# -*- coding: utf-8 -*-
"""把裙房/地库主图 DXF 压成紧凑证据索引（块计数 / 文字计数 / 图层线长m / 包围盒）

用法：python pod_index.py [--dir <dxf_pod 目录>] [--force]
默认目录取 $JG_BASE/dxf_pod（jgcalc 自动指向项目 04_工作/dxf_pod；未设时回落样板目录）。
"""
import os, re, json, math, sys, time
from multiprocessing import Pool
import ezdxf
import jgcommon as _J

DIR = os.path.join(os.environ.get("JG_BASE") or _J.default_base(), "dxf_pod")
for _i, _a in enumerate(sys.argv):
    if _a == "--dir" and _i + 1 < len(sys.argv):
        DIR = os.path.abspath(sys.argv[_i + 1])

def one(fn):
    path = os.path.join(DIR, fn)
    t0 = time.time()
    doc = ezdxf.readfile(path); m = doc.modelspace()
    blocks, texts, layers = {}, {}, {}
    ne = 0; xs = []; ys = []
    for e in m:
        ne += 1
        t = e.dxftype(); lay = e.dxf.layer
        if t == "INSERT":
            n = e.dxf.name; blocks[n] = blocks.get(n, 0) + 1
            p = e.dxf.insert; xs.append(p.x); ys.append(p.y)
        elif t == "LINE":
            a, b = e.dxf.start, e.dxf.end
            layers[lay] = layers.get(lay, 0.0) + math.dist((a.x, a.y), (b.x, b.y)) / 1000.0
        elif t == "LWPOLYLINE":
            ps = list(e.get_points())
            L = sum(math.dist(ps[i][:2], ps[i + 1][:2]) for i in range(len(ps) - 1))
            layers[lay] = layers.get(lay, 0.0) + L / 1000.0
        elif t in ("TEXT", "MTEXT"):
            s = e.dxf.text if t == "TEXT" else e.text
            s = re.sub(r"\\P|\\~", " ", s).strip()
            s = s.encode("utf-8", "ignore").decode("utf-8", "ignore")
            if s:
                texts[s] = texts.get(s, 0) + 1
            p = e.dxf.insert; xs.append(p.x); ys.append(p.y)
    return {"file": fn, "entities": ne, "blocks": blocks, "texts": texts,
            "layer_m": {k: round(v, 1) for k, v in layers.items()},
            "bbox": [round(min(xs)), round(min(ys)), round(max(xs)), round(max(ys))] if xs else None,
            "sec": round(time.time() - t0, 1)}

if __name__ == "__main__":
    out = os.path.join(DIR, "_index.json")
    old = {}
    if os.path.exists(out) and "--force" not in sys.argv:
        old = json.load(open(out, encoding="utf-8"))
    files = sorted(f for f in os.listdir(DIR) if f.endswith(".dxf") and not f.startswith("_"))
    todo = [f for f in files if f not in old]
    print("total", len(files), "cached", len(old), "todo", len(todo), flush=True)
    with Pool(4) as p:
        for r in p.imap_unordered(one, todo):
            print(r["sec"], r["entities"], r["file"], flush=True)
            old[r["file"]] = r
    json.dump(old, open(out, "w", encoding="utf-8"), ensure_ascii=False)
    print("saved", out, len(old), "files", round(os.path.getsize(out) / 1e6, 1), "MB")
