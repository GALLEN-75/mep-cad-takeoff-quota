# -*- coding: utf-8 -*-
"""暖通风口/风阀 图例块库（跨项目复用）。

库文件：rules/hvac_legend_blocks.json
  blocks      已认明的块：块名 → {code, name, conf, geom, sizes, src}
  codes       风口代号表（说明.dxf 图例）
  damper_codes 防烟防火阀功能代号表
  ignored     非风口/风阀块（送/回风箭头、成组标注块等）

用法：
  python hvac_legend_lib.py show
  python hvac_legend_lib.py learn <hvac_legend_map.json> [--force]      # 把映射表里已判定块并入库
  python hvac_legend_lib.py pending <hvac_legend_map.json> [--json] [--out 文件]   # 列库里没有的块（待认领）
  python hvac_legend_lib.py confirm <块名> <代号> <名称> [--conf 人工] [--geom 说明]  # 人工认领后回写库

换项目时：先 learn 旧库（或直接沿用），新项目跑出 hvac_legend_map.json 后 pending 看待认领块，
confirm 回写；之后算量按块名直接查库，不用每次重新认图例。
"""
import os, sys, json, argparse, datetime, collections

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.dirname(HERE)
LIB = os.path.join(SKILL, "rules", "hvac_legend_blocks.json")
CONF_RANK = {"高": 4, "中高": 3, "中": 2, "低": 1, "人工": 5}
DEFAULT_IGNORED = ["HFSX", "SFSX", "fkdh"]


def load_lib(path=LIB):
    if os.path.exists(path):
        return json.load(open(path, encoding="utf-8"))
    return {"meta": {"version": 1, "note": "暖通图例块库：块名+插入比例 → 规格；跨项目复用", "updated": ""},
            "ignored": list(DEFAULT_IGNORED), "codes": [], "damper_codes": [], "blocks": {}}


def save_lib(lib, path=LIB):
    lib.setdefault("meta", {})["updated"] = datetime.date.today().isoformat()
    lib["meta"]["counts"] = {"blocks": len(lib.get("blocks", {})), "codes": len(lib.get("codes", [])),
                             "damper_codes": len(lib.get("damper_codes", []))}
    with open(path, "w", encoding="utf-8") as f:
        json.dump(lib, f, ensure_ascii=False, indent=1)


def _sizes(blk):
    out = collections.Counter()
    for k, v in (blk or {}).items():
        if not k.startswith("sizes_"):
            continue
        for item in v or []:
            try:
                (w, h), n = item
            except Exception:
                continue
            out[f"{int(w)}x{int(h)}"] += int(n)
    return dict(out.most_common())


def learn(map_path, path=LIB, force=False):
    m = json.load(open(map_path, encoding="utf-8"))
    lib = load_lib(path)
    src = (m.get("meta") or {}).get("project") or (m.get("meta") or {}).get("title") or os.path.basename(os.path.dirname(os.path.abspath(map_path)))
    blocks = lib.setdefault("blocks", {})
    ign = set(lib.get("ignored") or DEFAULT_IGNORED)
    added = updated = kept = 0
    for name, d in (m.get("decisions") or {}).items():
        if name in ign or d.get("code") in ("—", "-", ""):
            ign.add(name)      # 方向箭头/标注块等附属符号，不进块库
            continue
        blk = (m.get("blocks") or {}).get(name)
        entry = {"code": d.get("code", ""), "name": d.get("name", ""), "conf": d.get("conf", "低"),
                 "geom": d.get("geom", ""), "ev": d.get("ev", ""), "sizes": _sizes(blk), "src": src}
        old = blocks.get(name)
        if old is None:
            blocks[name] = entry; added += 1
        elif force or CONF_RANK.get(entry["conf"], 0) > CONF_RANK.get(old.get("conf", "低"), 0):
            entry["prev"] = {k: old.get(k) for k in ("code", "name", "conf")}
            blocks[name] = entry; updated += 1
        else:
            kept += 1
    # 代号表合并
    def merge_codes(key, items, idkey="code"):
        cur = {x[idkey]: x for x in lib.get(key, [])}
        n = 0
        for it in items or []:
            k = it.get(idkey)
            if k and k not in cur:
                cur[k] = it; n += 1
        lib[key] = list(cur.values())
        return n
    nc = merge_codes("codes", m.get("outlet_codes"))
    nd = merge_codes("damper_codes", m.get("damper_codes"))
    lib["ignored"] = sorted(ign)
    lib["meta"]["source_project"] = src
    save_lib(lib, path)
    print(f"图例库已更新：{path}")
    print(f"  新增块 {added}｜更新 {updated}｜保留 {kept}｜新增代号 {nc}｜新增风阀功能代号 {nd}｜库内块 {len(blocks)}")
    return lib


def pending(map_path, path=LIB):
    m = json.load(open(map_path, encoding="utf-8"))
    lib = load_lib(path)
    ign = set(lib.get("ignored") or DEFAULT_IGNORED)
    known = set((lib.get("blocks") or {}).keys())
    out = []
    for name, blk in (m.get("blocks") or {}).items():
        if name in known or name in ign:
            continue
        out.append({"block": name, "counts": blk.get("count"), "sizes": _sizes(blk),
                    "layers": blk.get("layers")})
    return out


def main():
    ap = argparse.ArgumentParser(description="暖通图例块库")
    ap.add_argument("action", choices=["show", "learn", "pending", "confirm"])
    ap.add_argument("path", nargs="?", default=None, help="learn/pending：hvac_legend_map.json")
    ap.add_argument("--out", default=None, help="pending 结果另存 JSON")
    ap.add_argument("--json", action="store_true")
    ap.add_argument("--force", action="store_true")
    ap.add_argument("--conf", default="人工")
    ap.add_argument("--geom", default="")
    a = ap.parse_args()

    if a.action == "show":
        lib = load_lib()
        c = collections.Counter(v.get("conf") for v in lib.get("blocks", {}).values())
        print(f"图例库：{LIB}")
        print(f"  块 {len(lib.get('blocks', {}))} 个（置信度 {dict(c)}）｜风口代号 {len(lib.get('codes', []))} 个"
              f"｜风阀功能代号 {len(lib.get('damper_codes', []))} 个｜忽略块 {lib.get('ignored')}")
        for blk, v in sorted(lib.get("blocks", {}).items()):
            print(f"  {blk:18s} {v.get('code',''):6s} {v.get('name','')[:28]:30s} {v.get('conf',''):4s} {v.get('sizes') or ''}")
        return
    if not a.path:
        print("需要提供 hvac_legend_map.json 路径"); sys.exit(2)
    if a.action == "learn":
        learn(a.path, force=a.force)
    elif a.action == "pending":
        rows = pending(a.path)
        if a.out:
            json.dump(rows, open(a.out, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        if a.json:
            print(json.dumps(rows, ensure_ascii=False, indent=1)); return
        if not rows:
            print("没有待认领块：映射表里的块都已在库中（或属忽略块）")
            return
        print(f"待认领块 {len(rows)} 个（库里没有；确认后执行 confirm 回写，或把判定写进 decisions 后 learn）：")
        for r in rows:
            sizes = ", ".join(f"{k}×{n}" for k, n in list((r["sizes"] or {}).items())[:4])
            print(f"  {r['block']:20s} 计数 {r['counts']} 尺寸 {sizes}")
    elif a.action == "confirm":
        # 用法：confirm <块名> <代号> <名称>
        parts = a.path.split(None, 2)
        if len(parts) < 2:
            print("用法：confirm <块名> <代号> <名称> [--conf 人工] [--geom 说明]"); sys.exit(2)
        lib = load_lib()
        blk, code = parts[0], parts[1]
        name = parts[2] if len(parts) > 2 else ""
        lib.setdefault("blocks", {})[blk] = {"code": code, "name": name, "conf": a.conf, "geom": a.geom,
                                             "ev": "人工认领", "sizes": {}, "src": "人工"}
        save_lib(lib)
        print(f"已回写：{blk} → {code} / {name}（{a.conf}）")


if __name__ == "__main__":
    main()
