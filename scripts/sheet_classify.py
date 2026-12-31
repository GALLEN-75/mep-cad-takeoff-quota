# -*- coding: utf-8 -*-
"""图幅归类引擎（配置驱动）：文件名 → 单体 / 专业 / 楼层分区，并解析算量取图清单。

规则表：技能包 rules/pod_sheet_rules.json（换项目：--freeze 复制到项目 04_工作/pod_sheet_rules.json 后改规则，无需改代码）。
输出：pod_parking_sheets.json —— 逐张图幅的 building / role / floor_zone / replication_factor /
      legend_placeholder / used + 统计量，外加 takeoff 段（每个单体算量取哪几张图、图例占位数）。

用法：
    python sheet_classify.py [--index <dxf_pod/_index.json>] [--out <pod_parking_sheets.json>]
                             [--rules <规则json>] [--project 项目名]
                             [--list] [--check] [--freeze [DIR]] [--force]
"""
import os, re, sys, json, shutil, argparse

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import jgcommon as J          # noqa: E402

RULES_FILE = os.path.join(J.RULES, "pod_sheet_rules.json")
WHEN_KEYS = ("eq", "starts", "ends", "contains", "any", "regex")
PLACEHOLDER = re.compile(r"\{(\d+)\}")


def base_dir():
    return os.path.abspath(os.environ.get("JG_BASE") or J.LEGACY_PILOT)


def rules_path(explicit=None, base=None):
    """规则文件优先级：显式参数 > 环境变量 JG_SHEET_RULES > 项目 04_工作/pod_sheet_rules.json > 技能包 rules/pod_sheet_rules.json。"""
    base = base or base_dir()
    cands = [explicit, os.environ.get("JG_SHEET_RULES"),
             os.path.join(base, "pod_sheet_rules.json"), RULES_FILE]
    for c in cands:
        if c and os.path.exists(c):
            return os.path.abspath(c)
    raise FileNotFoundError("找不到图幅归类规则：" + RULES_FILE)


def validate(R, path="?"):
    """校验规则表：必填字段、when 条件、正则可编译、占位符不超过捕获组数。返回错误列表（空 = 通过）。"""
    errs, seen = [], set()
    for i, r in enumerate(R.get("classify") or []):
        rid = r.get("id") or f"#{i + 1}"
        if rid in seen:
            errs.append(f"{rid} 编号重复")
        seen.add(rid)
        for k in ("id", "when", "building", "role", "floor_zone"):
            if not r.get(k):
                errs.append(f"{rid} 缺 {k}")
        w = r.get("when") or {}
        if not any(k in w for k in WHEN_KEYS):
            errs.append(f"{rid} when 没有任何条件（可用：{'/'.join(WHEN_KEYS)}）")
        for k in w:
            if k not in WHEN_KEYS:
                errs.append(f"{rid} when 有未知条件 {k}")
        if "eq" in w and not isinstance(w["eq"], str):
            errs.append(f"{rid} when.eq 须为字符串")
        if "any" in w and isinstance(w["any"], str):
            errs.append(f"{rid} when.any 须为数组")
        groups = 0
        for key in ("regex", "floor_from"):
            pat = w.get("regex") if key == "regex" else r.get("floor_from")
            if not pat:
                continue
            try:
                groups = max(groups, re.compile(pat).groups)
            except re.error as e:
                errs.append(f"{rid} {key} 无效：{e}")
        for m in PLACEHOLDER.finditer(str(r.get("floor_zone", ""))):
            if int(m.group(1)) > groups:
                errs.append(f"{rid} floor_zone 引用了 {{{m.group(1)}}}，但正则应只有 {groups} 个捕获组")
    if "meta" not in R:
        errs.append("缺 meta")
    tk = R.get("takeoff") or {}
    for b, bc in (tk.get("buildings") or {}).items():
        grp = bc.get("groups") or {}
        if not isinstance(grp, dict):
            errs.append(f"takeoff.{b}.groups 须为对象")
            continue
        for g, gc in grp.items():
            if not ("role" in gc or "files" in gc):
                errs.append(f"takeoff.{b}.{g} 须给 role 或 files")
    ur = tk.get("used_roles") or {}
    if not isinstance(ur, dict):
        errs.append("takeoff.used_roles 须为对象（单体 → role 数组）")
    else:
        for b, roles in ur.items():
            if not isinstance(roles, list):
                errs.append(f"takeoff.used_roles.{b} 须为数组")
    return errs


def load_rules(path=None, base=None):
    p = rules_path(path, base)
    R = json.load(open(p, encoding="utf-8"))
    errs = validate(R, p)
    if errs:
        raise ValueError(f"图幅归类规则有误（{p}）：" + "；".join(errs))
    R["_path"] = p
    R["_compiled"] = compile_rules(R)
    return R


def compile_rules(R):
    out = []
    for r in R.get("classify") or []:
        w = r.get("when") or {}
        cont = w.get("contains")
        out.append({
            "id": r["id"], "building": r["building"], "role": r["role"], "floor_zone": r["floor_zone"],
            "eq": w.get("eq"), "starts": w.get("starts"), "ends": w.get("ends"),
            "contains": [cont] if isinstance(cont, str) else list(cont or []),
            "any": list(w.get("any") or []),
            "regex": re.compile(w["regex"]) if w.get("regex") else None,
            "floor_from": re.compile(r["floor_from"]) if r.get("floor_from") else None,
        })
    return out


def _hit(c, fn):
    if c["eq"] is not None and fn != c["eq"]:
        return False, None
    if c["starts"] is not None and not fn.startswith(c["starts"]):
        return False, None
    if c["ends"] is not None and not fn.endswith(c["ends"]):
        return False, None
    if any(s not in fn for s in c["contains"]):
        return False, None
    if c["any"] and not any(s in fn for s in c["any"]):
        return False, None
    m = None
    if c["regex"] is not None:
        m = c["regex"].search(fn)
        if not m:
            return False, None
    return True, m


def _floor(c, fn, m):
    tpl = c["floor_zone"]
    if "{" not in tpl:
        return tpl
    mm = c["floor_from"].search(fn) if c["floor_from"] is not None else m
    if mm is None:
        return tpl
    def rep(x):
        i = int(x.group(1))
        return mm.group(i) if i <= (mm.re.groups or 0) else x.group(0)
    return PLACEHOLDER.sub(rep, tpl)


def classify(fn, R):
    """单个文件名 → {"building","role","floor_zone","rule"}；未命中时 rule=None 取 defaults。"""
    for c in R["_compiled"]:
        ok, m = _hit(c, fn)
        if ok:
            return {"building": c["building"], "role": c["role"],
                    "floor_zone": _floor(c, fn, m), "rule": c["id"]}
    d = (R.get("meta") or {}).get("defaults") or {}
    return {"building": d.get("building", "其他"), "role": d.get("role", "其他"),
            "floor_zone": d.get("floor_zone", "-"), "rule": None}


def resolve_takeoff(R, sheets):
    """按 takeoff 配置把每单体的算量取图清单展开成文件名列表。返回 (takeoff, warns)。"""
    tk = R.get("takeoff") or {}
    known = {s["file"] for s in sheets}
    out, warns = {}, []
    for b, bc in (tk.get("buildings") or {}).items():
        g = {}
        for gname, gc in (bc.get("groups") or {}).items():
            if "role" in gc:
                files = sorted(s["file"] for s in sheets if s["building"] == b and s["role"] == gc["role"])
            else:
                files = list(gc.get("files") or [])
            miss = [f for f in files if f not in known]
            if miss:
                warns.append(f"{b}/{gname} 引用了索引里不存在的文件：" + "、".join(miss))
            if not files:
                warns.append(f"{b}/{gname} 取图结果为空（检查 role 或 files）")
            g[gname] = files
        if bc.get("legend_n") is not None:
            g["legend_n"] = bc["legend_n"]
        out[b] = g
    for b in (tk.get("buildings") or {}):
        if not any(s["building"] == b for s in sheets):
            warns.append(f"takeoff.{b} 在索引里没有任何图幅")
    return out, warns


def build_cfg(idx, R, project=None):
    """由 _index.json + 规则表 生成 pod_parking_sheets.json 的完整内容。"""
    tk = R.get("takeoff") or {}
    tkb = tk.get("buildings") or {}
    used_roles = tk.get("used_roles") or {}
    legend_role = tk.get("legend_role", "照明")
    rf = float(tk.get("replication_factor", 1.0))
    sheets = []
    for fn in sorted(idx):
        d = idx[fn]
        c = classify(fn, R)
        b, role = c["building"], c["role"]
        bc = tkb.get(b) or {}
        legend_n = int(bc.get("legend_n") or 0)
        sheets.append({
            "id": re.sub(r"[^0-9A-Za-z]+", "_", fn.replace(".dxf", "")),
            "building": b, "role": role, "floor_zone": c["floor_zone"], "file": fn,
            "replication_factor": rf,
            "legend_placeholder": legend_n if role == legend_role else 0,
            "entities": d["entities"], "inserts": sum(d["blocks"].values()),
            "block_types": len(d["blocks"]), "text_types": len(d["texts"]),
            "bbox": d["bbox"],
            "used": role in (used_roles.get(b) or []),
            "rule": c["rule"] or "",
        })
    takeoff, warns = resolve_takeoff(R, sheets)
    cfg = {
        "profile": R.get("profile", ""),
        "project": project or "项目名称",
        "calibration_project": (R.get("meta") or {}).get("calibration_project", ""),
        "rule": tk.get("rule", ""),
        "legend_placeholders": tk.get("legend_placeholders") or {},
        "takeoff": takeoff,
        "sheets": sheets,
        "sheet_rules": {"version": (R.get("meta") or {}).get("version"), "file": os.path.basename(R.get("_path") or "")},
    }
    return cfg, warns


def report(idx, cfg, warns):
    """体检：未归类文件 + 取图告警。"""
    unmatched = [s["file"] for s in cfg["sheets"] if not s.get("rule")]
    return {"unmatched": unmatched, "warns": list(warns), "ok": not unmatched and not warns}


def resolve_project(cli=None, base=None, out_path=None):
    """项目名优先级：--project > 环境变量 JG_PROJECT_NAME > project.json（工作目录或其上级）> 已有输出文件的 project > 项目名称。"""
    if cli:
        return cli
    if os.environ.get("JG_PROJECT_NAME"):
        return os.environ["JG_PROJECT_NAME"]
    base = base or base_dir()
    for d in (base, os.path.dirname(base)):
        pj = os.path.join(d, "project.json")
        if os.path.exists(pj):
            try:
                nm = json.load(open(pj, encoding="utf-8")).get("project")
                if nm:
                    return nm
            except Exception:
                pass
    if out_path and os.path.exists(out_path):
        try:
            nm = json.load(open(out_path, encoding="utf-8")).get("project")
            if nm:
                return nm
        except Exception:
            pass
    return "项目名称"


def print_table(cfg):
    print("sheets", len(cfg["sheets"]), "used", sum(1 for s in cfg["sheets"] if s.get("used")))
    for s in cfg["sheets"]:
        print(f"  {s['building']:6s} {s['role']:12s} {s['floor_zone']:28s} F={s['replication_factor']} "
              f"used={s['used']} ents={s['entities']:6d} [{s.get('rule') or '未归类'}] {s['file']}")


def main():
    ap = argparse.ArgumentParser(description="图幅归类（配置驱动）→ pod_parking_sheets.json")
    ap.add_argument("--index", default=None, help="dxf_pod/_index.json（默认 $JG_BASE/dxf_pod/_index.json）")
    ap.add_argument("--out", default=None, help="输出（默认 $JG_BASE/pod_parking_sheets.json）")
    ap.add_argument("--rules", default=None, help="规则文件（默认按 项目04_工作 > 技能包 rules/pod_sheet_rules.json）")
    ap.add_argument("--project", default=None, help="项目名称（写入 project，决定疑点清单命名）")
    ap.add_argument("--list", action="store_true", help="打印逐张图幅归类表")
    ap.add_argument("--check", action="store_true", help="只体检：列出未归类文件与取图告警，有问题退出码 1，不写文件")
    ap.add_argument("--freeze", nargs="?", const="", default=None,
                    help="把规则表复制到项目工作目录（默认 $JG_BASE）生成项目专属 pod_sheet_rules.json 后按它归类")
    ap.add_argument("--force", action="store_true", help="配 --freeze 时覆盖已有项目规则表")
    a = ap.parse_args()

    base = base_dir()
    idx_path = os.path.abspath(a.index) if a.index else os.path.join(base, "dxf_pod", "_index.json")
    out_path = os.path.abspath(a.out) if a.out else os.path.join(base, "pod_parking_sheets.json")

    rules_file = a.rules
    if a.freeze is not None:
        dest_dir = os.path.abspath(a.freeze) if a.freeze else base
        os.makedirs(dest_dir, exist_ok=True)
        dest = os.path.join(dest_dir, "pod_sheet_rules.json")
        src = os.path.abspath(a.rules) if a.rules else RULES_FILE
        if os.path.abspath(src) == os.path.abspath(dest):
            print("规则表已在项目内：", dest)
        elif os.path.exists(dest) and not a.force:
            print("已存在项目规则表，沿用：", dest, "（加 --force 用技能包版本覆盖）")
        else:
            shutil.copy2(src, dest)
            print("已复制规则表 →", dest, "（改规则后重跑 jgcalc.py sheets）")
        rules_file = dest

    R = load_rules(rules_file, base)
    if not os.path.exists(idx_path):
        print("缺少图幅索引：", idx_path)
        print("先把图纸转成 DXF 放进 04_工作/dxf_pod/，再运行 python pod_index.py")
        sys.exit(2)
    idx = json.load(open(idx_path, encoding="utf-8"))
    project = resolve_project(a.project, base, out_path)
    cfg, warns = build_cfg(idx, R, project)
    rep = report(idx, cfg, warns)

    if not a.check:
        with open(out_path, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=1)
        print("规则：", R["_path"])
        print_table(cfg)
        print("已写出：", out_path)
    if a.check or a.list:
        print(f"规则：{R['_path']}（v{(R.get('meta') or {}).get('version', '?')}）｜图幅 {len(cfg['sheets'])} 张｜未归类 {len(rep['unmatched'])} 张")
        if rep["unmatched"]:
            print("未归类文件（请补 classify 规则，或在 defaults 里统一处理）：")
            for fn in rep["unmatched"]:
                print("  -", fn)
        for w in rep["warns"]:
            print("  [告警]", w)
        if a.list and not a.check:
            print_table(cfg)
    if a.check:
        sys.exit(0 if rep["ok"] else 1)


if __name__ == "__main__":
    main()
