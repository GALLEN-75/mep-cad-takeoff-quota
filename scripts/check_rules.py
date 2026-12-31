# -*- coding: utf-8 -*-
"""规则库体检：检查 rfi_rules.json / project.json / 地区包 是否自洽、换项目后有没有漏改。

用法：
    python check_rules.py [rules.json] [--region shanghai] [--project project.json] [--json]

检查内容（错误=E 使退出码为 1；警告=W 不阻断）：
  E1 规则 id 唯一；E2 必填字段齐全；E3 规则引用的标准号在 standards 中；
  E4 触发类型合法（8 种）；E5 占位符可被触发器提供；E6 if_project 非空且与项目名不一致（提示不会触发，W）；
  E7 规则文案写死了具体项目名却未用 if_project 限定（换项目后会残留；占位项目名不检查，E）；
  E8 地区包与模板标准清单不一致（W）；E9 基准日/地区缺失（E）；E10 静态规则缺 fact（E）。
"""
import os, sys, re, json, argparse, collections

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.dirname(HERE)
RULES = os.path.join(SKILL, "rules")
sys.path.insert(0, HERE)
import resolve_rules as RR  # noqa: E402

TRIGGER_TYPES = {"kw", "kw_absent", "kw_both", "unit_issue", "brand_jiagong", "disc_scope_lack", "takeoff", "static"}
REQ_RULE = ["id", "cat", "disc", "stds", "std_note", "trigger", "question", "impact", "advice", "title"]
# 各触发器能提供的占位符（模板里只能引用这些）
FIXED = {"n", "q", "bld", "ex", "u", "emin", "emax", "qs", "cs", "n2", "q2", "ex2", "u2", "bld2", "n3", "q3", "ex3", "u3"}
# 占位项目名：出现这些值时不算「写死具体项目名」
PLACEHOLDER_PROJECTS = {"", "（项目名称）", "项目名称", "（项目）", "项目", "某某项目"}


def check(path_rules, region_key=None, project_path=None):
    E, W = [], []
    R = json.load(open(path_rules, encoding="utf-8"))
    meta = R.get("meta") or {}
    stds = R.get("standards") or []
    rules = R.get("rules") or []
    std_ids = {s.get("no") for s in stds}
    project = meta.get("project") or ""
    if project_path and os.path.exists(project_path):
        cfg = json.load(open(project_path, encoding="utf-8"))
        project = cfg.get("project") or project
        if not cfg.get("baseline_date"):
            E.append("project.json 缺少 baseline_date")
        if not cfg.get("region"):
            E.append("project.json 缺少 region")
    if not project:
        E.append("meta.project 为空（成果命名与 if_project 都依赖它）")
    if not meta.get("baseline_date"):
        E.append("meta.baseline_date 为空")
    if not meta.get("location"):
        W.append("meta.location 为空")
    # 文案里不允许写死的项目名：当前项目名（非占位时）+ 可选的 forbidden_names
    hard_names = set()
    if project and project not in PLACEHOLDER_PROJECTS:
        hard_names.add(project)
    for n in (meta.get("forbidden_names") or []):
        if n:
            hard_names.add(n)

    # standards
    if not stds:
        E.append("standards 为空")
    seen_no = set()
    for s in stds:
        for k in ("no", "name", "cat", "impl", "verified"):
            if not s.get(k):
                E.append(f"标准 {s.get('no','?')} 缺字段 {k}")
        if s.get("no") in seen_no:
            E.append(f"标准编号重复：{s.get('no')}")
        seen_no.add(s.get("no"))
        try:
            import datetime
            datetime.date.fromisoformat(s.get("impl", ""))
        except Exception:
            E.append(f"标准 {s.get('no','?')} 实施日期格式错：{s.get('impl')}")
        if s.get("verified") != "已核":
            W.append(f"标准 {s.get('no','?')} 核验状态为「{s.get('verified')}」（发函前应对原文）")

    # rules
    ids = [r.get("id") for r in rules]
    dup = [k for k, v in collections.Counter(ids).items() if v > 1]
    if dup:
        E.append(f"规则编号重复：{dup}")
    cats = collections.Counter()
    for r in rules:
        rid = r.get("id", "?")
        for k in REQ_RULE:
            if k not in r or r[k] in (None, "", []):
                E.append(f"{rid} 缺字段 {k}")
        t = r.get("trigger") or {}
        ty = t.get("type")
        if ty not in TRIGGER_TYPES:
            E.append(f"{rid} 触发类型非法：{ty}")
        for s in (r.get("stds") or []):
            if s not in std_ids:
                E.append(f"{rid} 引用标准 {s} 不在 standards 中")
        if ty == "static":
            if not r.get("fact"):
                E.append(f"{rid} static 规则必须有 fact（数字需有出处）")
            ip = t.get("if_project")
            if ip and ip != project:
                W.append(f"{rid} 是项目专属规则（if_project={ip!r}），当前项目 {project!r} 不会触发")
        cats[r.get("cat", "?")] += 1
        txt = (r.get("title") or "") + (r.get("question") or "") + (r.get("impact") or "") + (r.get("advice") or "")
        hit = [n for n in hard_names if n in txt]
        if hit and t.get("if_project") != project:
            E.append(f"{rid} 文案写死了项目名「{hit[0]}」，但未用 if_project 限定（换项目后会残留）")
        # 占位符：按触发器能提供的字段校验
        allowed = set(FIXED)
        if t.get("sub"):
            keys = list(t["sub"].keys()) if isinstance(t["sub"], dict) else list(t["sub"])
            allowed |= {f"sub_{k}_{s}" for k in keys for s in ("n", "q", "ex", "u")}
            allowed |= {"rest_n", "rest_q", "rest_u", "rest_ex"}
        if t.get("ctx"):
            allowed |= {"n2", "q2", "ex2", "u2"}
        if ty == "takeoff":
            allowed |= {"n", "qs", "cs", "ex", "emin", "emax"}
        if ty == "brand_jiagong":
            allowed |= {"n", "q", "bld", "ex", "u"}
        for fld in ("question", "title", "fact"):
            tpl = r.get(fld) or ""
            if ty == "static" and fld == "fact":
                continue  # static 的 fact 是写好的证据文字，不渲染
            for ph in re.findall(r"\{([a-z0-9_]+)\}", tpl):
                if ph not in allowed:
                    E.append(f"{rid} {fld} 占位符 {{{ph}}} 未在触发器可提供范围内")

    # 地区包同步
    rk = region_key or meta.get("region") or "shanghai"
    try:
        reg = RR.load_region(rk)
        rstd = {s["no"]: s for s in reg.get("standards", [])}
        for s in stds:
            if s["no"] not in rstd:
                W.append(f"地区包 {rk} 无标准 {s['no']}")
            else:
                if rstd[s["no"]].get("impl") != s.get("impl"):
                    W.append(f"地区包与规则库 {s['no']} 实施日期不一致：{rstd[s['no']].get('impl')} vs {s.get('impl')}")
        for no in rstd:
            if no not in std_ids:
                W.append(f"地区包有、规则库无的标准：{no}")
    except Exception as e:
        W.append(f"地区包读取失败：{e}")

    return {"ok": not E, "errors": E, "warnings": W,
            "summary": {"project": project, "rules": len(rules), "standards": len(stds), "by_cat": dict(cats)}}


def main():
    ap = argparse.ArgumentParser(description="规则库体检")
    ap.add_argument("rules", nargs="?", default=os.path.join(RULES, "rfi_rules.json"))
    ap.add_argument("--region", default=None)
    ap.add_argument("--project", default=None)
    ap.add_argument("--json", action="store_true")
    a = ap.parse_args()
    res = check(a.rules, a.region, a.project)
    if a.json:
        print(json.dumps(res, ensure_ascii=False, indent=1))
    else:
        s = res["summary"]
        print(f"规则库体检：{a.rules}")
        print(f"  项目：{s['project']}｜规则 {s['rules']} 条｜标准 {s['standards']} 部｜分类 {s['by_cat']}")
        print(f"  错误 {len(res['errors'])} 条｜警告 {len(res['warnings'])} 条")
        for e in res["errors"]:
            print("  [E]", e)
        for w in res["warnings"]:
            print("  [W]", w)
        print("结论：通过" if res["ok"] else "结论：不通过，请先修复错误项")
    sys.exit(0 if res["ok"] else 1)


if __name__ == "__main__":
    main()
