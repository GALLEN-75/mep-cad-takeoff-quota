# -*- coding: utf-8 -*-
"""把「项目配置 project.json + 地区规则包 rules/region_<地区>.json」解析成该项目的答疑规则库。

用法：
    python resolve_rules.py <project.json> [-o 输出json]
    python resolve_rules.py --region shanghai --name 项目名 --baseline 2018-11-07 --location 上海市浦东新区

输出 JSON 与 make_rfi_checklist.py 直接兼容（meta + standards + rules）。
- 地区包提供：定额版本、清单规范、抗震、税率时点、地方说明、标准清单（standards）。
- 项目配置提供：project、baseline_date、location、seismic_intensity、vat、boq_standard、quota（可覆盖地区默认）。
- 规则本体（rules）取 rules/rfi_rules.json；带 if_project 的规则仅在项目名与 if_project 相同时触发。
"""
import os, sys, json, argparse, datetime

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.dirname(HERE)
RULES = os.path.join(SKILL, "rules")
REGIONS = RULES  # 地区包命名：region_<地区>.json（扁平存放，压缩包最多两级目录）


def _region_files():
    return sorted(f for f in os.listdir(REGIONS) if f.startswith("region_") and f.endswith(".json"))


def load_region(key):
    if not key:
        key = "shanghai"
    k = str(key).strip()
    cands = [k, k.lower(), k.replace("市", "")]
    for c in cands:
        p = os.path.join(REGIONS, "region_" + c + ".json")
        if os.path.exists(p):
            return json.load(open(p, encoding="utf-8"))
    # 按 aliases 匹配
    for fn in _region_files():
        d = json.load(open(os.path.join(REGIONS, fn), encoding="utf-8"))
        if k in (d.get("aliases") or []) or k == d.get("region"):
            return d
    raise FileNotFoundError(f"未找到地区规则包：{k}（现有：{', '.join(x[:-5] for x in _region_files())}）；可在 rules/ 下新增 region_<地区>.json（如 region_shanghai.json）")


def check_baseline_date(s):
    try:
        datetime.date.fromisoformat(str(s))
    except Exception:
        raise ValueError(f"基准日格式应为 YYYY-MM-DD，收到：{s!r}")


def resolve(cfg, base_rules_path=None):
    """cfg: dict（project.json 内容）；返回解析后的规则库 dict。"""
    base_rules_path = base_rules_path or os.path.join(RULES, "rfi_rules.json")
    base = json.load(open(base_rules_path, encoding="utf-8"))
    reg = load_region(cfg.get("region") or "shanghai")
    meta = dict(base.get("meta") or {})

    project = (cfg.get("project") or "").strip()
    if not project:
        raise ValueError("project.json 缺少 project（项目名称）")
    baseline = str(cfg.get("baseline_date") or "").strip()
    if not baseline:
        raise ValueError("project.json 缺少 baseline_date（基准日，YYYY-MM-DD）")
    check_baseline_date(baseline)

    meta["project"] = project
    meta["baseline_date"] = baseline
    meta["baseline_basis"] = cfg.get("baseline_basis") or "项目招标/合同约定的基准日（project.json: baseline_date）"
    meta["location"] = cfg.get("location") or reg.get("region") or ""
    meta["seismic_intensity"] = cfg.get("seismic_intensity") or reg.get("seismic_intensity") or ""
    meta["quota"] = cfg.get("quota") or reg.get("quota") or ""
    meta["boq_standard"] = cfg.get("boq_standard") or reg.get("boq_standard") or ""
    meta["region"] = reg.get("region") or cfg.get("region") or ""
    meta["vat_note"] = cfg.get("vat") or ""
    meta["region_notes"] = reg.get("vat_notes", []) + reg.get("local_notes", [])
    meta["naming"] = "答疑清单-（项目名称）.xlsx / .html；项目名称取 meta.project，脚本自动生成文件名与页头标题"
    meta["resolved_at"] = datetime.date.today().isoformat()
    meta["resolved_from"] = {"region_pack": f"rules/region_{cfg.get('region') or 'shanghai'}.json",
                             "rules": "rules/rfi_rules.json"}

    standards = reg.get("standards") or base.get("standards") or []
    if not standards:
        raise ValueError("地区规则包与 rfi_rules.json 均未提供 standards")
    # 时点判定（供 check_rules / 报告复用；make_rfi_checklist 仍自行计算）
    bd = datetime.date.fromisoformat(baseline)
    std_out = []
    for s in standards:
        s2 = dict(s)
        try:
            d = datetime.date.fromisoformat(s["impl"])
            s2["days_from_baseline"] = (d - bd).days
            s2["state_at_baseline"] = "已实施" if d <= bd else "未实施"
        except Exception:
            s2["days_from_baseline"] = None
            s2["state_at_baseline"] = "未知"
        std_out.append(s2)

    return {"meta": meta, "standards": std_out, "rules": base.get("rules") or []}


def main():
    ap = argparse.ArgumentParser(description="项目配置 + 地区规则包 → 项目答疑规则库")
    ap.add_argument("project_json", nargs="?", help="project.json 路径")
    ap.add_argument("--region", default=None)
    ap.add_argument("--name", default=None)
    ap.add_argument("--baseline", default=None)
    ap.add_argument("--location", default=None)
    ap.add_argument("--seismic", default=None)
    ap.add_argument("--boq", default=None)
    ap.add_argument("--quota", default=None)
    ap.add_argument("-o", "--out", default=None)
    a = ap.parse_args()
    if a.project_json:
        cfg = json.load(open(a.project_json, encoding="utf-8"))
    else:
        cfg = {}
    for k, v in [("region", a.region), ("project", a.name), ("baseline_date", a.baseline),
                 ("location", a.location), ("seismic_intensity", a.seismic), ("boq_standard", a.boq), ("quota", a.quota)]:
        if v:
            cfg[k] = v
    out = resolve(cfg)
    if a.out:
        os.makedirs(os.path.dirname(os.path.abspath(a.out)), exist_ok=True)
        json.dump(out, open(a.out, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        print("saved", a.out, "| rules", len(out["rules"]), "| standards", len(out["standards"]))
    else:
        json.dump(out, sys.stdout, ensure_ascii=False, indent=1)


if __name__ == "__main__":
    main()
