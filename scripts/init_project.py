# -*- coding: utf-8 -*-
"""新项目脚手架：按规范建目录、写 project.json、按地区包生成项目答疑规则库。

用法：
    python init_project.py <项目目录> --name "项目名称" --region shanghai --baseline 2018-11-07 \
        [--location "上海市浦东新区"] [--seismic "7 度"] [--boq "GB 50500-2013 / GB 50856-2013"] \
        [--quota "..."] [--vat "10%"] [--from-pilot <样板工作目录>] [--force]

不带参数直接运行（且在终端里）会逐项询问。换地区先复制 rules/region_shanghai.json 改地区名与 standards。
"""
import os, sys, json, shutil, argparse, datetime

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import jgcommon as J          # noqa: E402
import resolve_rules as RR    # noqa: E402

PILOT_CORE = ["gc_boq_baseline.json", "gc_boq_profile.json", "cad_takeoff_region_pod_parking.json",
              "hvac_legend_map.json", "hvac_equip_schedule.json", "pod_parking_sheets.json"]

OWNER_TXT = """{name} · 机电算量项目目录
========================================
01_图纸/   放原始图纸（DWG/DXF）
02_清单/   放招标清单 / 报价表（.xls/.xlsx）
03_输出/   成果：答疑清单-{name}.xlsx/.html、疑点确认清单-{name}.xlsx/.html、对量表等
04_工作/   中间 JSON（清单基准、图幅归类规则 pod_sheet_rules.json、图幅配置 pod_parking_sheets.json、
           算量结果、项目答疑规则库 rfi_rules.json）
project.json  项目配置（基准日 / 地区 / 抗震 / 清单与定额口径）

常用命令（在项目目录下执行）：
  python <技能包>/scripts/jgcalc.py check                  # 环境自检
  python <技能包>/scripts/jgcalc.py survey 01_图纸/*.dwg    # DWG→DXF + 图纸普查
  python <技能包>/scripts/jgcalc.py boq 02_清单/招标清单.xls 02_清单/报价清单.xls
  python <技能包>/scripts/jgcalc.py sheets --check         # 图幅归类体检：列出未归类图纸（改 04_工作/pod_sheet_rules.json）
  python <技能包>/scripts/jgcalc.py sheets                 # 按项目规则表重建 pod_parking_sheets.json
  python <技能包>/scripts/jgcalc.py rfi                    # 生成答疑清单 → 03_输出/
  python <技能包>/scripts/jgcalc.py questions              # 生成疑点确认清单 → 03_输出/
  python <技能包>/scripts/jgcalc.py all                    # 按已有输入尽量一次跑完
  python <技能包>/scripts/jgcalc.py checkrules             # 规则库体检
"""


def ask(label, default=""):
    if not sys.stdin or not sys.stdin.isatty():
        return default
    s = input(f"{label}" + (f" [{default}]" if default else "") + "：").strip()
    return s or default


def main():
    ap = argparse.ArgumentParser(description="机电算量 · 新项目脚手架")
    ap.add_argument("target", nargs="?", default=None, help="项目目录（不存在会自动创建）")
    ap.add_argument("--name", default=None, help="项目名称（用于成果命名，如 某某广场）")
    ap.add_argument("--region", default=None, help="地区规则包 key（默认 shanghai）")
    ap.add_argument("--baseline", default=None, help="基准日 YYYY-MM-DD（招标/合同约定基准日）")
    ap.add_argument("--location", default=None, help="项目所在地（如 上海市浦东新区）")
    ap.add_argument("--seismic", default=None, help="抗震设防烈度（默认取地区包）")
    ap.add_argument("--boq", default=None, help="清单规范版本（默认取地区包）")
    ap.add_argument("--quota", default=None, help="定额版本（默认取地区包）")
    ap.add_argument("--vat", default=None, help="增值税税率说明（如 10%）")
    ap.add_argument("--from-pilot", default=None, help="从已有样板工作目录复制核心 JSON（demo/复用）")
    ap.add_argument("--force", action="store_true", help="覆盖已有 project.json")
    a = ap.parse_args()

    target = a.target or ask("项目目录", os.path.join(os.getcwd(), "新项目"))
    target = os.path.abspath(target)
    existing = os.path.exists(os.path.join(target, "project.json"))
    if existing and not a.force:
        print(f"已存在项目配置：{target}/project.json（如需重写加 --force）")
    region = a.region or ask("地区规则包 key", "shanghai")
    try:
        reg = RR.load_region(region)
    except FileNotFoundError as e:
        print(e); sys.exit(2)
    name = a.name or ask("项目名称", os.path.basename(target))
    baseline = a.baseline or ask("基准日（YYYY-MM-DD，招标/合同约定）", "")
    if not name or not baseline:
        print("缺少 --name 或 --baseline；示例：python init_project.py D:/项目/某某广场 --name 某某广场 --region shanghai --baseline 2025-06-01 --location 上海市浦东新区")
        sys.exit(2)
    RR.check_baseline_date(baseline)

    cfg = {
        "project": name,
        "region": region,
        "baseline_date": baseline,
        "baseline_basis": "招标/合同约定的基准日（project.json: baseline_date）",
        "location": a.location or ask("项目所在地", reg.get("region", "")),
        "seismic_intensity": a.seismic or reg.get("seismic_intensity", ""),
        "quota": a.quota or reg.get("quota", ""),
        "boq_standard": a.boq or reg.get("boq_standard", ""),
        "vat": a.vat or "",
        "paths": dict(J.DIRS),
        "jgcalc_version": J.VERSION,
        "created": datetime.date.today().isoformat(),
    }

    os.makedirs(target, exist_ok=True)
    for sub in J.DIRS.values():
        os.makedirs(os.path.join(target, sub), exist_ok=True)

    copied = []
    if a.from_pilot:
        src = os.path.abspath(a.from_pilot)
        work = os.path.join(target, J.DIRS["work"])
        for fn in PILOT_CORE:
            p = os.path.join(src, fn)
            if os.path.exists(p):
                shutil.copy2(p, os.path.join(work, fn))
                copied.append(fn)
        # 已有样板里如果带 dxf_pod 索引，也一并带上（体积大，按需）
        idx = os.path.join(src, "dxf_pod", "_index.json")
        if os.path.exists(idx):
            os.makedirs(os.path.join(work, "dxf_pod"), exist_ok=True)
            shutil.copy2(idx, os.path.join(work, "dxf_pod", "_index.json"))
            copied.append("dxf_pod/_index.json")
        # 样板图幅配置里的 project 改成新项目名（疑点清单命名取它）
        ps = os.path.join(work, "pod_parking_sheets.json")
        if os.path.exists(ps):
            try:
                d = json.load(open(ps, encoding="utf-8"))
                if d.get("project") != name:
                    d["project"] = name
                    json.dump(d, open(ps, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
            except Exception as e:
                print("  样板图幅配置改写 project 失败（可稍后重跑 jgcalc.py sheets）：", e)

    # 项目专属图幅归类规则（换项目改这张表即可，不改代码）；已存在则不覆盖
    work_dir = os.path.join(target, J.DIRS["work"])
    os.makedirs(work_dir, exist_ok=True)
    sheet_rules = os.path.join(work_dir, "pod_sheet_rules.json")
    if not os.path.exists(sheet_rules):
        shutil.copy2(os.path.join(J.RULES, "pod_sheet_rules.json"), sheet_rules)
        copied.append("pod_sheet_rules.json（图幅归类规则）")

    J.write_project(target, cfg)
    with open(os.path.join(target, "项目说明.txt"), "w", encoding="utf-8") as f:
        f.write(OWNER_TXT.format(name=name))

    rules_out = os.path.join(target, J.DIRS["work"], "rfi_rules.json")
    r = RR.resolve(cfg)
    with open(rules_out, "w", encoding="utf-8") as f:
        json.dump(r, f, ensure_ascii=False, indent=1)

    print(f"项目已初始化：{target}")
    print(f"  项目名称：{name}")
    print(f"  地区规则包：{region}（{reg.get('region','')}｜{cfg['quota']}）")
    print(f"  基准日：{baseline}｜所在地：{cfg['location']}｜抗震：{cfg['seismic_intensity']}")
    print(f"  项目规则库：{rules_out}（标准 {len(r['standards'])} 部 / 规则 {len(r['rules'])} 条）")
    print(f"  图幅归类规则：{sheet_rules}（图纸命名不同就改这张表，再跑 jgcalc.py sheets --check）")
    if copied:
        print("  已从样板复制：" + "、".join(copied))
    print("下一步：把图纸放进 01_图纸/、清单放进 02_清单/，然后运行 jgcalc.py all（或分步 survey / boq / rfi / questions）")


if __name__ == "__main__":
    main()
