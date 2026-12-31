# -*- coding: utf-8 -*-
"""机电 CAD 算量 · 统一入口（jgcalc）

用法：python jgcalc.py [-p 项目目录] <子命令> [参数...]

  check       环境自检（Python/依赖/dwg2dxf/模板）
  init        新建项目：目录 + project.json + 地区包解析出项目答疑规则库
  survey      图纸普查：DWG→DXF（LibreDWG）+ dxf_survey 输出实体/图层/块统计
  boq         清单解析：招标/报价 .xls → gc_boq_baseline.json（自动认表头、列映射可配置）
  sheets      图幅归类：规则表 rules/pod_sheet_rules.json + 图纸索引 → pod_parking_sheets.json（--check 只体检未归类文件）
  takeoff     自动算量（裙房/地库引擎：图幅配置 + 04_工作/dxf_pod/_index.json + 清单基准 → 算量 JSON）
  legend      暖通图例块库：learn 入库 / pending 列待认领 / show 查看
  rfi         答疑清单（按 project.json 的基准日 + 地区包 + 规则库生成）→ 03_输出/答疑清单-项目名.xlsx
  questions   疑点确认清单 → 03_输出/疑点确认清单-项目名.xlsx
  checkrules  规则库体检（标准引用、占位符、if_project、地区包一致性）
  all         按现有输入把能跑的步骤依次跑完
  selftest    跑技能包自测

项目目录结构：01_图纸 / 02_清单 / 03_输出 / 04_工作 / project.json（由 init 生成）
"""
import os, sys, json, argparse, shutil, glob

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import jgcommon as J          # noqa: E402
import resolve_rules as RR    # noqa: E402


def _env(cfg):
    return {"JG_BASE": cfg["_work"], "PYTHONIOENCODING": "utf-8"}


def cmd_check(a):
    import bootstrap
    sys.argv = ["bootstrap.py"] + (["--json"] if a.json else [])
    try:
        bootstrap.main()
    except SystemExit as e:
        return e.code or 0
    return 0


def cmd_init(a):
    import init_project
    argv = ["init_project.py", a.target or ""]
    for k in ("name", "region", "baseline", "location", "seismic", "boq", "quota", "vat", "from_pilot"):
        v = getattr(a, k, None)
        if v:
            argv += ["--" + k.replace("_", "-"), v]
    if a.force:
        argv.append("--force")
    sys.argv = argv
    try:
        init_project.main()
    except SystemExit as e:
        return e.code or 0
    return 0


def cmd_survey(a):
    cfg = J.load_project(a.project)
    dxf_dir = os.path.join(cfg["_work"], "dxf")
    sv_dir = os.path.join(cfg["_work"], "survey")
    os.makedirs(dxf_dir, exist_ok=True)
    os.makedirs(sv_dir, exist_ok=True)
    files = a.files or (glob.glob(os.path.join(cfg["_drawings"], "*.dwg")) + glob.glob(os.path.join(cfg["_drawings"], "*.dxf")))
    if not files:
        print("没找到图纸：把 .dwg/.dxf 放进", cfg["_drawings"], "，或在命令后直接给文件路径")
        return 2
    exe = J.find_dwg2dxf()
    done = 0
    for f in files:
        f = os.path.abspath(f)
        stem = os.path.splitext(os.path.basename(f))[0]
        dxf = os.path.join(dxf_dir, stem + ".dxf")
        if f.lower().endswith(".dwg"):
            if not exe:
                print("缺少 dwg2dxf 转换器，请先运行 jgcalc.py check"); return 2
            J.run([exe, "-y", "-o", dxf, f], check=True, capture=True)
        else:
            if os.path.abspath(f) != os.path.abspath(dxf):
                shutil.copy2(f, dxf)
        out = os.path.join(sv_dir, stem + ".survey.json")
        J.run(J.py_script("dxf_survey.py") + [dxf, "-o", out, "--top", str(a.top)], check=True, capture=True)
        done += 1
        print(f"  [survey] {os.path.basename(f)} → {os.path.relpath(dxf, cfg['_dir'])} / {os.path.relpath(out, cfg['_dir'])}")
    print(f"图纸普查完成：{done} 个文件 → {sv_dir}")
    return 0


def cmd_boq(a):
    cfg = J.load_project(a.project)
    files = [a.blank, a.priced] if a.blank else []
    if not files:
        cands = sorted(glob.glob(os.path.join(cfg["_boq"], "*.xls")) + glob.glob(os.path.join(cfg["_boq"], "*.xlsx")))
        if not cands:
            print("没找到清单：把 .xls/.xlsx 放进", cfg["_boq"]); return 2
        files = cands[:2]
    blank = os.path.abspath(files[0])
    priced = os.path.abspath(files[1]) if len(files) > 1 and files[1] else ""
    cmd = J.py_script("parse_gc_boq.py") + [blank, priced or "", cfg["_work"]]
    J.run(cmd, env={"PYTHONIOENCODING": "utf-8"})
    return 0


def cmd_sheets(a):
    cfg = J.load_project(a.project)
    work = cfg["_work"]
    idx = os.path.join(work, "dxf_pod", "_index.json")
    if not os.path.exists(idx):
        print("缺少图幅索引：", idx)
        print("先把图纸转成 DXF 放进 04_工作/dxf_pod/，再运行 pod_index.py（或在项目目录跑 jgcalc.py survey）")
        return 2
    args = J.py_script("sheet_classify.py") + ["--index", idx,
                                               "--out", os.path.join(work, "pod_parking_sheets.json"),
                                               "--project", cfg["project"]]
    if a.rules:
        args += ["--rules", a.rules]
    if a.freeze:
        args += ["--freeze", work] + (["--force"] if a.force else [])
    if a.list:
        args.append("--list")
    if a.check:
        args.append("--check")
    return J.run(args, env=_env(cfg), check=False).returncode


def cmd_takeoff(a):
    cfg = J.load_project(a.project)
    idx = os.path.join(cfg["_work"], "dxf_pod", "_index.json")
    if not os.path.exists(idx):
        print("缺少图幅索引：", idx)
        print("裙房/地库引擎需要先按项目出 dxf_pod 索引（dxf 放 04_工作/dxf_pod/ 后运行 pod_index.py）")
        return 2
    sheets_cfg = os.path.join(cfg["_work"], "pod_parking_sheets.json")
    need_build = True
    if os.path.exists(sheets_cfg):
        try:
            need_build = not json.load(open(sheets_cfg, encoding="utf-8")).get("takeoff")
        except Exception:
            need_build = True
    if need_build:
        rc = cmd_sheets(argparse.Namespace(project=cfg["_dir"], rules=None, freeze=False, force=False, list=False, check=False))
        if rc:
            return rc
    J.run(J.py_script("cad_takeoff_region.py"), env=_env(cfg))
    print("算量完成 →", os.path.join(cfg["_work"], "cad_takeoff_region_pod_parking.json"))
    return 0


def _resolve_project_rules(cfg):
    """按 project.json + 地区包生成（或刷新）项目规则库。"""
    r = RR.resolve(cfg)
    out = os.path.join(cfg["_work"], "rfi_rules.json")
    import json
    with open(out, "w", encoding="utf-8") as f:
        json.dump(r, f, ensure_ascii=False, indent=1)
    return out


def cmd_rfi(a):
    cfg = J.load_project(a.project)
    work = cfg["_work"]
    if not os.path.exists(os.path.join(work, "gc_boq_baseline.json")):
        print("缺少清单基准：先运行 jgcalc.py boq"); return 2
    if not os.path.exists(os.path.join(work, "cad_takeoff_region_pod_parking.json")):
        print("缺少算量结果：先运行 jgcalc.py takeoff（rfi 的 takeoff 触发器依赖它）"); return 2
    rules = _resolve_project_rules(cfg)
    base = J.doc_basename("rfi", cfg["project"])
    xlsx = os.path.join(cfg["_out"], base + ".xlsx")
    html = os.path.join(cfg["_out"], base + ".html")
    J.run(J.py_script("make_rfi_checklist.py") + [work, xlsx, html, rules], env={"PYTHONIOENCODING": "utf-8"})
    return 0


def cmd_questions(a):
    cfg = J.load_project(a.project)
    work = cfg["_work"]
    need = ["cad_takeoff_region_pod_parking.json", "gc_boq_baseline.json", "hvac_legend_map.json", "pod_parking_sheets.json"]
    miss = [n for n in need if not os.path.exists(os.path.join(work, n))]
    if miss:
        print("缺少输入 JSON：", "、".join(miss)); return 2
    base = J.doc_basename("questions", cfg["project"])
    xlsx = os.path.join(cfg["_out"], base + ".xlsx")
    html = os.path.join(cfg["_out"], base + ".html")
    J.run(J.py_script("make_open_questions.py") + [work, xlsx, html], env={"PYTHONIOENCODING": "utf-8"})
    return 0


def cmd_checkrules(a):
    cfg = J.load_project(a.project)
    rules = a.rules or os.path.join(cfg["_work"], "rfi_rules.json")
    if not os.path.exists(rules):
        rules = _resolve_project_rules(cfg)
    J.run(J.py_script("check_rules.py") + [rules, "--region", cfg.get("region") or "shanghai",
                                            "--project", os.path.join(cfg["_dir"], "project.json")])
    return 0


def cmd_legend(a):
    args = [x for x in [a.action, a.path] if x]
    J.run(J.py_script("hvac_legend_lib.py") + args)
    return 0


def cmd_selftest(a):
    p = J.run(J.py_script("selftest.py"), check=False)
    return p.returncode


def cmd_all(a):
    cfg = J.load_project(a.project)
    env = _env(cfg)
    print(f"== jgcalc all · {cfg['project']}（{cfg['_dir']}） ==")
    # 1 survey
    dwgs = glob.glob(os.path.join(cfg["_drawings"], "*.dwg")) + glob.glob(os.path.join(cfg["_drawings"], "*.dxf"))
    if dwgs:
        print("[1/5] 图纸普查")
        rc = cmd_survey(argparse.Namespace(project=cfg["_dir"], files=[], top=300))
        if rc:
            print("      survey 未完成（继续后续步骤）")
    else:
        print("[1/5] 图纸普查：01_图纸/ 为空，跳过")
    # 2 boq
    if os.path.exists(os.path.join(cfg["_work"], "gc_boq_baseline.json")):
        print("[2/5] 清单基准：04_工作 已有 gc_boq_baseline.json，跳过")
    else:
        xls = sorted(glob.glob(os.path.join(cfg["_boq"], "*.xls")) + glob.glob(os.path.join(cfg["_boq"], "*.xlsx")))
        if xls:
            print("[2/5] 清单解析")
            cmd_boq(argparse.Namespace(project=cfg["_dir"], blank=xls[0], priced=xls[1] if len(xls) > 1 else None))
        else:
            print("[2/5] 清单解析：02_清单/ 为空，跳过")
    # 3 takeoff
    if os.path.exists(os.path.join(cfg["_work"], "dxf_pod", "_index.json")):
        print("[3/5] 自动算量（裙房/地库引擎）")
        cmd_takeoff(argparse.Namespace(project=cfg["_dir"]))
    else:
        print("[3/5] 自动算量：无 04_工作/dxf_pod/_index.json，跳过（塔楼/其他工程请按 SKILL.md 第 4.5 步分专业引擎）")
    # 4 rfi / 5 questions
    if os.path.exists(os.path.join(cfg["_work"], "cad_takeoff_region_pod_parking.json")):
        print("[4/5] 答疑清单")
        cmd_rfi(argparse.Namespace(project=cfg["_dir"]))
        if os.path.exists(os.path.join(cfg["_work"], "hvac_legend_map.json")):
            print("[5/5] 疑点确认清单")
            cmd_questions(argparse.Namespace(project=cfg["_dir"]))
        else:
            print("[5/5] 疑点确认清单：缺 hvac_legend_map.json，跳过")
    else:
        print("[4/5][5/5] 缺算量结果，答疑清单/疑点确认清单暂不能生成")
    print("== 完成，成果在：", cfg["_out"])
    return 0


def build_parser():
    ap = argparse.ArgumentParser(prog="jgcalc.py", description="机电 CAD 算量 · 统一入口")
    ap.add_argument("-p", "--project", default=None, help="项目目录（默认从当前目录向上找 project.json）")
    sub = ap.add_subparsers(dest="cmd", required=True)

    s = sub.add_parser("check", help="环境自检"); s.add_argument("--json", action="store_true"); s.set_defaults(fn=cmd_check)

    s = sub.add_parser("init", help="新建项目")
    s.add_argument("target", nargs="?")
    for k in ("name", "region", "baseline", "location", "seismic", "boq", "quota", "vat"):
        s.add_argument("--" + k, default=None)
    s.add_argument("--from-pilot", default=None); s.add_argument("--force", action="store_true"); s.set_defaults(fn=cmd_init)

    s = sub.add_parser("survey", help="DWG→DXF + 图纸普查")
    s.add_argument("files", nargs="*"); s.add_argument("--top", type=int, default=300); s.set_defaults(fn=cmd_survey)

    s = sub.add_parser("boq", help="清单解析")
    s.add_argument("blank", nargs="?"); s.add_argument("priced", nargs="?"); s.set_defaults(fn=cmd_boq)

    s = sub.add_parser("sheets", help="图幅归类（规则表驱动）→ pod_parking_sheets.json")
    s.add_argument("--check", action="store_true", help="只体检：列未归类文件与取图告警，退出码 1=有问题，不写文件")
    s.add_argument("--list", action="store_true", help="打印逐张图幅归类表")
    s.add_argument("--freeze", action="store_true", help="把技能包规则表复制到项目 04_工作/pod_sheet_rules.json 后按它归类")
    s.add_argument("--force", action="store_true", help="配 --freeze 覆盖已有项目规则表")
    s.add_argument("--rules", default=None, help="指定规则文件")
    s.set_defaults(fn=cmd_sheets)

    s = sub.add_parser("takeoff", help="自动算量（裙房/地库引擎）"); s.set_defaults(fn=cmd_takeoff)
    s = sub.add_parser("rfi", help="答疑清单"); s.set_defaults(fn=cmd_rfi)
    s = sub.add_parser("questions", help="疑点确认清单"); s.set_defaults(fn=cmd_questions)

    s = sub.add_parser("checkrules", help="规则库体检"); s.add_argument("rules", nargs="?"); s.set_defaults(fn=cmd_checkrules)

    s = sub.add_parser("legend", help="暖通图例块库")
    s.add_argument("action", nargs="?", default="show", choices=["show", "learn", "pending"])
    s.add_argument("path", nargs="?"); s.set_defaults(fn=cmd_legend)

    s = sub.add_parser("selftest", help="技能包自测"); s.set_defaults(fn=cmd_selftest)
    s = sub.add_parser("all", help="按现有输入一次跑完"); s.set_defaults(fn=cmd_all)
    return ap


def main():
    ap = build_parser()
    a = ap.parse_args()
    try:
        rc = a.fn(a)
    except RuntimeError as e:
        print("失败：", str(e)[:1200]); rc = 1
    sys.exit(rc or 0)


if __name__ == "__main__":
    main()
