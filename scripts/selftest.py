# -*- coding: utf-8 -*-
"""技能包自测：结构类检查（总是跑）+ 样板数据回归（样板目录在时跑）。

用法：
    python selftest.py [--pilot 样板工作目录] [--no-data]

退出码 0 = 全部通过；1 = 有失败项。改脚本 / 改规则后先跑这个。
"""
import os, sys, io, json, glob, tempfile, shutil, argparse, subprocess, re, ast

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.dirname(HERE)
sys.path.insert(0, HERE)
import jgcommon as J          # noqa: E402
import resolve_rules as RR    # noqa: E402
import check_rules as CR      # noqa: E402

PILOT = J.default_base()
RESULTS = []


def check(name, fn):
    try:
        detail = fn()
        RESULTS.append((True, name, detail or ""))
    except AssertionError as e:
        RESULTS.append((False, name, str(e) or "断言失败"))
    except Exception as e:
        RESULTS.append((False, name, f"{type(e).__name__}: {e}"))


def eq(a, b, what=""):
    assert a == b, f"{what} 期望 {b!r}，实际 {a!r}"


# ---------------------------------------------------------------- 结构类
def t_compile():
    bad = []
    for p in sorted(glob.glob(os.path.join(HERE, "*.py"))):
        try:
            ast.parse(io.open(p, encoding="utf-8").read())
        except SyntaxError as e:
            bad.append(f"{os.path.basename(p)}:{e.lineno}")
    eq(bad, [], "语法错误文件")
    return f"{len(glob.glob(os.path.join(HERE, '*.py')))} 个脚本"


def t_rules():
    R = json.load(open(os.path.join(J.RULES, "rfi_rules.json"), encoding="utf-8"))
    eq(len(R["rules"]), 24, "规则条数")
    eq(len(R["standards"]), 20, "标准数")
    res = CR.check(os.path.join(J.RULES, "rfi_rules.json"))
    eq(res["errors"], [], "规则体检错误")
    res2 = CR.check(os.path.join(J.RULES, "rfi_rules.json"))
    assert res2["summary"]["by_cat"] == {"计量规则口径": 11, "设计规范符合性": 2, "清单列项与范围": 4, "图纸矛盾与数量口径": 7}, res2["summary"]["by_cat"]
    return "24 条 / 20 部标准 / 0 错误"


def t_rules_negative():
    """反例：故意引用不存在的标准，体检必须报错。"""
    R = json.load(open(os.path.join(J.RULES, "rfi_rules.json"), encoding="utf-8"))
    R["rules"][0]["stds"] = ["GB 99999-2099"]
    tmp = os.path.join(tempfile.mkdtemp(), "bad_rules.json")
    json.dump(R, open(tmp, "w", encoding="utf-8"), ensure_ascii=False)
    res = CR.check(tmp)
    shutil.rmtree(os.path.dirname(tmp), ignore_errors=True)
    assert res["errors"], "体检未发现错误引用"
    # 反例：规则文案写死项目名却未用 if_project 限定，必须报错
    R2 = json.load(open(os.path.join(J.RULES, "rfi_rules.json"), encoding="utf-8"))
    R2["meta"]["project"] = "某广场"
    R2["rules"][0]["question"] = (R2["rules"][0].get("question") or "") + "（某广场专项）"
    R2["rules"][0]["trigger"].pop("if_project", None)
    tmp2 = os.path.join(tempfile.mkdtemp(), "bad_rules2.json")
    json.dump(R2, open(tmp2, "w", encoding="utf-8"), ensure_ascii=False)
    res2 = CR.check(tmp2)
    shutil.rmtree(os.path.dirname(tmp2), ignore_errors=True)
    assert any("某广场" in e for e in res2["errors"]), "体检未发现写死的项目名"
    return "能拦住错误标准引用 / 写死项目名"


def t_region():
    reg = RR.load_region("shanghai")
    eq(len(reg["standards"]), 20, "上海包标准数")
    R = json.load(open(os.path.join(J.RULES, "rfi_rules.json"), encoding="utf-8"))
    a = {s["no"]: s["impl"] for s in reg["standards"]}
    b = {s["no"]: s["impl"] for s in R["standards"]}
    eq(a, b, "地区包与规则库 standards 不一致")
    for d in glob.glob(os.path.join(J.REGIONS, "region_*.json")):
        reg2 = json.load(open(d, encoding="utf-8"))
        for k in ("region", "quota", "boq_standard", "seismic_intensity", "standards"):
            assert reg2.get(k), f"{os.path.basename(d)} 缺 {k}"
    return "上海包与 rfi_rules 标准一致（20 部）"


def t_boqmap():
    m = json.load(open(os.path.join(J.RULES, "boq_column_map.json"), encoding="utf-8"))
    for role in ("seq", "name", "unit", "qty", "price", "amount"):
        assert m["columns"].get(role), f"列映射缺 {role}"
    assert m.get("disciplines"), "缺专业行对照"
    return f"{len(m['columns'])} 组列映射 / {len(m['disciplines'])} 个专业"


def t_legendlib():
    lib = json.load(open(os.path.join(J.RULES, "hvac_legend_blocks.json"), encoding="utf-8"))
    eq(len(lib["blocks"]), 15, "块库数")
    eq(len(lib["codes"]), 29, "风口代号数")
    eq(len(lib["damper_codes"]), 13, "风阀功能代号数")
    assert "HFSX" in lib["ignored"] and "fkdh" in lib["ignored"], "忽略块缺失"
    assert lib["blocks"]["H-DTDFFS-12"]["code"] == "SD", "旋流风口块映射丢了"
    return "15 块 / 29 代号 / 13 风阀代号"


def t_misc():
    for fn in ("疑点确认清单-（项目名称）.xlsx", "答疑清单-（项目名称）.xlsx"):
        assert os.path.exists(os.path.join(J.TEMPLATES, fn)), f"模板缺失：{fn}"
    for fn in ("README.md", "requirements.txt"):
        assert os.path.exists(os.path.join(SKILL, fn)), f"技能包缺 {fn}"
    has_exe = os.path.exists(os.path.join(SKILL, "bin", "dwg2dxf.exe"))
    # 平台约束：技能包仅支持两级目录（根目录/二级目录/文件），技能包内文件相对层级不得超过 2
    deep = []
    for dp, dn, fn in os.walk(SKILL):
        dn[:] = [d for d in dn if d != "__pycache__"]
        for f in fn:
            if f.endswith(".pyc"):
                continue
            rel = os.path.relpath(os.path.join(dp, f), SKILL)
            if len(rel.replace("\\", "/").split("/")) > 2:
                deep.append(rel)
    assert not deep, "目录层级超过两级：" + "、".join(deep[:5])
    eq(J.doc_basename("rfi", "某某广场"), "答疑清单-某某广场")
    eq(J.doc_basename("questions", "某某广场（一标段）"), "疑点确认清单-某某广场（一标段）")
    return "模板 / README / 转换器 / 命名规则 / 目录层级" + ("" if has_exe else "（精简包：无 dwg2dxf，需另配或设 JG_DWG2DXF）")


def t_resolve():
    cfg = {"project": "测试项目（一标段）", "region": "shanghai", "baseline_date": "2018-11-07", "location": "上海市浦东新区"}
    r = RR.resolve(cfg)
    eq(r["meta"]["project"], "测试项目（一标段）")
    eq(r["meta"]["quota"], "上海市安装工程预算定额 SH02-31-2016")
    stat = {s["no"]: s["state_at_baseline"] for s in r["standards"]}
    eq(stat["GB 50500-2013"], "已实施")
    eq(stat["GB 51309-2018"], "未实施")
    eq(stat["GB/T 50856-2024"], "未实施")
    return "基准日 2018-11-07 时点判定正确"


def t_bootstrap():
    import bootstrap
    res = bootstrap.run_all()
    soft = [r["title"] for r in res if not r["ok"] and "DWG→DXF" in r["title"]]
    bad = [r["title"] + "：" + r["detail"] for r in res
           if not r["ok"] and r["critical"] and "DWG→DXF" not in r["title"]]
    eq(bad, [], "环境关键项")
    return f"{len(res)} 项通过" + ("（DWG 转换器未装，仅影响 DWG→DXF）" if soft else "")


def t_sheetrules():
    """图幅归类规则表结构：规则可校验、算量取图段完整、优先级（项目内 > 技能包）。"""
    import sheet_classify as SC
    R = SC.load_rules()
    eq(len(R["classify"]), 29, "归类规则条数")
    eq(sorted(R["takeoff"]["buildings"]), ["1#裙房地上", "地库"], "算量单体")
    for b, bc in R["takeoff"]["buildings"].items():
        for g in ("照明", "电力", "给排水", "暖通"):
            assert g in bc["groups"], f"{b} 缺取图组 {g}"
    # 反例：占位符超出捕获组必须报错
    raw = json.load(open(R["_path"], encoding="utf-8"))
    bad = json.loads(json.dumps(raw))
    bad["classify"] = [{"id": "X-01", "when": {"starts": "A"}, "building": "A", "role": "照明", "floor_zone": "{1}"}]
    assert SC.validate(bad), "占位符超捕获组未报错"
    bad2 = json.loads(json.dumps(bad))
    bad2["classify"] = [{"id": "X-01", "when": {"bogus": "A"}, "building": "A", "role": "照明", "floor_zone": "-"}]
    assert SC.validate(bad2), "未知 when 条件未报错"
    # 项目内规则表优先于技能包
    tmp = tempfile.mkdtemp()
    R2 = json.loads(json.dumps(raw))
    R2["meta"]["version"] = "test-project"
    json.dump(R2, open(os.path.join(tmp, "pod_sheet_rules.json"), "w", encoding="utf-8"), ensure_ascii=False)
    got = SC.load_rules(None, base=tmp)
    eq(got["meta"]["version"], "test-project", "项目内规则表优先级")
    eq(os.path.dirname(got["_path"]), tmp, "规则文件路径")
    shutil.rmtree(tmp, ignore_errors=True)
    return f"{len(R['classify'])} 条规则 / 2 个算量单体 / 校验反例可拦 / 项目内规则优先"


def t_sheetrules_new():
    """新项目换一套图纸命名：只改规则表（不改代码）即可归类 + 展开取图清单。"""
    import sheet_classify as SC
    R = {"meta": {"version": "t", "defaults": {"building": "其他", "role": "其他", "floor_zone": "-"}},
         "classify": [
             {"id": "N-01", "when": {"regex": r"^A座-(\d+F)-照明\.dxf$"}, "building": "A座", "role": "照明", "floor_zone": "{1}"},
             {"id": "N-02", "when": {"starts": "A座-", "ends": "电力.dxf"}, "building": "A座", "role": "电力",
              "floor_zone": "{1}", "floor_from": r"-(\d+F)-电力"},
         ],
         "takeoff": {"rule": "逐层出图 F=1", "replication_factor": 1.0, "legend_role": "照明",
                     "buildings": {"A座": {"legend_n": 6, "groups": {"照明": {"role": "照明"}, "电力": {"role": "电力"}}}},
                     "used_roles": {"A座": ["照明"]}, "legend_placeholders": {}}}
    tmp = tempfile.mkdtemp()
    rp = os.path.join(tmp, "pod_sheet_rules.json")
    json.dump(R, open(rp, "w", encoding="utf-8"), ensure_ascii=False)
    RL = SC.load_rules(rp)
    ent = lambda n: {"entities": n, "blocks": {"B": n}, "texts": {"t": 1}, "bbox": [0, 0, 1, 1], "sec": 0.1}
    idx = {"A座-1F-照明.dxf": ent(10), "A座-2F-照明.dxf": ent(12), "A座-1F-电力.dxf": ent(7),
           "A座-2F-电力.dxf": ent(8), "总图.dxf": ent(3)}
    cfg, warns = SC.build_cfg(idx, RL, project="测试广场")
    eq(cfg["project"], "测试广场")
    eq([s for s in cfg["sheets"] if s["building"] == "A座"][0]["floor_zone"], "1F")
    eq([s for s in cfg["sheets"] if s["file"] == "A座-2F-电力.dxf"][0]["floor_zone"], "2F")
    eq(sorted(s["used"] for s in cfg["sheets"] if s["building"] == "A座"), [False, False, True, True])
    eq([s["legend_placeholder"] for s in cfg["sheets"] if s["file"].endswith("照明.dxf")], [6, 6])
    eq(cfg["takeoff"]["A座"]["照明"], ["A座-1F-照明.dxf", "A座-2F-照明.dxf"])
    eq(cfg["takeoff"]["A座"]["电力"], ["A座-1F-电力.dxf", "A座-2F-电力.dxf"])
    eq(cfg["takeoff"]["A座"]["legend_n"], 6)
    rep = SC.report(idx, cfg, warns)
    eq(rep["unmatched"], ["总图.dxf"])
    eq(rep["ok"], False, "未归类应判不通过")
    shutil.rmtree(tmp, ignore_errors=True)
    return "新命名 A座-1F-照明 / 2F 取组 / 图例 6 / 未归类 总图.dxf 被列出"


def t_init_project():
    tmp = tempfile.mkdtemp()
    proj = os.path.join(tmp, "某广场")
    _run(J.py_script("init_project.py") + [proj, "--name", "某广场", "--region", "shanghai",
                                           "--baseline", "2025-06-01", "--location", "上海市浦东新区"])
    assert os.path.exists(os.path.join(proj, "project.json")), "project.json 未生成"
    for d in J.DIRS.values():
        assert os.path.isdir(os.path.join(proj, d)), f"{d} 未生成"
    r = json.load(open(os.path.join(proj, "04_工作", "rfi_rules.json"), encoding="utf-8"))
    eq(r["meta"]["project"], "某广场")
    assert os.path.exists(os.path.join(proj, "04_工作", "pod_sheet_rules.json")), "项目图幅归类规则未复制"
    eq(r["meta"]["baseline_date"], "2025-06-01")
    eq(len(r["standards"]), 20)
    eq(len(r["rules"]), 24)
    # 新基准日下 2024 版国标应判「已实施」（2025-06-01 晚于 2025-09-01？否 → 未实施）
    stat = {s["no"]: s["state_at_baseline"] for s in r["standards"]}
    eq(stat["GB/T 50856-2024"], "未实施")
    # 规则体检对项目规则库应通过
    res = CR.check(os.path.join(proj, "04_工作", "rfi_rules.json"), None, os.path.join(proj, "project.json"))
    eq(res["errors"], [], "新项目规则库体检错误")
    shutil.rmtree(tmp, ignore_errors=True)
    return "建目录 / project.json / 项目规则库 / 体检通过"


# ---------------------------------------------------------------- 样板数据回归
def t_pilot_boq():
    d = json.load(open(os.path.join(PILOT, "gc_boq_baseline.json"), encoding="utf-8"))
    eq(len(d["items"]), 2531, "清单条数")
    eq(sum(1 for i in d["items"] if i["building"] == "1#裙房地上"), 1185, "裙房条数")
    eq(sum(1 for i in d["items"] if i["building"] == "地库"), 957, "地库条数")
    total = round(sum((i.get("amount_ex_tax") or 0) for i in d["items"]), 2)
    eq(total, 50778248.52, "不含税合价")
    return "2531 条 / 含税 55,855,384.31"


def t_pilot_takeoff():
    r = json.load(open(os.path.join(PILOT, "cad_takeoff_region_pod_parking.json"), encoding="utf-8"))
    s = r["summary"]
    eq(s["1#裙房地上"]["total"], 1185); eq(s["1#裙房地上"]["computed"], 339)
    eq(s["地库"]["total"], 957); eq(s["地库"]["computed"], 252)
    return "裙房 339/1185 + 地库 252/957 = 591"


def t_pilot_sheets():
    """样板 55 张图幅：规则表归类结果与已交付 pod_parking_sheets.json 逐字段一致，取图清单一致。"""
    import sheet_classify as SC
    R = SC.load_rules()
    idx = json.load(open(os.path.join(PILOT, "dxf_pod", "_index.json"), encoding="utf-8"))
    old = json.load(open(os.path.join(PILOT, "pod_parking_sheets.json"), encoding="utf-8"))
    cfg, warns = SC.build_cfg(idx, R, project=old["project"])
    eq(warns, [], "取图告警")
    eq(len(cfg["sheets"]), 55, "图幅数")
    om = {s["file"]: s for s in old["sheets"]}
    bad = []
    for s in cfg["sheets"]:
        o = om.get(s["file"])
        if not o:
            bad.append("多余 " + s["file"]); continue
        for k in ("building", "role", "floor_zone", "replication_factor", "legend_placeholder", "used", "entities"):
            if s[k] != o[k]:
                bad.append(f"{s['file']} {k}: {o[k]!r}→{s[k]!r}")
    eq(bad[:5], [], "与已交付图幅配置不一致")
    eq(cfg["takeoff"], old["takeoff"], "takeoff 取图段")
    eq(cfg["legend_placeholders"], old["legend_placeholders"], "图例占位说明")
    eq(sum(1 for s in cfg["sheets"] if s["used"]), 12, "入算图幅")
    tk = cfg["takeoff"]
    return "55 张逐字段一致；取图 " + "、".join(
        f"{b} 照明{len(tk[b]['照明'])}+电力{len(tk[b]['电力'])}+给排水{len(tk[b]['给排水'])}+暖通{len(tk[b]['暖通'])}" for b in tk)


def _run(argv, env=None):
    e = dict(os.environ); e.update(env or {})
    p = subprocess.run(argv, capture_output=True, text=True, encoding="utf-8", errors="replace", env=e)
    assert p.returncode == 0, (p.stdout or "")[-400:] + (p.stderr or "")[-400:]
    return p.stdout


def t_pilot_rfi():
    tmp = tempfile.mkdtemp()
    xlsx, html = os.path.join(tmp, "rfi.xlsx"), os.path.join(tmp, "rfi.html")
    rules = os.path.join(tmp, "rules.json")
    cfg = {"project": "测试广场", "region": "shanghai", "baseline_date": "2018-11-07", "location": "上海市浦东新区"}
    json.dump(RR.resolve(cfg), open(rules, "w", encoding="utf-8"), ensure_ascii=False)
    _run(J.py_script("make_rfi_checklist.py") + [PILOT, xlsx, html, rules])
    from openpyxl import load_workbook
    wb = load_workbook(xlsx, read_only=True)
    ws = wb["01_答疑清单"]
    ids = [c[0].value for c in ws.iter_rows(min_row=1, max_col=1) if str(c[0].value or "").startswith("DY-")]
    eq(len(ids), 24, "答疑条数")
    h = io.open(html, encoding="utf-8").read()
    assert all(f"DY-{i:02d}" in h for i in range(1, 25)), "HTML 缺 DY 条目"
    title = re.search(r"<title>(.*?)</title>", h).group(1)
    assert title.startswith("测试广场"), title
    det = sum(max(0, wb[n].max_row - 4) for n in ["03_触发证据明细"])
    shutil.rmtree(tmp, ignore_errors=True)
    return f"24 条 DY / 证据明细 {det} 行 / 标题按项目名"


def t_pilot_questions():
    tmp = tempfile.mkdtemp()
    xlsx, html = os.path.join(tmp, "q.xlsx"), os.path.join(tmp, "q.html")
    _run(J.py_script("make_open_questions.py") + [PILOT, xlsx, html])
    from openpyxl import load_workbook
    wb = load_workbook(xlsx)   # 需读取数据有效性下拉，不能用 read_only
    ws = wb["01_需甲方确认"]
    qs = [c[0].value for c in ws.iter_rows(min_row=1, max_col=1) if str(c[0].value or "").startswith("Q-")]
    eq(len(qs), 14, "疑点项数")
    eq(len(qs), len(set(qs)), "疑点编号重复")
    for n, rows in [("02_清单条目明细", 77), ("03_暖通图例与代号", 32), ("04_依据图纸", 29)]:
        got = wb[n].max_row - 1
        if got < rows:
            raise AssertionError(f"{n} 行数 {got} < {rows}")
    dv = ws.data_validations.dataValidation
    assert dv and "K2:K" in str(dv[0].sqref), "甲方结论下拉丢失"
    shutil.rmtree(tmp, ignore_errors=True)
    return "14 项 Q / 77+32+29 行明细 / 下拉在"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pilot", default=None)
    ap.add_argument("--no-data", action="store_true")
    a = ap.parse_args()
    global PILOT
    if a.pilot:
        PILOT = os.path.abspath(a.pilot)

    check("脚本语法编译", t_compile)
    check("规则库结构与体检", t_rules)
    check("规则体检反例（能拦住错引用）", t_rules_negative)
    check("地区规则包", t_region)
    check("清单列映射配置", t_boqmap)
    check("暖通图例块库", t_legendlib)
    check("图幅归类规则表", t_sheetrules)
    check("新项目图幅归类（只改规则表）", t_sheetrules_new)
    check("模板与命名规则", t_misc)
    check("项目配置→规则库解析", t_resolve)
    check("环境自检", t_bootstrap)
    check("新项目脚手架 init_project", t_init_project)
    has_data = (not a.no_data) and os.path.exists(os.path.join(PILOT, "gc_boq_baseline.json")) \
        and os.path.exists(os.path.join(PILOT, "cad_takeoff_region_pod_parking.json")) \
        and os.path.exists(os.path.join(PILOT, "dxf_pod", "_index.json"))
    if has_data:
        check("样板·清单解析结果", t_pilot_boq)
        check("样板·自动算量结果", t_pilot_takeoff)
        check("样板·图幅归类与取图清单", t_pilot_sheets)
        check("样板·答疑清单回归", t_pilot_rfi)
        check("样板·疑点确认清单回归", t_pilot_questions)
    else:
        print(f"（未找到样板数据 {PILOT}，跳过数据类回归；可传 --pilot 指定）")

    print("=" * 56)
    ok = 0
    for good, name, detail in RESULTS:
        print(f"  [{'PASS' if good else 'FAIL'}] {name}" + (f" — {detail}" if detail else ""))
        ok += good
    print("=" * 56)
    print(f"结果：{ok}/{len(RESULTS)} 通过" + ("，可以放心用。" if ok == len(RESULTS) else "，请先修 FAIL 项。"))
    sys.exit(0 if ok == len(RESULTS) else 1)


if __name__ == "__main__":
    main()
