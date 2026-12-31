# -*- coding: utf-8 -*-
"""生成《机电 CAD 算量 答疑清单》：按「当时当地」计量规范 + 设计规范，逐条从清单/图纸数据触发答疑问题。
用法：python make_rfi_checklist.py [pilot目录] [输出xlsx] [输出html] [规则库json]
输入：pilot 目录下 gc_boq_baseline.json、cad_takeoff_region_pod_parking.json
      rules/rfi_rules.json（标准时点表 + 提疑规则）
输出命名：答疑清单-（项目名称）.xlsx / .html，项目名称取 rfi_rules.json 的 meta.project
"""
import os, sys, json, html as H, collections, datetime, re
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
import jgcommon as _J

HERE = os.path.dirname(os.path.abspath(__file__))
DEF_BASE = os.environ.get("JG_BASE") or _J.default_base()
BASE = sys.argv[1] if len(sys.argv) > 1 else DEF_BASE
RULES_PATH = sys.argv[4] if len(sys.argv) > 4 else os.path.normpath(os.path.join(HERE, "..", "rules", "rfi_rules.json"))

R = json.load(open(RULES_PATH, encoding="utf-8"))
META = R["meta"]

# 成果命名统一为「答疑清单-（项目名称）」，项目名称取 rules/rfi_rules.json 的 meta.project（换项目只改 meta）
PROJECT = (META.get("project") or "项目名称").strip()
DOC_BASE = "答疑清单-" + re.sub(r'[\\/:*?"<>|]', "_", PROJECT)
OUT_XLSX = sys.argv[2] if len(sys.argv) > 2 else os.path.join(BASE, DOC_BASE + ".xlsx")
OUT_HTML = sys.argv[3] if len(sys.argv) > 3 else os.path.splitext(OUT_XLSX)[0] + ".html"
STANDARDS = {s["no"]: s for s in R["standards"]}
BASE_DATE = datetime.date.fromisoformat(META["baseline_date"])
boq = json.load(open(os.path.join(BASE, "gc_boq_baseline.json"), encoding="utf-8"))
ITEMS = boq["items"]
res = json.load(open(os.path.join(BASE, "cad_takeoff_region_pod_parking.json"), encoding="utf-8"))
TK = []
for b, lst in res["buildings"].items():
    for i in lst:
        j = dict(i); j["building"] = b; TK.append(j)


def fq(x):
    if x is None:
        return "—"
    return f"{x:,.0f}" if abs(x - round(x)) < 0.05 else f"{x:,.2f}"


def nm(s, n=30):
    s = (s or "").strip()
    return s if len(s) <= n else s[: n - 1] + "…"


def kw_hits(any_, exclude=None, units=None):
    out = []
    for i in ITEMS:
        n = i["name"] or ""
        if any(k in n for k in any_):
            if exclude and any(k in n for k in exclude):
                continue
            if units and (i["unit"] or "").strip() not in units:
                continue
            out.append(i)
    return out


def bld_str(hits):
    c = collections.Counter(i["building"] for i in hits)
    return "、".join(f"{k} {v} 条" for k, v in c.most_common())


def units_str(hits):
    c = collections.Counter((i["unit"] or "空") for i in hits)
    return "/".join(k for k, _ in c.most_common())


def ex_str(hits, n=3, ln=26):
    seen, out = set(), []
    for i in hits:
        s = nm(i["name"], ln)
        if s not in seen:
            seen.add(s); out.append(s)
        if len(out) >= n:
            break
    return "、".join("「" + s + "」" for s in out)


def row_of(i, qid, src=None):
    return {"qid": qid, "src": src or f"{i.get('sheet','')} 行{i.get('row','')}", "building": i["building"],
            "disc": i["discipline"], "name": i["name"], "unit": i.get("unit") or "空",
            "qty": i.get("qty"), "cad": None, "note": ""}


def mk_rows(hits, qid, src=None):
    return [row_of(i, qid, src) for i in hits]


def render(tpl, vals):
    s = tpl
    for k in sorted(vals, key=len, reverse=True):
        s = s.replace("{" + k + "}", str(vals[k]))
    return s


# ------------------------------------------------------------------ 触发器
def evaluate(r):
    t = r["trigger"]; ty = t["type"]; qid = r["id"]
    v, rows, fired = {}, [], False
    if ty == "kw":
        hits = kw_hits(t.get("any", []), t.get("exclude"), t.get("units"))
        if hits:
            fired = True
            v.update(n=len(hits), q=fq(sum(i["qty"] or 0 for i in hits)), u=units_str(hits),
                     bld=bld_str(hits), ex=ex_str(hits))
            rows = mk_rows(hits, qid)
            if t.get("ctx"):
                ch = kw_hits(t["ctx"].get("any", []), None, t["ctx"].get("units"))
                v.update(n2=len(ch), q2=fq(sum(i["qty"] or 0 for i in ch)), ex2=ex_str(ch), u2=units_str(ch))
            subsum = 0
            for k, kws in (t.get("sub") or {}).items():
                sh = kw_hits(kws)
                subsum += len(sh)
                v[f"sub_{k}_n"] = len(sh); v[f"sub_{k}_q"] = fq(sum(i["qty"] or 0 for i in sh))
            v["rest_n"] = max(0, len(hits) - subsum)
            v["rest_q"] = fq(max(0, sum(i["qty"] or 0 for i in hits) - sum(
                sum(i["qty"] or 0 for i in kw_hits(kws)) for kws in (t.get("sub") or {}).values())))
    elif ty == "kw_both":
        hits = [i for i in ITEMS if all(k in (i["name"] or "") for k in t["all"])]
        if hits:
            fired = True
            v.update(n=len(hits), q=fq(sum(i["qty"] or 0 for i in hits)), u=units_str(hits),
                     bld=bld_str(hits), ex=ex_str(hits))
            rows = mk_rows(hits, qid)
    elif ty == "kw_absent":
        hits = kw_hits(t.get("any", []), t.get("exclude"))
        if not hits:
            fired = True
            v.update(n=0, q="0")
            ctx = t.get("ctx")
            if ctx:
                ch = kw_hits(ctx.get("any", []), None, ctx.get("units"))
                v.update(n2=len(ch), q2=fq(sum(i["qty"] or 0 for i in ch)), ex2=ex_str(ch), u2=units_str(ch))
                rows = mk_rows(ch, qid)
    elif ty == "unit_issue":
        blank = [i for i in ITEMS if not (i.get("unit") or "").strip()]
        byname = collections.defaultdict(list)
        for i in ITEMS:
            byname[(i["name"] or "").strip()].append(i)
        mixed = {k: vs for k, vs in byname.items() if len({(x["unit"] or "空") for x in vs}) > 1}
        hits = blank + [x for vs in mixed.values() for x in vs]
        if hits:
            fired = True
            segs = []
            for k, vs in list(mixed.items())[:2]:
                segs.append("「" + nm(k, 16) + "」" + "、".join(f"{x['building']} {x['unit'] or '空'}" for x in vs[:4]))
            blank_names = []
            for i in blank:
                s = "「" + nm(i["name"], 16) + "」" + f"（{i['building']}，空）"
                if s not in blank_names:
                    blank_names.append(s)
            segs += blank_names[:4]
            v.update(n=len(hits), ex="；".join(segs))
            rows = mk_rows(hits, qid)
    elif ty == "brand_jiagong":
        hits = [i for i in ITEMS if "甲供" in str(i.get("brand") or "")]
        if hits:
            fired = True
            uc = collections.Counter((i["unit"] or "空") for i in hits)
            dom, domn = uc.most_common(1)[0]
            u = dom if domn >= 0.9 * len(hits) else "（混合单位）"
            v.update(n=len(hits), q=fq(sum(i["qty"] or 0 for i in hits)), bld=bld_str(hits),
                     ex=ex_str(hits, 4), u=u)
            rows = mk_rows(hits, qid)
    elif ty == "disc_scope_lack":
        allhits, ns, lackhit = [], [], 0
        for d in t["disc"]:
            sub = [i for i in ITEMS if i["discipline"] == d]
            nh = [i for i in sub if any(k in (i["name"] or "") for k in t["lack"])]
            lackhit += len(nh)
            ns.append(len(sub)); allhits += sub
        if allhits and lackhit == 0:
            fired = True
            v.update(n=str(ns[0]) if len(set(ns)) == 1 else "/".join(map(str, ns)),
                     ex="、".join(d + "：" + nm(sub[0]["name"], 20) if sub else d for d, sub in
                                 [(d, [i for i in ITEMS if i["discipline"] == d]) for d in t["disc"]]))
            rows = mk_rows(allhits, qid)
    elif ty == "takeoff":
        sel = TK
        if t.get("method"):
            sel = [i for i in sel if i["method"] == t["method"]]
        if t.get("min_abs_err") is not None:
            sel = [i for i in sel if i.get("err_pct") is not None and abs(i["err_pct"]) >= t["min_abs_err"]]
        if t.get("any"):
            sel = [i for i in sel if any(k in (i["name"] or "") for k in t["any"])]
        if t.get("exclude"):
            sel = [i for i in sel if not any(k in (i["name"] or "") for k in t["exclude"])]
        if sel:
            fired = True
            qs = sum(i["qty"] or 0 for i in sel); cs = sum(i.get("cad_qty") or 0 for i in sel)
            has_cad = any(i.get("cad_qty") is not None for i in sel)
            errs = [abs(i["err_pct"]) for i in sel if i.get("err_pct") is not None]
            seen, exs = set(), []
            for i in sel:
                key = (i["name"], i["building"])
                if key in seen:
                    continue
                seen.add(key)
                if has_cad:
                    exs.append(f"「{nm(i['name'], 18)}」（{i['building']}：清单 {fq(i['qty'])} vs 图面 {fq(i.get('cad_qty'))}）")
                else:
                    exs.append(f"「{nm(i['name'], 18)}」（{i['building']}：清单 {fq(i['qty'])}；{i.get('evidence', '')}）")
                if len(exs) >= 3:
                    break
            if not exs:
                exs = [f"共 {len(sel)} 条"]
            v.update(n=len(sel), qs=fq(qs), cs=fq(cs) if has_cad else "—", ex="、".join(exs),
                     emin=int(round(min(errs))) if errs else 0, emax=int(round(max(errs))) if errs else 0)
            for i in sel:
                rows.append({"qid": qid, "src": f"算量JSON·{i['method']}", "building": i["building"], "disc": i["discipline"],
                             "name": i["name"], "unit": i.get("unit") or "空", "qty": i["qty"], "cad": i.get("cad_qty"),
                             "note": f"差异 {i.get('err_pct')}%｜{i.get('evidence','')}"})
    elif ty == "static":
        fired = t.get("if_project") in (None, "", META["project"])
    return fired, v, rows


def evidence_text(r, v):
    ty = r["trigger"]["type"]
    if ty == "kw":
        s = f"清单命中 {v['n']} 条、合计 {v['q']} {v['u']}（{v['bld']}）；例：{v['ex']}"
        if r["trigger"].get("sub"):
            s += "；" + "、".join(f"{k}={v.get('sub_'+k+'_n','—')}条" for k in r["trigger"]["sub"])
        if r["trigger"].get("ctx"):
            s += f"；对照条目 {v.get('n2','—')} 条 {v.get('q2','—')} {v.get('u2','')}（{v.get('ex2','')}）"
        return s
    if ty == "kw_both":
        return f"清单命中 {v['n']} 条、合计 {v['q']} {v['u']}（{v['bld']}）；例：{v['ex']}"
    if ty == "kw_absent":
        s = "关键词命中 0 条"
        if "n2" in v:
            s += f"；对照：{v['n2']} 条、合计 {v['q2']} {v.get('u2','')}（{v['ex2']}）"
        return s
    if ty == "unit_issue":
        return f"单位缺失/不统一 {v['n']} 条：{v['ex']}"
    if ty == "brand_jiagong":
        return f"「品牌=甲供」{v['n']} 条、合计 {v['q']} {v.get('u','')}（{v['bld']}）；例：{v['ex']}"
    if ty == "disc_scope_lack":
        return f"相关专业清单各 {v['n']} 条，末端设备关键词命中 0 条：{v['ex']}"
    if ty == "takeoff":
        return f"算量比对命中 {v['n']} 条：清单合计 {v['qs']}，图面 {v['cs']}；{v['ex']}"
    if ty == "static":
        return r.get("fact") or "项目专属规则（不依赖关键词，按项目/基准日判定）"
    return ""


# ------------------------------------------------------------------ 计算
QROWS, DET, WARN = [], [], []
for r in R["rules"]:
    fired, v, rows = evaluate(r)
    q = render(r["question"], v) if fired else ""
    ttl = render(r["title"], v) if fired else ""
    left = re.findall(r"\{[a-z0-9_]+\}", q + ttl)
    if fired and left:
        WARN.append(f"{r['id']} 未替换占位符 {left}")
    if fired:
        qid = "DY-" + r["id"].split("-")[1]
        QROWS.append({"qid": qid, "rid": r["id"], "cat": r["cat"], "disc": r["disc"], "stds": r["stds"],
                      "std_note": r["std_note"], "fact": evidence_text(r, v), "q": q,
                      "impact": r["impact"], "advice": r["advice"], "title": ttl, "rows": len(rows)})
        for x in rows[:60]:
            x["qid"] = qid
            DET.append(x)
    r["_fired"] = fired; r["_n"] = len(rows) if fired else 0
    r["_qid"] = ("DY-" + r["id"].split("-")[1]) if fired else ""


# ------------------------------------------------------------------ 标准时点
STD_ROWS = []
for s in R["standards"]:
    impl = datetime.date.fromisoformat(s["impl"])
    d = (impl - BASE_DATE).days
    if d <= 0:
        rel = f"基准日前 {abs(d)} 天已实施"
        state = "已实施"
    else:
        rel = f"基准日后 {d} 天实施（基准日尚未实施）"
        state = "未实施"
    rel_q = [q["qid"] for q in QROWS if s["no"] in q["stds"]]
    STD_ROWS.append({**s, "rel": rel, "state": state, "qids": "、".join(rel_q) or "—"})

CATS = ["计量规则口径", "设计规范符合性", "清单列项与范围", "图纸矛盾与数量口径"]
cat_stat = collections.OrderedDict((c, [q for q in QROWS if q["cat"] == c]) for c in CATS)
disc_stat = collections.Counter(q["disc"] for q in QROWS)
n_q = len(QROWS)
n_std = len(R["standards"])
n_std_ok = sum(1 for s in STD_ROWS if s["state"] == "已实施")
n_std_ver = sum(1 for s in STD_ROWS if s["verified"] == "已核")
n_fired_rules = sum(1 for r in R["rules"] if r["_fired"])
n_det = len(DET)

# ------------------------------------------------------------------ 样式
HDR = PatternFill("solid", fgColor="1E3A8A"); SUB = PatternFill("solid", fgColor="EFF6FF")
INPUT = PatternFill("solid", fgColor="FFF9DB"); ZEBRA = PatternFill("solid", fgColor="F8FAFC")
WARN_F = PatternFill("solid", fgColor="FEF3C7"); OK = PatternFill("solid", fgColor="DCFCE7")
BAD = PatternFill("solid", fgColor="FEE2E2"); GREY = PatternFill("solid", fgColor="F1F5F9")
CAT_FILL = {"计量规则口径": PatternFill("solid", fgColor="E0E7FF"), "设计规范符合性": PatternFill("solid", fgColor="FEF3C7"),
            "清单列项与范围": PatternFill("solid", fgColor="DCFCE7"), "图纸矛盾与数量口径": PatternFill("solid", fgColor="FCE7F3")}
HF = Font(name="微软雅黑", color="FFFFFF", bold=True, size=10); BF = Font(name="微软雅黑", bold=True, size=10)
NF = Font(name="微软雅黑", size=10); TF = Font(name="微软雅黑", bold=True, size=16, color="1E3A8A")
SF = Font(name="微软雅黑", size=10, color="64748B"); MONO = Font(name="Consolas", size=9)
thin = Side(style="thin", color="D8E2F0"); BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
WRAP = Alignment(wrap_text=True, vertical="top"); WRAPC = Alignment(wrap_text=True, vertical="center", horizontal="center")


def style_header(ws, row, ncol):
    for c in range(1, ncol + 1):
        cell = ws.cell(row, c)
        cell.fill = HDR; cell.font = HF; cell.border = BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 30


def set_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def title_block(ws, ncol, title, sub):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    ws.cell(1, 1, title).font = TF; ws.cell(1, 1).alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 28
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncol)
    ws.cell(2, 1, sub).font = SF; ws.cell(2, 1).alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[2].height = 22


wb = Workbook()

# ================================================================ 00 封面
ws = wb.active; ws.title = "00_封面"
set_widths(ws, [22, 20, 16, 16, 60])
title_block(ws, 5, f"{PROJECT} · 机电 CAD 算量 答疑清单",
            f"依据「当时当地」计量规范（GB 50500/50856-2013 · 上海 SH02-31-2016）与设计/施工验收规范（基准日 {META['baseline_date']}，{META['location']}，抗震 {META['seismic_intensity']}）梳理 ｜ 与《疑点确认清单》Q-xx 配套使用")
r = 4
c = ws.cell(r, 1, "一、提疑依据的时点判定"); c.font = BF; r += 1
for s in [f"计量计价：{META['boq_standard']}（清单）、{META['quota']}（定额）—— 基准日 {META['baseline_date']} 均有效",
          "基准日后新版：GB/T 50500-2024、GB/T 50856-2024 自 2025-09-01 实施并废止 2013 版 → 本项目不适用，仅作「现行版」提示",
          "设计规范时点关键项：GB 51251-2017（2018-08-01 实施，适用）；GB 50981-2014（2015-08-01 实施，适用）；GB 51309-2018（2019-03-01 实施，基准日尚未实施 → 需确认）",
          f"共列标准 {n_std} 项，基准日已实施 {n_std_ok} 项；实施日期已核验 {n_std_ver}/{n_std} 部（核验依据见 02_标准适用性「核验依据」列；复核更正 2 处：GB 50242-2002 → 2002-04-01、GB 55020-2021 → 2022-04-01）"]:
    ws.cell(r, 1, "· " + s).font = NF; ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
    ws.cell(r, 1).alignment = WRAP; r += 1
r += 1
c = ws.cell(r, 1, f"二、答疑清单总览（{n_q} 条 / 触发规则 {n_fired_rules} 条）"); c.font = BF; r += 1
for j, h in enumerate(["类别", "问题数", "对应编号", "占比"], 1):
    ws.cell(r, j, h).fill = SUB; ws.cell(r, j).font = BF; ws.cell(r, j).border = BORDER
r += 1
for cat, qs in cat_stat.items():
    ws.cell(r, 1, cat).font = NF; ws.cell(r, 1).border = BORDER; ws.cell(r, 1).fill = CAT_FILL.get(cat, SUB)
    ws.cell(r, 2, len(qs)).alignment = Alignment(horizontal="center"); ws.cell(r, 2).border = BORDER
    ws.cell(r, 3, "、".join(q["qid"] for q in qs) if qs else "—").border = BORDER
    ws.cell(r, 4, f"{len(qs)/n_q*100:.1f}%" if n_q else "—").alignment = Alignment(horizontal="center"); ws.cell(r, 4).border = BORDER
    r += 1
r += 1
c = ws.cell(r, 1, "三、使用方法"); c.font = BF; r += 1
for s in ["01_答疑清单 是主表：每条 = 依据哪一条规范要点、从清单/图纸哪个事实触发、向招标人/设计提什么问、影响与倾向意见；后 3 列（答复/答复人/日期）为黄色输入区，由招标人或设计填写。",
          "02_标准适用性 按基准日判定每部标准是「已实施 / 基准日后实施」，并标注实施日期核验状态与关联答疑编号。",
          "03_触发证据明细 列出每条答疑命中的清单条目或算量条目（源文件+表号+行号/方法），可逐条回查，不口服数字。",
          "04_规则库与触发 列出全部规则（含未触发），说明触发条件；换项目时替换 rules/rfi_rules.json 的 meta/标准表/项目专属规则即可复用。",
          "发函前动作：① 标准实施日期已逐部对住建部公告核验完毕（20/20 已核，2 处日期更正），发函前只需核对拟引用条号的原文；② 原样板专项规则 R-16/17/18/24 已改为按清单/图纸数据通用触发，发函前再对一遍最新图纸与答疑文件；③ 按招标文件规定的答疑截止时间汇总提交。"]:
    ws.cell(r, 1, "· " + s).font = NF; ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5); ws.cell(r, 1).alignment = WRAP; r += 1
r += 1
c = ws.cell(r, 1, "四、边界声明"); c.font = BF; r += 1
for s in ["本清单只提出「口径类」问题（怎么算、算不算、按哪版），不提出「按我计算应为多少」的结论；数量类矛盾的核实结论见《疑点确认清单》Q-xx。",
          "规则要点的表述为规范内容摘要，不引用未经核对的条号；正式发函引用条号前须对标准文本复核。",
          "基准日后实施的新标准（GB/T 50856-2024、GB 51309-2018、GB 550xx 系列）不改变本项目基准日的适用版本，仅作时点提示。",
          "答疑回复将直接进入算量口径：回复「按清单执行」的按清单量；回复「按图调整」的按 CAD 识别量；回复「另行明确」的等待补充文件后再定，不反填清单。"]:
    ws.cell(r, 1, "· " + s).font = NF; ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5); ws.cell(r, 1).alignment = WRAP; r += 1
ws.sheet_view.showGridLines = False
ws.freeze_panes = "A4"

# ================================================================ 01 答疑清单
ws = wb.create_sheet("01_答疑清单")
COLS = ["答疑编号", "类别", "专业", "依据标准", "规则要点（我们据以提问的规范内容）", "触发事实（本项清单/图纸的实际数据）",
        "答疑问题（向招标人/设计/造价提请澄清）", "对工程量/计价的影响", "我方倾向意见", "招标人/设计答复", "答复人", "日期"]
W = [9, 15, 13, 22, 46, 40, 58, 30, 30, 26, 10, 11]
title_block(ws, len(COLS), f"答疑清单（{n_q} 条）",
            "按「当时当地」计量规范 + 设计规范逐条触发；每条附触发事实与规则要点；灰色列为可填写区。答复口径将决定后续算量取清单量还是图面量。")
for j, h in enumerate(COLS, 1):
    ws.cell(4, j, h)
style_header(ws, 4, len(COLS)); set_widths(ws, W); ws.freeze_panes = "A5"
rr = 5
for q in QROWS:
    vals = [q["qid"], q["cat"], q["disc"], "；".join(q["stds"]), q["std_note"], q["fact"], q["q"], q["impact"], q["advice"], "", "", ""]
    for j, val in enumerate(vals, 1):
        cell = ws.cell(rr, j, val); cell.font = NF; cell.border = BORDER; cell.alignment = WRAP
    ws.cell(rr, 1).font = BF; ws.cell(rr, 1).alignment = WRAPC
    ws.cell(rr, 2).fill = CAT_FILL.get(q["cat"], SUB); ws.cell(rr, 2).alignment = WRAPC
    ws.cell(rr, 3).alignment = WRAPC; ws.cell(rr, 4).font = MONO
    for j in (10, 11, 12):
        ws.cell(rr, j).fill = INPUT
    rr += 1
dv = DataValidation(type="list", formula1='"按清单执行,按图调整,补图后确认,另行明确,不属本次范围,其他"', allow_blank=True)
ws.add_data_validation(dv); dv.add(f"J5:J{rr-1}")
ws.cell(rr + 1, 1, "填表说明：①「依据标准」全称与实施日期见 02_标准适用性；②本表只提口径类问题（怎么算/算不算/按哪版/缺哪项），数量类矛盾以《疑点确认清单》Q-xx 为准，本表不重复下数量结论；③答复列建议选：按清单执行 / 按图调整 / 补图后确认 / 另行明确 / 不属本次范围 / 其他。").font = SF
ws.merge_cells(start_row=rr + 1, start_column=1, end_row=rr + 1, end_column=9)

# ================================================================ 02 标准适用性
ws = wb.create_sheet("02_标准适用性")
C2 = ["标准编号", "标准名称", "类别", "实施日期", "核验", "与基准日（2018-11-07）的关系", "基准日时点", "适用性说明", "关联答疑", "与基准日天数差", "核验依据"]
W2 = [20, 34, 10, 12, 7, 30, 9, 46, 16, 12, 52]
title_block(ws, len(C2), f"标准适用性 · 时点判定（基准日 {META['baseline_date']}，{META['location']}）",
            "「当时」= 以招标基准日判定：实施日期 ≤ 基准日 → 已实施；> 基准日 → 未实施（仅作提示，不改变本项目适用版本）。")
for j, h in enumerate(C2, 1):
    ws.cell(4, j, h)
style_header(ws, 4, len(C2)); set_widths(ws, W2); ws.freeze_panes = "A5"
rr = 5
for s in STD_ROWS:
    vals = [s["no"], s["name"], s["cat"], s["impl"], s["verified"], s["rel"], s["state"], s["note"], s["qids"],
            (datetime.date.fromisoformat(s["impl"]) - BASE_DATE).days, s.get("src", "")]
    for j, val in enumerate(vals, 1):
        cell = ws.cell(rr, j, val); cell.font = NF; cell.border = BORDER; cell.alignment = WRAP
    ws.cell(rr, 1).font = MONO; ws.cell(rr, 4).alignment = WRAPC; ws.cell(rr, 5).alignment = WRAPC
    ws.cell(rr, 7).alignment = WRAPC; ws.cell(rr, 10).alignment = WRAPC; ws.cell(rr, 11).alignment = WRAP
    ws.cell(rr, 7).fill = OK if s["state"] == "已实施" else WARN_F
    if s["verified"] == "已核":
        ws.cell(rr, 5).fill = OK
    else:
        ws.cell(rr, 5).fill = GREY
    if s["state"] == "未实施":
        for j in range(1, len(C2) + 1):
            if j not in (5, 7):
                ws.cell(rr, j).font = Font(name="微软雅黑", size=10, color="94A3B8")
    rr += 1
ws.cell(rr + 1, 1, f"说明：核验=已核 表示实施日期已逐部对照住建部公告/发布文件核验（{n_std_ver}/{n_std} 已核，依据见「核验依据」列）。本样板复核更正 2 处：GB 50242-2002 实施日期 2002-10-01→2002-04-01、GB 55020-2021 2022-01-01→2022-04-01（其余 18 部原值与公告一致）。天数差为「实施日期 − 基准日」，负=基准日前已实施。").font = SF
ws.merge_cells(start_row=rr + 1, start_column=1, end_row=rr + 1, end_column=11)
ws.cell(rr + 1, 1).alignment = WRAP; ws.row_dimensions[rr + 1].height = 34

# ================================================================ 03 触发证据明细
ws = wb.create_sheet("03_触发证据明细")
C3 = ["答疑编号", "证据来源", "单体", "专业", "清单条目 / 图块名称", "单位", "清单量", "图面量", "备注"]
W3 = [9, 20, 12, 13, 46, 7, 10, 10, 40]
title_block(ws, len(C3), f"触发证据明细（{n_det} 条，每规则最多列 60 条）",
            "「证据来源」指向清单基准表号+行号，或算量结果 JSON 的判定方法；可逐条回查，本表不含推算值。")
for j, h in enumerate(C3, 1):
    ws.cell(4, j, h)
style_header(ws, 4, len(C3)); set_widths(ws, W3); ws.freeze_panes = "A5"
rr = 5
for d in DET:
    vals = [d["qid"], d["src"], d["building"], d["disc"], d["name"], d["unit"], d["qty"], d["cad"], d["note"]]
    for j, val in enumerate(vals, 1):
        cell = ws.cell(rr, j, val); cell.font = NF; cell.border = BORDER; cell.alignment = WRAPC if j in (1, 3, 6, 7, 8) else WRAP
    ws.cell(rr, 1).font = BF; ws.cell(rr, 2).font = MONO
    ws.cell(rr, 7).number_format = "#,##0.##"; ws.cell(rr, 8).number_format = "#,##0.##"
    if rr % 2 == 0:
        for j in (3, 4, 5):
            if not ws.cell(rr, j).fill.fgColor.rgb or ws.cell(rr, j).fill.fill_type is None:
                ws.cell(rr, j).fill = ZEBRA
    rr += 1

# ================================================================ 04 规则库与触发
ws = wb.create_sheet("04_规则库与触发")
C4 = ["规则编号", "类别", "专业", "依据标准", "规则要点", "触发条件", "是否触发", "触发条数", "对应答疑编号"]
W4 = [9, 15, 12, 22, 48, 34, 9, 9, 11]
title_block(ws, len(C4), f"规则库与触发情况（{len(R['rules'])} 条规则，触发 {n_fired_rules} 条）",
            "未触发 ≠ 无问题：可能是本项目清单未涉及该专业/条目，或数据不足以判定；换项目时按同库自动判断。")
for j, h in enumerate(C4, 1):
    ws.cell(4, j, h)
style_header(ws, 4, len(C4)); set_widths(ws, W4); ws.freeze_panes = "A5"
rr = 5
for r_ in R["rules"]:
    vals = [r_["id"], r_["cat"], r_["disc"], "；".join(r_["stds"]), r_["std_note"], r_["tip"],
            "是" if r_["_fired"] else "否", r_["_n"] if r_["_fired"] else 0, r_["_qid"] or "—"]
    for j, val in enumerate(vals, 1):
        cell = ws.cell(rr, j, val); cell.font = NF; cell.border = BORDER; cell.alignment = WRAP
    ws.cell(rr, 1).font = BF; ws.cell(rr, 1).alignment = WRAPC; ws.cell(rr, 4).font = MONO
    ws.cell(rr, 2).fill = CAT_FILL.get(r_["cat"], SUB); ws.cell(rr, 2).alignment = WRAPC
    ws.cell(rr, 7).alignment = WRAPC; ws.cell(rr, 8).alignment = WRAPC; ws.cell(rr, 9).alignment = WRAPC
    ws.cell(rr, 7).fill = OK if r_["_fired"] else GREY
    if not r_["_fired"]:
        for j in range(1, len(C4) + 1):
            if j != 7:
                ws.cell(rr, j).font = Font(name="微软雅黑", size=10, color="94A3B8")
    rr += 1

os.makedirs(os.path.dirname(OUT_XLSX), exist_ok=True)
wb.save(OUT_XLSX)
print("saved", OUT_XLSX, "| Q", n_q, "| det", n_det, "| fired rules", n_fired_rules, "/", len(R["rules"]))
for w in WARN:
    print("WARN", w)

# ================================================================ HTML
e = H.escape
cards = "".join(
    f'<div class="card"><div class="k">{e(c)}</div><div class="v">{len(qs)}</div><div class="s">{e("、".join(q["qid"] for q in qs)) if qs else "—"}</div></div>'
    for c, qs in cat_stat.items())
std_rows = "".join(
    f'<tr class="{"muted" if s["state"]=="未实施" else ""}"><td class="mono">{e(s["no"])}</td><td>{e(s["name"])}</td><td>{e(s["cat"])}</td>'
    f'<td class="num">{e(s["impl"])}</td><td class="num">{e(s["verified"])}</td><td>{e(s["rel"])}</td>'
    f'<td class="num"><span class="tag {"ok" if s["state"]=="已实施" else "warn"}">{e(s["state"])}</span></td><td>{e(s["qids"])}</td>'
    f'<td class="sm">{e(s.get("src",""))}</td></tr>'
    for s in STD_ROWS)
q_rows = ""
for q in QROWS:
    q_rows += (f'<tr><td class="mono b">{e(q["qid"])}</td><td><span class="cat" style="background:{ {"计量规则口径":"#e0e7ff","设计规范符合性":"#fef3c7","清单列项与范围":"#dcfce7","图纸矛盾与数量口径":"#fce7f3"}[q["cat"]] }">{e(q["cat"])}</span></td>'
               f'<td>{e(q["disc"])}</td><td class="mono sm">{e("；".join(q["stds"]))}</td>'
               f'<td><b>{e(q["title"])}</b><div class="sm">{e(q["fact"])}</div><div class="sm">{e(q["std_note"])}</div></td>'
               f'<td>{e(q["q"])}</td><td class="sm">{e(q["impact"])}</td><td class="sm">{e(q["advice"])}</td></tr>')
rule_rows = "".join(
    f'<tr class="{"muted" if not r_["_fired"] else ""}"><td class="mono">{e(r_["id"])}</td><td>{e(r_["cat"])}</td><td>{e(r_["disc"])}</td>'
    f'<td class="mono sm">{e("；".join(r_["stds"]))}</td><td class="sm">{e(r_["tip"])}</td>'
    f'<td class="num"><span class="tag {"ok" if r_["_fired"] else "grey"}">{"触发 " + str(r_["_n"]) + " 条" if r_["_fired"] else "未触发"}</span></td>'
    f'<td class="mono">{e(r_["_qid"] or "—")}</td></tr>'
    for r_ in R["rules"])

doc = f"""<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>{e(PROJECT)} · CAD算量答疑清单</title><style>
*{{box-sizing:border-box}}body{{margin:0;background:#f1f5f9;color:#0f172a;font:14px/1.65 "Microsoft YaHei","PingFang SC",system-ui,sans-serif}}
.wrap{{max-width:1400px;margin:0 auto;padding:22px 20px 40px}}
.hero{{background:linear-gradient(135deg,#1e3a8a,#1e40af 55%,#2563eb);color:#fff;border-radius:14px;padding:22px 26px}}
.hero h1{{margin:0 0 6px;font-size:22px}} .hero p{{margin:0;opacity:.92;font-size:12.5px}}
.grid{{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin:16px 0}}
.card{{background:#fff;border:1px solid #e2e8f0;border-radius:12px;padding:13px 15px}}
.card .k{{font-size:12px;color:#64748b}} .card .v{{font-size:26px;font-weight:800;color:#1e3a8a;line-height:1.25}}
.card .s{{font-size:11px;color:#94a3b8}}
h2{{font-size:16px;margin:26px 0 10px;padding-left:11px;border-left:4px solid #2563eb}}
.box{{background:#fff;border:1px solid #e2e8f0;border-radius:12px;overflow:auto}}
table{{border-collapse:collapse;width:100%;font-size:12.5px}}th{{background:#1e3a8a;color:#fff;text-align:left;padding:8px 9px;font-weight:600;position:sticky;top:0;white-space:nowrap}}
td{{padding:8px 9px;border-bottom:1px solid #eef2f7;vertical-align:top}}
tr:nth-child(even) td{{background:#fafcff}} tr.muted td{{color:#94a3b8}}
.num{{text-align:center;white-space:nowrap}} .mono{{font-family:Consolas,monospace;font-size:11.5px}} .b{{font-weight:700}}
.sm{{font-size:11.5px;color:#475569}} .cat{{display:inline-block;padding:1px 7px;border-radius:6px;font-size:11px;white-space:nowrap}}
.tag{{display:inline-block;padding:1px 8px;border-radius:999px;font-size:11px;white-space:nowrap}}
.tag.ok{{background:#dcfce7;color:#166534}} .tag.warn{{background:#fef3c7;color:#92400e}} .tag.grey{{background:#f1f5f9;color:#64748b}}
.note{{background:#eff6ff;border:1px solid #bfdbfe;border-radius:10px;padding:11px 14px;font-size:12.5px;color:#1e3a8a;margin-top:12px}}
h2 .sub{{font-weight:400;font-size:12px;color:#64748b;margin-left:8px}}
@media(max-width:900px){{.grid{{grid-template-columns:repeat(2,1fr)}}}}
</style></head><body><div class="wrap">
<div class="hero"><h1>{e(PROJECT)} · 机电 CAD 算量 答疑清单</h1>
<p>依据「当时当地」计量规范 GB 50500/50856-2013 · 上海 SH02-31-2016 与设计/施工验收规范 ｜ 基准日 {e(META['baseline_date'])} ｜ {e(META['location'])} ｜ 抗震 {e(META['seismic_intensity'])} ｜ 规则库 {len(R['rules'])} 条 · 触发 {n_q} 条</p></div>
<div class="grid">{cards}</div>
<div class="note"><b>怎么用：</b>每条答疑 = 一条可回查的规范依据 + 本项清单/图纸的实际事实 + 向招标人/设计提的具体问题；答复直接决定算量口径（清单量 or 图面量）。标准实施日期已逐部对住建部公告核验（20/20 已核，2 处更正，见 02 表「核验依据」列）；正式发函前核对拟引用条号原文；数量矛盾的核实见《疑点确认清单》Q-xx。</div>
<h2>一、答疑清单<span class="sub">按类别着色；完整 12 列（含答复/答复人/日期填写区）见 Excel「01_答疑清单」</span></h2>
<div class="box"><table><thead><tr><th>编号</th><th>类别</th><th>专业</th><th>依据标准</th><th>疑点事项 / 触发事实 / 规则要点</th><th>答疑问题</th><th>影响</th><th>倾向意见</th></tr></thead><tbody>{q_rows}</tbody></table></div>
<h2>二、标准适用性（基准日 {e(META['baseline_date'])} 时点判定）<span class="sub">未实施=基准日后才施行，仅作提示</span></h2>
<div class="box"><table><thead><tr><th>标准编号</th><th>名称</th><th>类别</th><th>实施日期</th><th>核验</th><th>与基准日关系</th><th>时点</th><th>关联答疑</th><th>核验依据</th></tr></thead><tbody>{std_rows}</tbody></table></div>
<h2>三、规则库与触发情况<span class="sub">{len(R['rules'])} 条规则，触发 {n_fired_rules} 条；未触发以灰色示出</span></h2>
<div class="box"><table><thead><tr><th>规则</th><th>类别</th><th>专业</th><th>依据标准</th><th>触发条件</th><th>结果</th><th>答疑编号</th></tr></thead><tbody>{rule_rows}</tbody></table></div>
</div></body></html>"""
open(OUT_HTML, "w", encoding="utf-8").write(doc)
print("saved", OUT_HTML, len(doc))
