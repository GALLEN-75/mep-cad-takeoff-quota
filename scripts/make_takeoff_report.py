# -*- coding: utf-8 -*-
"""生成 2#塔楼电气 CAD 自动算量对量报告 HTML"""
import os, json, html
import jgcommon as _J

BASE = os.environ.get("JG_BASE") or _J.default_base()
OUT = os.path.join(os.path.dirname(BASE), "Phase1_CAD自动算量_2号楼电气64条.html")
D = json.load(open(os.path.join(BASE, "cad_takeoff_tower2_elec.json"), encoding="utf-8"))
S, ITEMS = D["summary"], D["items"]

def esc(s):
    return html.escape(str(s if s is not None else ""))

conf_col = {"A": "#15803d", "B": "#1d4ed8", "C": "#b45309", "D": "#b91c1c"}
conf_bg = {"A": "#dcfce7", "B": "#dbeafe", "C": "#fef3c7", "D": "#fee2e2"}

rows_html = []
for it in ITEMS:
    e = it["err_pct"]
    ec = "#15803d" if (e is not None and abs(e) <= 3) else ("#b45309" if (e is not None and abs(e) <= 15) else "#b91c1c")
    es = "—" if e is None else f"{e:+.1f}%"
    q = "待人工" if it["cad_qty"] is None else f"{it['cad_qty']:,.2f}"
    rows_html.append(
        f"<tr><td class='num'>{it['seq']}</td><td>{esc(it['name'])}</td><td>{esc(it['unit'])}</td>"
        f"<td class='num'>{it['boq_qty']:,.2f}</td><td class='num strong'>{q}</td>"
        f"<td class='num' style='color:{ec};font-weight:700'>{es}</td>"
        f"<td><span class='pill' style='color:{conf_col[it['confidence']]};background:{conf_bg[it['confidence']]}'>{it['confidence']}·{it['method']}</span></td>"
        f"<td class='small'>{esc(it['factor_basis'])}</td></tr>")

sheet_rows = []
for sid, s in S["sheets"].items():
    wl = ", ".join(f"{k.replace('E-','').replace('T-','')}:{v}m" for k, v in s["wire_m"].items()) or "—"
    sheet_rows.append(f"<tr><td class='strong'>{sid}</td><td>{s['grid']}</td><td>{esc(s['guess'])}</td>"
                      f"<td class='num'>{s['blocks']}</td><td class='small'>{esc(wl)}</td></tr>")

CSS = """
body{font-family:-apple-system,'Segoe UI','Microsoft YaHei',sans-serif;margin:0;padding:28px;background:#f4f7fb;color:#1e293b;line-height:1.6}
.wrap{max-width:1380px;margin:auto}
h1{font-size:24px;margin:0 0 6px;color:#0f172a}
h2{font-size:17px;margin:26px 0 12px;color:#1e3a8a;border-left:4px solid #2563eb;padding-left:10px}
.sub{color:#64748b;font-size:13px;margin-bottom:20px}
.grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:12px;margin:16px 0}
.card{background:#fff;border:1px solid #e2e8f0;border-radius:10px;padding:14px 16px;box-shadow:0 1px 3px rgba(15,23,42,.04)}
.card .k{font-size:12px;color:#64748b}.card .v{font-size:24px;font-weight:700;color:#1e3a8a;margin-top:2px}
.card .d{font-size:11px;color:#94a3b8}
table{width:100%;border-collapse:collapse;background:#fff;font-size:12.5px;border:1px solid #e2e8f0;border-radius:8px;overflow:hidden}
th{background:#1e3a8a;color:#fff;text-align:left;padding:9px 8px;font-weight:600;position:sticky;top:0}
td{padding:7px 8px;border-top:1px solid #eef2f7;vertical-align:top}
tr:nth-child(even) td{background:#fafcff}
.num{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap}
.strong{font-weight:700}.small{font-size:11.5px;color:#475569}
.pill{display:inline-block;padding:2px 7px;border-radius:10px;font-size:11px;font-weight:700;white-space:nowrap}
.note{background:#fffbeb;border:1px solid #fde68a;border-radius:8px;padding:12px 16px;font-size:13px;color:#92400e;margin:14px 0}
.box{background:#fff;border:1px solid #e2e8f0;border-radius:10px;padding:16px 18px;margin:12px 0}
ul{margin:6px 0;padding-left:20px}li{margin:4px 0}
code{background:#f1f5f9;padding:1px 5px;border-radius:4px;font-size:12px}
.scroll{max-height:720px;overflow:auto;border-radius:8px}
"""

doc = f"""<!doctype html><html lang="zh-CN"><head><meta charset="utf-8">
<title>Phase1 CAD自动算量 · 2#塔楼电气64条</title><style>{CSS}</style></head><body><div class="wrap">
<h1>（项目名称） · 2#塔楼电气 CAD 自动算量（64 条逐项对量）</h1>
<div class="sub">图源 2#楼.dwg（AC1018/T3）→ DXF 实测 ｜ 基准 招标答疑清单表3-1-3 ｜ 定额口径 SH02-31-2016 ｜ 生成于 2026-12-31</div>

<div class="grid">
  <div class="card"><div class="k">清单条目</div><div class="v">{S['total_items']}</div><div class="d">2#塔楼电气全部明细</div></div>
  <div class="card"><div class="k">CAD 自动出量</div><div class="v">{S['recognized']}</div><div class="d">{S['pending']} 条转人工复核</div></div>
  <div class="card"><div class="k">误差 ≤3% / ≤10%</div><div class="v">{S['exact_or_le_3pct']} / {S['le_10pct']}</div><div class="d">逐项绝对误差率</div></div>
  <div class="card"><div class="k">中位绝对误差</div><div class="v">{S['median_abs_err_pct']}%</div><div class="d">A/B 级中位 {S['AB_median_abs_err_pct']}%</div></div>
  <div class="card"><div class="k">A/B 级命中</div><div class="v">{S['AB_le_10pct']}/{S['AB_count']}</div><div class="d">误差 ≤10% 条目</div></div>
</div>

<div class="note"><b>口径声明：</b>所有 CAD 识别量均由图形实测（唯一编号、块计数、图层中心线长度）与明示的楼层复制系数/规格分摊规则推导，<b>未用清单数量反填</b>。A/B 级设备条目可直接用于工程量核对；C 级管线条目为可解释估算，须按 GQI 逐回路路径与预留长度复核；D 级 2 条图上无几何依据，保留人工核定。</div>

<h2>一、识别方法与分层结果</h2>
<div class="box"><ul>
<li><b>A 级 · 精确（{S['by_confidence'].get('A',0)} 条）</b>：系统图唯一编号计数及屋顶专属块。PTE1、PFE、MGE4/5~18/T、MG4/5~18/T、4FPM、5~18FPM、航空障碍灯 6 只 —— 全部 0% 误差。</li>
<li><b>B 级 · 可靠（{S['by_confidence'].get('B',0)} 条）</b>：标准层代表图块计数 × 楼层复制系数。租户配电箱 465↔477（-2.5%）、局部等电位箱 465↔477（-2.5%）、出口指示灯 60↔62（-3.2%）、疏散标志灯 133↔136（-2.2%）、应急灯 168↔171（-1.8%）、单联单控开关 49↔49、组合插座 35↔35。</li>
<li><b>C 级 · 估算（{S['by_confidence'].get('C',0)} 条）</b>：图层中心线长度 × 楼层/规格权重或说明条文推算。含管内穿线、配管、电缆、桥架、接地扁钢；中位误差较大，已逐条给出系数依据与复核提示。</li>
<li><b>D 级 · 待人工（{S['by_confidence'].get('D',0)} 条）</b>：型钢支架（kg，须按支吊架间距深化）、防火封堵（项，按防火分区计）。</li>
</ul></div>

<h2>二、图幅切分（12 张平面图 + 系统图区）</h2>
<div class="box"><p class="small">模型空间 8,164 个实体平铺，按实测 bbox 切分为 3 列 × 4 行共 12 个图幅，对应目录 E-10-01~12；另划系统图区（y&gt;155000）用于编号与规格提取。</p>
<table><thead><tr><th>图幅</th><th>网格</th><th>推定图名（图面特征）</th><th>块插入</th><th>WIRE/CMTB 图层线长</th></tr></thead>
<tbody>{''.join(sheet_rows)}</tbody></table></div>

<h2>三、64 条逐项对量明细</h2>
<div class="scroll"><table><thead><tr>
<th style="width:42px">序号</th><th style="width:290px">清单项目名称</th><th style="width:42px">单位</th>
<th style="width:92px">清单量</th><th style="width:92px">CAD识别量</th><th style="width:72px">误差率</th>
<th style="width:96px">置信度·方法</th><th>复制系数 / 分摊依据</th></tr></thead>
<tbody>{''.join(rows_html)}</tbody></table></div>

<h2>四、复核优先级建议</h2>
<div class="box"><ol>
<li><b>先锁 A/B 级 20 条</b>：可直接作为对量依据，仅需抽核首层/机房层户数差异（序号12/62 差 12 只）。</li>
<li><b>再核 C 级中误差 &gt;50% 的项</b>：序号15/17/18 电线、序号21/22/25 配管、序号29/30/33/37 电缆、序号40 桥架、序号58 接线盒。原因是单张代表图缺少逐回路路径与预留长度，需按系统图回路表在 GQI 中逐条描线。</li>
<li><b>清单本身两处错误需业主确认</b>：序号13 分线箱单位空缺；序号61 40×4 热镀锌扁钢单位误填「只」，应为 m（CAD 实测 1,126.07 m ↔ 清单 1,125）。</li>
<li><b>D 级 2 条按深化设计核定</b>：型钢支架按桥架支架间距 1.5~2m 及管线支吊架计算质量；防火封堵按竖井/防火分区贯穿点数计项。</li>
</ol></div>
</div></body></html>"""

open(OUT, "w", encoding="utf-8").write(doc)
print("saved", OUT)
