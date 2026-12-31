# -*- coding: utf-8 -*-
"""生成 2#塔楼 三专业 CAD 自动算量对量报告 HTML"""
import os, json, html, sys
import jgcommon as _J

BASE = sys.argv[1] if len(sys.argv) > 1 else (os.environ.get("JG_BASE") or _J.default_base())
OUT = sys.argv[2] if len(sys.argv) > 2 else os.path.join(os.path.dirname(BASE), "Phase1_CAD自动算量_2号楼三专业122条.html")
DISC = [
    ("电气", "cad_takeoff_tower2_elec.json", "2#楼.dwg", "E-10-01~12 电气平面图 + 配电箱系统图 / 配电干线示意图"),
    ("给排水/消防水", "cad_takeoff_tower2_plumbing.json", "2#楼给排水_t3.dwg", "P1 设备夹层、P2 四层、P3 五~十八层、P4 机房层 + S1/S2/S3 系统图"),
    ("暖通空调", "cad_takeoff_tower2_hvac.json", "暖通 2#.dwg", "M-10-03 机房层通风平面图 + 核心筒/卫生间通风单元与风机房大样"),
]
DATA = [(n, json.load(open(os.path.join(BASE, f), encoding="utf-8")), dwg, desc)
        for n, f, dwg, desc in DISC]


def esc(s):
    return html.escape(str(s if s is not None else ""))


cc = {"A": "#15803d", "B": "#1d4ed8", "C": "#b45309", "D": "#b91c1c"}
cb = {"A": "#dcfce7", "B": "#dbeafe", "C": "#fef3c7", "D": "#fee2e2"}

all_err = sorted(x["abs_err_pct"] for _, d, _, _ in DATA for x in d["items"] if x["abs_err_pct"] is not None)
tot_items = sum(d["summary"]["total_items"] for _, d, _, _ in DATA)
tot_rec = sum(d["summary"]["recognized"] for _, d, _, _ in DATA)
tot_ab = sum(d["summary"]["AB_count"] for _, d, _, _ in DATA)
tot_ab_ok = sum(d["summary"]["AB_le_10pct"] for _, d, _, _ in DATA)

cards = "".join(
    f"<div class='card'><div class='k'>{esc(n)}</div><div class='v'>{d['summary']['recognized']}/{d['summary']['total_items']}</div>"
    f"<div class='d'>自动出量/总条目 · 人工 {d['summary']['pending']} · 中位误差 {d['summary']['median_abs_err_pct']}%</div></div>"
    for n, d, _, _ in DATA)

summary_rows = "".join(
    f"<tr><td class='strong'>{esc(n)}</td><td>{d['summary']['total_items']}</td><td>{d['summary']['recognized']}</td>"
    f"<td>{d['summary']['pending']}</td><td>{d['summary']['exact_or_le_3pct']}</td><td>{d['summary']['le_10pct']}</td>"
    f"<td class='strong'>{d['summary']['median_abs_err_pct']}%</td><td>{d['summary']['AB_count']}</td>"
    f"<td>{d['summary']['AB_le_10pct']}</td><td class='small'>{esc(dwg)}</td></tr>"
    for n, d, dwg, _ in DATA)
summary_rows += (f"<tr style='background:#eff6ff;font-weight:700'><td>合计 / 总体</td><td>{tot_items}</td>"
                 f"<td>{tot_rec}</td><td>{tot_items-tot_rec}</td>"
                 f"<td>{sum(d['summary']['exact_or_le_3pct'] for _,d,_,_ in DATA)}</td>"
                 f"<td>{sum(d['summary']['le_10pct'] for _,d,_,_ in DATA)}</td>"
                 f"<td>{round(all_err[len(all_err)//2],2)}%</td><td>{tot_ab}</td><td>{tot_ab_ok}</td><td>统一分层引擎</td></tr>")

# A/B 级锁定清单
ab_rows = []
for n, d, _, _ in DATA:
    for it in d["items"]:
        if it["confidence"] in ("A", "B") and it["err_pct"] is not None:
            ab_rows.append((n, it))
ab_html = "".join(
    f"<tr><td>{esc(n)}</td><td class='num'>{it['seq']}</td><td>{esc(it['name'])}</td>"
    f"<td class='num'>{it['boq_qty']:,.2f} {esc(it['unit'])}</td><td class='num strong'>{it['cad_qty']:,.2f}</td>"
    f"<td class='num' style='color:{cc[it['confidence']]};font-weight:700'>{it['err_pct']:+.1f}%</td>"
    f"<td><span class='pill' style='color:{cc[it['confidence']]};background:{cb[it['confidence']]}'>{it['confidence']}·{it['method']}</span></td>"
    f"<td class='small'>{esc(it['factor_basis'])}</td></tr>" for n, it in ab_rows)

sections = []
for n, d, dwg, desc in DATA:
    s, items = d["summary"], d["items"]
    rows = []
    for it in items:
        e = it["err_pct"]
        ec = "#15803d" if (e is not None and abs(e) <= 3) else ("#b45309" if (e is not None and abs(e) <= 20) else "#b91c1c")
        es = "—" if e is None else f"{e:+.1f}%"
        q = "待人工" if it["cad_qty"] is None else f"{it['cad_qty']:,.2f}"
        rows.append(
            f"<tr><td class='num'>{it['seq']}</td><td>{esc(it['name'])}</td><td>{esc(it['unit'])}</td>"
            f"<td class='num'>{it['boq_qty']:,.2f}</td><td class='num strong'>{q}</td>"
            f"<td class='num' style='color:{ec};font-weight:700'>{es}</td>"
            f"<td><span class='pill' style='color:{cc[it['confidence']]};background:{cb[it['confidence']]}'>{it['confidence']}·{it['method']}</span></td>"
            f"<td class='small'>{esc(it['factor_basis'])}</td><td class='small'>{esc(it['note'])}</td></tr>")
    sheet_rows = "".join(
        f"<tr><td class='strong'>{sid}</td><td>{esc(v.get('guess',''))}</td><td class='num'>{v['blocks']}</td>"
        f"<td class='small'>{esc(', '.join(f'{k}:{w}' for k,w in list(v['wire_m'].items())[:4]) or '—')}</td></tr>"
        for sid, v in s["sheets"].items())
    sections.append(f"""
<h2>{esc(n)} · {s['total_items']} 条逐项对量</h2>
<div class='box'><b>图源：</b><code>{esc(dwg)}</code>　<b>图幅：</b>{esc(desc)}<br>
<b>分层统计：</b>A {s['by_confidence'].get('A',0)} · B {s['by_confidence'].get('B',0)} ·
C {s['by_confidence'].get('C',0)} · D {s['by_confidence'].get('D',0)}
　|　<b>误差≤3%：</b>{s['exact_or_le_3pct']}　<b>≤10%：</b>{s['le_10pct']}　<b>中位误差：</b>{s['median_abs_err_pct']}%</div>
<h3>图幅切分实测</h3>
<table><thead><tr><th>图幅</th><th>推定图名 / 功能区</th><th>块插入数</th><th>主要线长(m)</th></tr></thead>
<tbody>{sheet_rows}</tbody></table>
<h3>逐项算量结果</h3>
<div class='scroll'><table><thead><tr><th>序号</th><th>分部分项工程名称</th><th>单位</th>
<th>清单量</th><th>CAD识别量</th><th>误差</th><th>置信度</th><th>系数 / 依据</th><th>复核提示</th></tr></thead>
<tbody>{''.join(rows)}</tbody></table></div>
""")

CSS = """
body{font-family:-apple-system,'Segoe UI','Microsoft YaHei',sans-serif;margin:0;padding:28px;background:#f4f7fb;color:#1e293b;line-height:1.6}
.wrap{max-width:1500px;margin:auto}
h1{font-size:24px;margin:0 0 6px;color:#0f172a}
h2{font-size:17px;margin:28px 0 12px;color:#1e3a8a;border-left:4px solid #2563eb;padding-left:10px}
h3{font-size:14px;margin:18px 0 8px;color:#334155}
.sub{color:#64748b;font-size:13px;margin-bottom:18px}
.grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:12px;margin:16px 0}
.card{background:#fff;border:1px solid #e2e8f0;border-radius:10px;padding:14px 16px;box-shadow:0 1px 3px rgba(15,23,42,.04)}
.card .k{font-size:12px;color:#64748b}.card .v{font-size:24px;font-weight:700;color:#1e3a8a;margin-top:2px}
.card .d{font-size:11px;color:#94a3b8}
table{width:100%;border-collapse:collapse;background:#fff;font-size:12px;border:1px solid #e2e8f0;border-radius:8px;overflow:hidden}
th{background:#1e3a8a;color:#fff;text-align:left;padding:8px 7px;font-weight:600;position:sticky;top:0}
td{padding:6px 7px;border-top:1px solid #eef2f7;vertical-align:top}
tr:nth-child(even) td{background:#fafcff}
.num{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap}
.strong{font-weight:700}.small{font-size:11px;color:#475569}
.pill{display:inline-block;padding:2px 7px;border-radius:10px;font-size:11px;font-weight:700;white-space:nowrap}
.note{background:#fffbeb;border:1px solid #fde68a;border-radius:8px;padding:12px 16px;font-size:13px;color:#92400e;margin:14px 0}
.box{background:#fff;border:1px solid #e2e8f0;border-radius:10px;padding:14px 16px;margin:12px 0;font-size:13px}
ul{margin:6px 0;padding-left:20px}li{margin:4px 0}
code{background:#f1f5f9;padding:1px 5px;border-radius:4px;font-size:12px}
.scroll{max-height:760px;overflow:auto;border-radius:8px}
"""

doc = f"""<!doctype html><html lang="zh-CN"><head><meta charset="utf-8">
<title>Phase1 CAD自动算量 · 2#塔楼三专业122条</title><style>{CSS}</style></head><body><div class="wrap">
<h1>2#塔楼三专业 CAD 自动算量 · 122 条逐项对量</h1>
<div class="sub">（项目名称） · 上海 SH02-31-2016 定额口径 · 业主招标清单基准 · 2026-12-31</div>
<div class="grid">{cards}</div>
<div class="box"><table><thead><tr><th>专业</th><th>条目</th><th>自动出量</th><th>人工</th>
<th>≤3%</th><th>≤10%</th><th>中位绝对误差</th><th>A/B条数</th><th>A/B≤10%</th><th>CAD 图源</th></tr></thead>
<tbody>{summary_rows}</tbody></table></div>
<div class="note"><b>口径声明：</b>全部 CAD 识别量由图形实测、图名复制系数与明示规则推导，<b>未用清单数字反填</b>。
A 级（唯一编号/精确标注/无重复块）与 B 级（块计数×明示系数）可直接用于正式对量；C 级为可解释几何/规则估算，须在 GQI 中按系统逐回路复核；D 级为图上无几何或质量属性的人工项。</div>
<h2>A / B 级可锁清单 · {len(ab_rows)} 条（其中 {sum(1 for _,x in ab_rows if abs(x['err_pct'])<=10)} 条误差 ≤10%）</h2>
<div class="scroll"><table><thead><tr><th>专业</th><th>序号</th><th>分部分项工程名称</th><th>清单量</th>
<th>CAD识别量</th><th>误差</th><th>置信度</th><th>系数 / 依据</th></tr></thead>
<tbody>{ab_html}</tbody></table></div>
<h2>三专业核心识别证据</h2>
<div class="box"><ul>
<li><b>电气：</b>系统图唯一编号（MGE4~18、MG4~18、4FPM、5~18FPM、PTE1、PFE）精确锁定 10 项；代表层块计数×楼层系数（15/6/7）锁定设备；WIRE/CMTB 图层中心线长×规格频次权重估算管线。</li>
<li><b>给排水：</b>标准层 <code>P-WATE-VPIP</code> 圆点 30 个/层 × 15 层 = 450 只冷水表（0%）；P4 屋面雨水斗 8 块（0%）；平/系统图阀门去重后自动排气阀 6、止回阀 2、Y型除污器 2、软接头 4 精确命中。</li>
<li><b>暖通：</b>图面「导管式通风扇 23台」+「30台」= 53 套（0%）；3 台混流风机标注 ÷2 对称单元（0%）；M.V.D(400x400) 3 处（0%）；格栅风口 SFSX 20、多叶送风口 14。</li>
<li><b>跨专业防误计：</b>给排水「截止阀小50」18 个全在 S2 消防系统图，已排除；暖通图「附防虫网」属通风专业，未并入给排水防虫网。</li>
</ul></div>
{''.join(sections)}
</div></body></html>"""
open(OUT, "w", encoding="utf-8").write(doc)
print("saved", OUT, "size", len(doc))
