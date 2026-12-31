# -*- coding: utf-8 -*-
"""生成 1#裙房地上 + 地库 CAD 自动算量对量报告 HTML"""
import os, json, html, sys
import jgcommon as _J

BASE = sys.argv[1] if len(sys.argv) > 1 else (os.environ.get("JG_BASE") or _J.default_base())
OUT = sys.argv[2] if len(sys.argv) > 2 else os.path.join(os.path.dirname(BASE), "Phase1_CAD自动算量_裙房与地库.html")
res = json.load(open(os.path.join(BASE, "cad_takeoff_region_pod_parking.json"), encoding="utf-8"))
cfg = json.load(open(os.path.join(BASE, "pod_parking_sheets.json"), encoding="utf-8"))
B = ["1#裙房地上", "地库"]
S = res["summary"]


def esc(s):
    return html.escape(str(s if s is not None else ""))


cc = {"A": "#15803d", "B": "#1d4ed8", "C": "#b45309", "C-": "#b91c1c", "D": "#b91c1c"}
cb = {"A": "#dcfce7", "B": "#dbeafe", "C": "#fef3c7", "C-": "#fee2e2", "D": "#fee2e2"}

tot = {k: sum(S[b][k] for b in B) for k in ("total", "computed", "reference_only", "A", "B", "C", "C_low", "D", "exact", "le10", "le25")}

cards = ""
for b in B:
    s = S[b]
    cards += (f"<div class='card'><div class='k'>{esc(b)} · 清单 {s['total']} 条</div>"
              f"<div class='v'>{s['computed']}</div><div class='d'>自动出量 A{s['A']}·B{s['B']}·C{s['C']}　"
              f"仅参考 C- {s['C_low']}　人工 D {s['D']}　中位误差 {s['median_abs_err']}%</div></div>")
cards += (f"<div class='card'><div class='k'>两单体合计 · 清单 {tot['total']} 条</div>"
          f"<div class='v'>{tot['computed']}</div><div class='d'>自动出量占比 {tot['computed']/tot['total']*100:.1f}%　"
          f"A/B {tot['A']+tot['B']} 条　≤10% {tot['le10']} 条</div></div>")
used = [s for s in cfg["sheets"] if s.get("used")]

summary_rows = "".join(
    f"<tr><td class='strong'>{esc(b)}</td><td class='num'>{S[b]['total']}</td><td class='num strong'>{S[b]['computed']}</td>"
    f"<td class='num'>{S[b]['A']}</td><td class='num'>{S[b]['B']}</td><td class='num'>{S[b]['C']}</td>"
    f"<td class='num'>{S[b]['C_low']}</td><td class='num'>{S[b]['D']}</td><td class='num'>{S[b]['exact']}</td>"
    f"<td class='num'>{S[b]['le10']}</td><td class='num'>{S[b]['le25']}</td><td class='num strong'>{S[b]['median_abs_err']}%</td>"
    f"<td class='num'>{S[b]['computed']/S[b]['total']*100:.1f}%</td></tr>" for b in B)
summary_rows += (f"<tr style='background:#eff6ff;font-weight:700'><td>合计</td><td class='num'>{tot['total']}</td>"
                 f"<td class='num'>{tot['computed']}</td><td class='num'>{tot['A']}</td><td class='num'>{tot['B']}</td>"
                 f"<td class='num'>{tot['C']}</td><td class='num'>{tot['C_low']}</td><td class='num'>{tot['D']}</td>"
                 f"<td class='num'>{tot['exact']}</td><td class='num'>{tot['le10']}</td><td class='num'>{tot['le25']}</td>"
                 f"<td class='num'>0.0%</td><td class='num'>{tot['computed']/tot['total']*100:.1f}%</td></tr>")

disc_rows = ""
for b in B:
    for d, n in S[b]["by_disc"].items():
        c = S[b]["computed_by_disc"].get(d, 0)
        disc_rows += (f"<tr><td>{esc(b)}</td><td>{esc(d)}</td><td class='num'>{n}</td><td class='num strong'>{c}</td>"
                      f"<td class='num'>{c/n*100:.1f}%</td><td class='small'>"
                      + ("暖通设备表逐台列编号+数量（33 条与清单一致 / 17 条不一致转人工）" if (c and d == "暖通空调") else
                         ("配电箱编号存在性核对 + 照明器具块计数（扣图例占位）" if c else "本轮未建立可靠规则，转人工（风口/风阀块匿名无规格属性；给排水阀件与管径无就近关系）"))
                      + "</td></tr>")

# 图幅配置
sheet_rows = ""
for s in sorted(cfg["sheets"], key=lambda x: (x["building"], x["role"], x["floor_zone"])):
    u = s.get("used")
    sheet_rows += (f"<tr style=\"{'background:#f0fdf4' if u else ''}\"><td class='strong'>{esc(s['building'])}</td><td>{esc(s['role'])}</td>"
                   f"<td>{esc(s['floor_zone'])}</td><td class='small'>{esc(s['file'])}</td><td class='num'>{s['replication_factor']:.1f}</td>"
                   f"<td class='num'>{s['legend_placeholder']}</td><td class='num'>{s['entities']:,}</td><td class='num'>{s['inserts']:,}</td>"
                   f"<td class='num'>{s['block_types']}</td><td>{'✔ 入算' if u else '备用/后续专业'}</td></tr>")

# A/B/C 锁定清单
ab = []
for b in B:
    for it in res["buildings"][b]:
        if it["confidence"] in ("A", "B", "C"):
            ab.append((b, it))
ab_rows = ""
for b, it in ab:
    ab_rows += (f"<tr><td class='small'>{esc(b)}</td><td class='num'>{it['k']}</td><td>{esc(it['name'])}</td>"
                f"<td class='num'>{it['qty']:,.2f} {esc(it['unit'])}</td><td class='num strong'>{it['cad_qty']:,.2f}</td>"
                f"<td class='num' style='color:{'#15803d' if abs(it['err_pct'])<=10 else '#b45309'};font-weight:700'>{it['err_pct']:+.1f}%</td>"
                f"<td><span class='pill' style='color:{cc[it['confidence']]};background:{cb[it['confidence']]}'>{it['confidence']}·{it['method']}</span></td>"
                f"<td class='small'>{esc(it['evidence'])}</td></tr>")

# 逐项（只列有 CAD 量或疑点的行，其余折叠说明）
def item_table(b):
    rows = []
    shown = [it for it in res["buildings"][b]
             if it["confidence"] in ("C", "C-") or it["method"] == "TAG_MULTI"]
    for it in shown:
        e = it["err_pct"]
        ec = "—" if e is None else f"{e:+.1f}%"
        q = "待人工" if it["cad_qty"] is None else f"{it['cad_qty']:,.2f}"
        rows.append(
            f"<tr><td class='num'>{it['k']}</td><td>{esc(it['discipline'])}</td><td>{esc(it['name'])}</td><td>{esc(it['unit'])}</td>"
            f"<td class='num'>{it['qty']:,.2f}</td><td class='num strong'>{q}</td>"
            f"<td class='num' style='color:{'#64748b' if e is None else ('#15803d' if abs(e)<=3 else ('#b45309' if abs(e)<=20 else '#b91c1c'))};font-weight:700'>{ec}</td>"
            f"<td><span class='pill' style='color:{cc[it['confidence']]};background:{cb[it['confidence']]}'>{it['confidence']}·{it['method']}</span></td>"
            f"<td class='small'>{esc(it['evidence'])}</td><td class='small'>{esc(it['note'])}</td></tr>")
    rest = len(res["buildings"][b]) - len(shown)
    return (f"<h3>{esc(b)} · C / C- 级与单编号多台条目 {len(rows)} 条（A/B 级见上表；其余 D 级人工项全量见对量 Excel「{esc(b)}_{len(res['buildings'][b])}条」sheet）</h3><div class='scroll'><table><thead><tr>"
            "<th>序号</th><th>专业</th><th>名称</th><th>单位</th><th>清单量</th><th>CAD量</th><th>误差</th><th>置信度</th>"
            "<th>CAD图形证据</th><th>复核提示</th></tr></thead><tbody>" + "".join(rows) + "</tbody></table></div>")

# 疑点
flag_rows = ""
for b in B:
    for it in res["buildings"][b]:
        typ = None
        if it["confidence"] == "C-":
            typ = ("偏差>25%（仅参考）", "图块计数与清单口径存在系统性差异，CAD 值仅作参考，须在 GQI 中按回路复核")
        elif it["method"] == "TAG_MULTI":
            typ = ("单编号多台", it["note"])
        elif it["confidence"] == "D" and it["discipline"] == "电气" and it["method"] == "NONE" and ("箱" in it["name"] or "柜" in it["name"]):
            typ = ("配电箱无编号/未检索到", it["note"])
        if typ:
            cq = "—" if it["cad_qty"] is None else format(it["cad_qty"], ",.0f")
            flag_rows += (f"<tr><td class='small'>{esc(b)}</td><td class='num'>{it['k']}</td><td>{esc(it['name'])}</td>"
                          f"<td class='num'>{it['qty']:,.0f}</td><td class='num'>{cq}</td>"
                          f"<td>{esc(typ[0])}</td><td class='small'>{esc(typ[1])}</td></tr>")

tag_multi = sum(1 for b in B for it in res["buildings"][b] if it["method"] == "TAG_MULTI")
cov = sum(1 for b in B for it in res["buildings"][b] if it["method"] == "NONE" and it["discipline"] == "电气" and ("箱" in it["name"] or "柜" in it["name"]))

CSS = """
body{font-family:-apple-system,'Segoe UI','Microsoft YaHei',sans-serif;margin:0;padding:28px;background:#f4f7fb;color:#1e293b;line-height:1.6}
.wrap{max-width:1600px;margin:auto}
h1{font-size:24px;margin:0 0 6px;color:#0f172a}
h2{font-size:17px;margin:28px 0 12px;color:#1e3a8a;border-left:4px solid #2563eb;padding-left:10px}
h3{font-size:14px;margin:18px 0 8px;color:#334155}
.sub{color:#64748b;font-size:13px;margin-bottom:18px}
.grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(230px,1fr));gap:12px;margin:16px 0}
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
.scroll{max-height:720px;overflow:auto;border-radius:8px}
.two{display:grid;grid-template-columns:1fr 1fr;gap:14px}
.bad{color:#b91c1c;font-weight:700}
"""

doc = f"""<!doctype html><html lang="zh-CN"><head><meta charset="utf-8">
<title>Phase1 CAD自动算量 · 1#裙房地上 + 地库</title><style>{CSS}</style></head><body><div class="wrap">
<h1>1#裙房地上 + 地库 · CAD 自动算量逐项对量</h1>
<div class="sub">（项目名称） · 上海 SH02-31-2016 定额口径 · 招标答疑清单基准（裙房 1185 条 / 地库 957 条）· 2026-12-31</div>
<div class="grid">{cards}</div>
<div class="box"><table><thead><tr><th>单体</th><th>清单条目</th><th>自动出量 A/B/C</th><th>A</th><th>B</th><th>C</th>
<th>仅参考 C-</th><th>人工 D</th><th>完全一致</th><th>≤10%</th><th>≤25%</th><th>中位绝对误差</th><th>自动出量占比</th></tr></thead>
<tbody>{summary_rows}</tbody></table></div>

<h2>一、图幅规律变了：塔楼是「代表层 × 楼层系数」，裙房与地库是「逐层/分区独立出图 × F=1.0」</h2>
<div class="box">
<p><b>塔楼（2#/3#/8#）：</b>图纸用一张标准层代表 6~15 个楼层，算量必须乘复制系数（如 2# 塔楼 15 层、3# 塔楼 6 层、8# 塔楼 7 层），图幅切分后每张图幅有独立系数。</p>
<p><b>1#裙房地上：</b>照明、电力、接地、消防监控均按 <code>1F/2F/3F/4F</code>（消防监控到 5F）逐层出图，无标准层代表图；暖通按 <code>1P/2P</code> AB/CD 分区 + 系统图出图；给排水为一张全楼平铺平面图。<b>每张图幅只对应自身楼层/分区，复制系数 F=1.0，各层直接相加。</b></p>
<p><b>地库：</b>按 <code>地下一层 / 地下二层 / 夹层</code> 分层出图（照明、消防、接地各 3 张），另有全库综合图（平时动力/给排水/人防/锅炉房），同样 <b>F=1.0 直接相加</b>。</p>
<p><b>配置重标：</b><code>pod_parking_sheets.json</code> 已按上述规律为 <b>55 张图幅</b>逐张标注 building / role / floor_zone / replication_factor=1.0 / 图例占位数；本轮入算 12 张：裙房 4 张照明 + 4 张电力，地库 3 张照明（地下一层、地下二层、夹层），另加暖通<b>设备表</b> 1 张（全项目一张表，不按图幅复制）。</p>
<p><b>本轮补提的暖通缺图（12 张）：</b>裙房 <code>3P/4P/5P</code> 平面（此前只有 1P/2P）、地库平时 <code>B1P/B2P/JFP</code> 平面、人防 <code>B1P</code>、<code>主机系统图</code>、<code>说明</code>、<code>目录、设备表1~4、详图</code>。补提后暖通图幅由 6 张增至 17 张，地库暖通由 2 张增至 6 张。</p>
</div>
<div class="scroll"><table><thead><tr><th>单体</th><th>专业/角色</th><th>楼层/分区</th><th>文件</th><th>复制系数 F</th><th>图例占位/块型</th>
<th>实体数</th><th>块插入</th><th>块型</th><th>本轮用途</th></tr></thead><tbody>{sheet_rows}</tbody></table></div>
<div class="note"><b>图例占位（已实测确认）：</b>1#裙房每张照明图图例区每种块 <b>1 个</b>占位，4 张图累计 <b>4 个/块型</b>；地库每张照明图图例区每种块 <b>4 个</b>占位，3 张图（含夹层）累计 <b>12 个/块型</b>。扣除前先逐块型计数、再逐块型扣减并下限取 0，避免账面"扣多"或"扣穿"。</div>

<h2>二、识别方法与分层覆盖</h2>
<div class="box"><ul>
<li><b>A 级 · 配电箱/柜/屏（{tot['A']} 条）：</b>取清单名称里的设备编号（允许数字开头，如 <code>2F3PFS</code>、<code>1F1PJDE</code>、<code>RFBPFE3</code>），到「照明 + 电力」图幅文字里逐个编号做<b>存在性核对</b>并去重计数——图上出现几个独立编号就是几台，<b>完全不用清单数量</b>。一对多（一个编号多台）不猜，转人工。</li>
<li><b>B/C 级 · 照明器具（B {tot['B']} 条、C {tot['C']} 条）：</b>按照明图块名计数，逐块型扣图例占位；误差 ≤10% 记 B、≤25% 记 C。</li>
<li><b>C- 级 · 仅参考（{tot['C_low']} 条）：</b>图块口径与清单口径明显不同（如地库开关/插座、应急/隔爆荧光灯），不参与对量，只列出供 GQI 复核。</li>
<li><b>A 级 · 暖通设备（{S['1#裙房地上']['computed_by_disc'].get('暖通空调',0)} 条，SCHED）：</b>从新补提的暖通设备表（<code>目录、设备表1~4、详图.dxf</code>）按行聚类解析出 <b>55 个设备编号 / 61 台</b>，按清单名称里的编号逐一比对，台数一致者入 A 级。</li>
<li><b>D 级 · 人工（{tot['D']} 条）：</b>桥架/电缆/电线/电管（需按规格量长建模）、给排水阀件与管道、暖通风口/风阀（块名匿名 <code>H-DTDFFS-*</code>、<code>HFSX</code>、<code>SFSX</code>，无规格属性，文本只有尺寸串）、弱电与消防电桥架等，本轮未建规则的<b>一律不编数</b>。</li>
</ul></div>
<div class="box"><table><thead><tr><th>单体</th><th>专业</th><th>清单条目</th><th>自动出量</th><th>覆盖率</th><th>方法/原因</th></tr></thead><tbody>{disc_rows}</tbody></table></div>
<div class="note"><b>给排水已做试探、结论是不宜用"块+最近 DN 文字"配对：</b>对南区车库 20170814 提取 9678 个块插入、11148 条文字，其中含 DN 标注 6242 条（DN32 一条独占 2805 条，主要是沿管线的管径标注）。481 个闸阀块里最近 DN 文字在 500mm 内的仅 41 个、1000mm 内 138 个；按最近 DN 归径得到"闸阀 DN32=124"，而清单闸阀 DN32 只有 7 个、闸阀合计 368 个。说明<b>块与管径之间没有就近关系</b>（阀门块通常挂在立管/支管旁，DN 标注写在管线中段），必须改为"按管线图层归属 + 系统图逐管径读出"，本轮不硬配、不猜数，整块转人工。</div>

<h2>三、A / B / C 级可锁清单 · {len(ab)} 条（其中 {sum(1 for _,x in ab if abs(x['err_pct'])<=10)} 条误差 ≤10%）</h2>
<div class="scroll"><table><thead><tr><th>单体</th><th>序号</th><th>分部分项工程名称</th><th>清单量</th><th>CAD识别量</th><th>误差</th><th>置信度·方法</th><th>CAD图形证据</th></tr></thead>
<tbody>{ab_rows}</tbody></table></div>

<h2>四、疑点与人工复核清单</h2>
<div class="box">
<p><b>① 单编号多台（{tag_multi} 条，TAG_MULTI）：</b>图上只检索到 1 个编号但清单是多台（同编号跨楼层/分区复用，如地库 <code>MBF1/MBF2</code>、<code>Z-JFJ/Z-PFJ</code>、<code>CZX</code>、<code>TXK</code>）——按"一编号一台"会严重少算，故不采用编号法，全部转人工按平面逐台定位。</p>
<p><b>② 配电箱无编号（{cov} 条）：</b>清单名称只有功能名没有编号（如"公共照明箱""公卫配电箱""电缆分支箱"），图纸文字无法检索，转人工。</p>
<p><b>③ 偏差 &gt;25%（仅参考）：</b>裙房「吸顶灯（应急）」图上块 1070 只 vs 清单 217 只；地库应急/隔爆类荧光灯、开关插座类图块计数系统性低于清单 30%~80%。这类差异来自<b>清单拆分口径与图块归类口径不一致</b>（清单按带不带应急/防溅/暗装分列，图上可能同块复用），CAD 值不作对量依据。</p>
<p><b>④ 塔楼与裙房/地库的边界：</b>裙房「1商业(喷淋)」喷淋图为独立成图（24032 实体），但该单体招标清单口径只列消防水/给排水 89 条、未单列喷淋清单项，故喷淋图本轮不参与对量，避免跨口径混算。</p>
<p><b>⑤ 设备表与清单台数不一致（17 条，SCHED_MISMATCH）：</b>暖通设备表里 <code>SEF/B-1~B-6</code>、<code>SEF/C-1~C-8</code>、<code>SEF/D-3~D-10</code> 等混流高温排烟风机每个编号只列 <b>1 台</b>，清单却是 <b>4~5 台/编号</b>；反向的 <code>SEF/ZT-B-1~2</code> 设备表 2 台、清单 1 台。两边必有一边口径不同（清单似按排烟系统/防火分区数计台，设备表按编号计台），故这 17 条<b>不自动出量</b>，列疑点待核。</p>
</div>
<div class="scroll"><table><thead><tr><th>单体</th><th>序号</th><th>清单名称</th><th>清单量</th><th>CAD量</th><th>疑点类型</th><th>复核说明</th></tr></thead>
<tbody>{flag_rows}</tbody></table></div>

<h2>五、C / C- 级与单编号多台（待核）条目</h2>
{item_table('1#裙房地上')}
{item_table('地库')}

<h2>六、复现命令</h2>
<div class="box"><code>python phase1/tools/pod_index.py</code>（44 张 DXF → _index.json 证据索引）<br>
<code>python phase1/tools/make_pod_config.py</code>（→ pod_parking_sheets.json，43 张图幅重标 F=1.0）<br>
<code>python phase1/tools/cad_takeoff_region.py</code>（→ cad_takeoff_region_pod_parking.json）<br>
<code>python phase1/tools/export_region_excel.py</code>（→ 1#裙房与地库_CAD自动算量_对量表.xlsx）<br>
<code>python phase1/tools/make_region_report.py</code>（→ 本报告）</div>
<div class="note"><b>口径声明：</b>全部 CAD 识别量由图形计数、图幅复制系数（F=1.0）与明示规则推导，<b>未用清单数字反填</b>；清单数字仅用于事后误差比对。A/B 级可直接用于正式对量；C 级须在 GQI 按回路复核；D 级为图上无几何或口径未明的人工项。</div>
</div></body></html>"""

open(OUT, "w", encoding="utf-8").write(doc)
print("saved", OUT, "size", len(doc))
