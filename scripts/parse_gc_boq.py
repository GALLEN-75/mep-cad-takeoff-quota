# -*- coding: utf-8 -*-
"""
（项目名称） · 招标工程量清单 / 报价表解析器（表头动态定位列）
输入：业主答疑清单（招标空白版 + 投标填报版） .xls
输出：结构化基准 JSON / CSV + 格式规格 profile
"""
import io
import os
import re
import csv
import json
import sys
import xlrd
from collections import Counter
import jgcommon as _J

CN_NUM = "一二三四五六七八九十"
TOP_DISCIPLINES = {
    "给排水工程": "给排水/消防水",
    "电气工程": "电气",
    "暖通工程": "暖通空调",
    "弱电工程": "弱电智能化",
    "消防电工程": "消防电",
}

BLANK_BOQ = os.environ.get("JG_BOQ_BLANK") or ""
PRICED_BOQ = os.environ.get("JG_BOQ_PRICED") or ""
OUT_DIR = os.environ.get("JG_BASE") or _J.default_base()


def cell(s, r, c):
    if r >= s.nrows or c >= s.ncols:
        return ""
    v = s.cell_value(r, c)
    if isinstance(v, float) and v.is_integer():
        return int(v)
    return v


def sval(s, r, c):
    v = cell(s, r, c)
    return str(v).strip().replace("\n", " ") if v != "" else ""


def fval(s, r, c):
    v = cell(s, r, c)
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def is_seq(v):
    if isinstance(v, (int, float)):
        return True
    return bool(re.match(r"^\d+(\.\d+)?$", str(v).strip()))


DEFAULT_MAP = {
    "sheet_bill_pattern": r"^表3-1-(\d)$",
    "sheet_cost_pattern": r"^表4-1-(\d)$",
    "header_scan_rows": 8,
    "header_rows_max": 3,
    "columns": {
        "seq": [r"^序号$", r"^序号"],
        "name": [r"分部分项工程名称", r"项目名称", r"清单名称"],
        "brand": [r"型号及品牌", r"品牌"],
        "work": [r"工作内容", r"项目特征"],
        "unit": [r"^单位$", r"计量单位"],
        "qty": [r"a[:：]单套工程量", r"工程量", r"数量"],
        "price": [r"b[：:].*不含税综合单价", r"不含税综合单价"],
        "amount": [r"c=a×b", r"c=a\*b", r"不含税小计"],
        "owner_mat": [r"e=d×a", r"甲供材.*小计"],
        "unit_vat": [r"f[:：]增值税", r"增值税"],
        "vat_amount": [r"g=f\*a", r"增值税小计"],
    },
    "disciplines": {
        "给排水工程": "给排水/消防水", "电气工程": "电气", "暖通工程": "暖通空调",
        "弱电工程": "弱电智能化", "消防电工程": "消防电",
        "通风与空调工程": "暖通空调", "消防工程": "消防电",
    },
}


def load_colmap():
    """列映射与识别规则：rules/boq_column_map.json（可用环境变量 JG_BOQ_MAP 指向其他配置）。"""
    p = os.environ.get("JG_BOQ_MAP") or os.path.join(
        os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "rules", "boq_column_map.json")
    m = {}
    if os.path.exists(p):
        try:
            m = json.load(open(p, encoding="utf-8"))
        except Exception as e:
            print("警告：列映射读取失败，使用内置默认：", e)
    out = dict(DEFAULT_MAP)
    for k in ("sheet_bill_pattern", "sheet_cost_pattern", "header_scan_rows", "header_rows_max"):
        if k in m:
            out[k] = m[k]
    out["columns"] = dict(DEFAULT_MAP["columns"])
    out["columns"].update(m.get("columns") or {})
    out["disciplines"] = dict(DEFAULT_MAP["disciplines"])
    out["disciplines"].update(m.get("disciplines") or {})
    return out


COLMAP = load_colmap()
HEADER_HINTS = ("分部分项工程名称", "项目名称", "清单名称", "单位", "工程量", "综合单价", "序号", "供应价", "安装费")


def detect_header_row(sheet, max_scan=None):
    """在表头区找真正的表头行：命中关键词最多的一行（标题行不算）。"""
    max_scan = max_scan or int(COLMAP.get("header_scan_rows", 8))
    best_r, best_score = 0, -1
    for r in range(min(max_scan, sheet.nrows)):
        row = " ".join(sval(sheet, r, c) for c in range(sheet.ncols))
        score = sum(1 for k in HEADER_HINTS if k in row)
        if score > best_score:
            best_r, best_score = r, score
    return best_r if best_score >= 2 else 0


def header_cols(sheet, start=0, rmax=4):
    """把多行表头按列拼接，返回 {col: 合并文本}；遇到第一条数据行（首列是数字且有名称）即停止。"""
    out = {c: [] for c in range(sheet.ncols)}
    for r in range(start, min(start + rmax, sheet.nrows)):
        if r > start and is_seq(sval(sheet, r, 0)) and fval(sheet, r, 1) is not None:
            break
        for c in range(sheet.ncols):
            v = sval(sheet, r, c)
            if v:
                out[c].append(v)
    return {c: " ".join(v).strip() for c, v in out.items()}


def locate(hcols, pattern, exclude=None):
    rx = re.compile(pattern)
    for c in sorted(hcols):
        t = hcols[c]
        if rx.search(t) and (not exclude or not re.search(exclude, t)):
            return c
    return None


def locate_role(hcols, role, default=None):
    for pat in COLMAP["columns"].get(role, []):
        c = locate(hcols, pat)
        if c is not None:
            return c
    return default


def parse_one(path, priced=False):
    wb = xlrd.open_workbook(path, logfile=io.StringIO())
    items = []
    buildings = {}
    bill_rx = re.compile(COLMAP["sheet_bill_pattern"])
    used_idx = set()
    for sheet in wb.sheets():
        name = sheet.name.strip()
        m = bill_rx.match(name)
        if not m:
            continue
        idx = int(m.group(1)) if m.groups() and str(m.group(1)).isdigit() else None
        if idx is None or idx in used_idx:
            idx = (max(used_idx) + 1) if used_idx else 1
        used_idx.add(idx)
        title = sval(sheet, 0, 0)
        bm = re.search(r"（([^）]*安装工程)）", title)
        building = bm.group(1).replace("安装工程", "") if bm else f"单体{idx}"
        buildings[idx] = building
        hdr = detect_header_row(sheet)
        h = header_cols(sheet, hdr, int(COLMAP.get("header_rows_max", 3)))
        c_seq = locate_role(h, "seq", 0)
        c_name = locate_role(h, "name", 1)
        c_brand = locate_role(h, "brand")
        c_work = locate_role(h, "work")
        c_unit = locate_role(h, "unit")
        c_qty = locate_role(h, "qty")
        c_price = locate_role(h, "price")
        c_amt = locate_role(h, "amount")
        c_omat = locate_role(h, "owner_mat")
        c_uvat = locate_role(h, "unit_vat")
        c_vat = locate_role(h, "vat_amount")
        disc_map = COLMAP["disciplines"]
        cur_disc, cur_sub = None, ""
        for r in range(hdr + 1, sheet.nrows):
            c0 = sval(sheet, r, c_seq)
            c1 = sval(sheet, r, c_name)
            if c0 in CN_NUM and c1 in disc_map:
                cur_disc = disc_map[c1]
                cur_sub = ""
                continue
            if c1 in ("合计", "甲供材合计", "小计") or c0 in ("合计", "甲供材合计"):
                continue
            if not is_seq(c0):
                if c1 and not sval(sheet, r, c_unit) and fval(sheet, r, c_qty) is None:
                    if c1 != building and len(c1) < 30 and not re.search(r"[，,。；;]", c1):
                        cur_sub = c1
                continue
            qty = fval(sheet, r, c_qty)
            if qty is None or not c1:
                continue
            rec = {
                "building_id": idx, "building": building, "sheet": name,
                "row": r + 1, "seq": fval(sheet, r, c_seq),
                "discipline": cur_disc or "未分类", "subsection": cur_sub,
                "name": c1, "brand": sval(sheet, r, c_brand),
                "work_content": sval(sheet, r, c_work),
                "unit": sval(sheet, r, c_unit), "qty": qty,
            }
            if priced:
                rec["unit_price_ex_tax"] = fval(sheet, r, c_price)
                rec["amount_ex_tax"] = fval(sheet, r, c_amt)
                rec["owner_supply_mat_fee"] = fval(sheet, r, c_omat)
                rec["unit_vat"] = fval(sheet, r, c_uvat)
                rec["vat_amount"] = fval(sheet, r, c_vat)
            items.append(rec)

    cost = {}
    if priced:
        for sheet in wb.sheets():
            m = re.match(COLMAP["sheet_cost_pattern"], sheet.name.strip())
            if not m:
                continue
            idx = int(m.group(1)) if m.groups() and str(m.group(1)).isdigit() else 1
            hdr2 = detect_header_row(sheet)
            h = header_cols(sheet, hdr2, 4)
            cols = {
                "supply_price": locate(h, r"c:供应价\(元\)"),
                "unpriced_mat": locate(h, r"a:未计价材料价"),
                "loss_rate": locate(h, r"b:损耗率"),
                "supply_vat": locate(h, r"d:供应价增值税"),
                "install_fee": locate(h, r"e:安装费\(元\)"),
                "labor": locate(h, r"f:人工费"),
                "aux_mat": locate(h, r"g:辅材费"),
                "machine": locate(h, r"h:机械使用费用"),
                "mgmt": locate(h, r"i:管理费"),
                "profit": locate(h, r"j:利润"),
                "install_vat": locate(h, r"k:安装费增值税"),
                "unit_price_ex_tax": locate(h, r"l:不含税综合单价"),
                "owner_mat_price": locate(h, r"n:甲供材主材材料价"),
                "owner_mat_loss": locate(h, r"o:甲供材主材损耗率"),
                "owner_mat_fee": locate(h, r"m:主材费"),
                "unit_price_incl_tax": locate(h, r"p:不含税综合单价"),
                "vat_unit": locate(h, r"r:增值税"),
            }
            for r in range(hdr2 + 1, sheet.nrows):
                seq = fval(sheet, r, 0)
                name = sval(sheet, r, 1)
                if seq is None or not name:
                    continue
                cost[(idx, seq, name)] = {k: fval(sheet, r, c) if c is not None else None
                                          for k, c in cols.items()}
        for it in items:
            c = cost.get((it["building_id"], it["seq"], it["name"]))
            if c:
                p = c.get("unit_price_ex_tax")
                if p is None or it.get("unit_price_ex_tax") is None or abs(p - it["unit_price_ex_tax"]) < 0.01:
                    it["cost_breakdown"] = c
    return items, buildings


def main():
    global BLANK_BOQ, PRICED_BOQ, OUT_DIR
    blank_path = sys.argv[1] if len(sys.argv) > 1 else BLANK_BOQ
    priced_path = sys.argv[2] if len(sys.argv) > 2 else PRICED_BOQ
    out_dir = sys.argv[3] if len(sys.argv) > 3 else OUT_DIR
    if not blank_path:
        print("请给出招标清单路径：python parse_gc_boq.py <招标空白清单.xls> [报价清单.xls] [输出目录]（或设 JG_BOQ_BLANK / JG_BOQ_PRICED）")
        sys.exit(2)
    if not os.path.exists(blank_path):
        print("清单文件不存在：", blank_path)
        sys.exit(2)
    os.makedirs(out_dir, exist_ok=True)
    BLANK_BOQ, PRICED_BOQ, OUT_DIR = blank_path, priced_path, out_dir
    blank, buildings = parse_one(BLANK_BOQ, priced=False)
    priced = []
    if PRICED_BOQ and os.path.exists(PRICED_BOQ):
        priced, _ = parse_one(PRICED_BOQ, priced=True)
    else:
        print("未提供报价表（或路径不存在），只生成空白清单基准：", PRICED_BOQ or "（空）")
    pmap = {(p["building_id"], p["seq"], p["name"]): p for p in priced}
    matched = 0
    for it in blank:
        p = pmap.get((it["building_id"], it["seq"], it["name"]))
        if p and abs(p["qty"] - it["qty"]) < 1e-6:
            it.update({k: p[k] for k in ("unit_price_ex_tax", "amount_ex_tax",
                                        "owner_supply_mat_fee", "unit_vat", "vat_amount",
                                        "cost_breakdown") if k in p})
            matched += 1
        else:
            it["qty_mismatch_with_priced"] = True
    print(f"blank items: {len(blank)} | priced items: {len(priced)} | matched: {matched}")
    with_breakdown = sum(1 for it in blank if "cost_breakdown" in it)
    print("cost_breakdown matched:", with_breakdown)

    json.dump({"source": BLANK_BOQ, "priced_source": PRICED_BOQ,
               "buildings": buildings, "items": blank},
              open(os.path.join(OUT_DIR, "gc_boq_baseline.json"), "w", encoding="utf-8"),
              ensure_ascii=False, indent=1)

    cols = ["building_id", "building", "discipline", "subsection", "seq", "name",
            "brand", "work_content", "unit", "qty", "unit_price_ex_tax",
            "amount_ex_tax", "vat_amount", "sheet", "row"]
    with open(os.path.join(OUT_DIR, "gc_boq_baseline.csv"), "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=cols, extrasaction="ignore")
        w.writeheader()
        w.writerows(blank)

    by_disc = Counter(it["discipline"] for it in blank)
    by_build = Counter(it["building"] for it in blank)
    by_unit = Counter(it["unit"] for it in blank)
    by_brand = Counter(it["brand"] for it in blank)
    priced_rows = [it for it in blank if it.get("amount_ex_tax") is not None]
    total_ex = sum(it["amount_ex_tax"] or 0 for it in priced_rows)
    total_vat = sum(it["vat_amount"] or 0 for it in priced_rows)
    profile = {
        "project": "（项目名称）（上海，机电总包，招标答疑清单）",
        "format_type": "业主招标工程量清单 / 综合单价分析表（非广联达GQI工程量汇总表）",
        "blank_source": BLANK_BOQ, "priced_source": PRICED_BOQ,
        "vat_rate": 0.10, "building_count": len(buildings), "buildings": buildings,
        "item_count": len(blank), "priced_item_count": len(priced_rows),
        "priced_total_ex_tax": round(total_ex, 2),
        "priced_total_vat": round(total_vat, 2),
        "priced_total_incl_tax": round(total_ex + total_vat, 2),
        "disciplines": dict(by_disc), "by_building": dict(by_build),
        "units": dict(by_unit.most_common()),
        "brand_supply_mode": dict(by_brand.most_common()),
        "column_schema_表3_1": [
            "序号", "分部分项工程名称", "型号及品牌", "工作内容", "单位",
            "a:单套工程量", "b:不含税综合单价", "c=a×b:不含税小计",
            "d:甲供材主材费", "e=d×a:甲供材材料费小计", "f:增值税", "g=f*a:增值税小计", "备注"
        ],
        "column_schema_表4_1": [
            "c:供应价 = a:未计价材料价 × (1 + b:损耗率)", "d:供应价增值税",
            "e:安装费 = f:人工费 + g:辅材费 + h:机械使用费 + i:管理费 + j:利润",
            "k:安装费增值税", "l:不含税综合单价 = c + e",
            "m:甲供材主材费 = n:甲供材主材材料价 × (1 + o:损耗率)",
            "p:不含税综合单价 = l + m", "r:增值税 = d + k（甲供材未计价）"
        ],
        "key_rules": [
            "计量口径为「单套工程量」，即按整套招标图纸一次计量，非按每一张平面图重复累加",
            "清单项以「产品/构件描述 + 规格型号」命名，无 12 位清单编码、无地区定额子目号",
            "甲供材（PVC/PPR管、配电箱等）在综合单价中单列主材费，安装费单独组价",
            "工作内容把支吊架、套管、保温、开槽修复、防火封堵、接线等附项并入主项，不另立清单",
            "单位体系：m / 个 / 台 / 套 / 只 / ㎡ / kg / 系统 / 项；暖通风管按 ㎡、风口按 个/套",
            "注意：不同单体表3-1-x 列数不同（14/15/16/17 列），须按表头文字动态定位列"
        ]
    }
    json.dump(profile, open(os.path.join(OUT_DIR, "gc_boq_profile.json"), "w", encoding="utf-8"),
              ensure_ascii=False, indent=1)
    print("disciplines:", dict(by_disc))
    print("by_building:", dict(by_build))
    print("units:", dict(by_unit.most_common()))
    print("priced total ex/vat/in:", profile["priced_total_ex_tax"],
          profile["priced_total_vat"], profile["priced_total_incl_tax"])


if __name__ == "__main__":
    main()
