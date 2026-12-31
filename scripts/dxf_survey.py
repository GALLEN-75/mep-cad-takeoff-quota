#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""DXF 全图普查：图层、实体类型、块引用、文字标注、图纸单位。
用于机电 CAD 提量前的图纸体检与图层—构件映射配置。
用法: python dxf_survey.py input.dxf -o survey.json
"""
import argparse, collections, json, os, re, sys
import ezdxf


def text_of(e):
    t = e.dxftype()
    try:
        if t == "TEXT":
            return e.dxf.text
        if t == "MTEXT":
            return e.plain_text()
        if t == "ATTRIB":
            return e.dxf.text
        if t == "DIMENSION":
            return e.dxf.get("text", "")
    except Exception:
        return ""
    return ""


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("dxf")
    ap.add_argument("-o", "--output")
    ap.add_argument("--top", type=int, default=40)
    args = ap.parse_args()

    doc = ezdxf.readfile(args.dxf)
    msp = doc.modelspace()
    hdr = doc.header
    units = {
        "INSUNITS": hdr.get("$INSUNITS"),
        "MEASUREMENT": hdr.get("$MEASUREMENT"),
        "LUNITS": hdr.get("$LUNITS"),
        "LUPREC": hdr.get("$LUPREC"),
        "DWGCODEPAGE": hdr.get("$DWGCODEPAGE"),
        "EXTMIN": list(hdr.get("$EXTMIN", (0, 0, 0))),
        "EXTMAX": list(hdr.get("$EXTMAX", (0, 0, 0))),
    }

    layer_counts = collections.Counter()
    ent_counts = collections.Counter()
    layer_ent = collections.defaultdict(collections.Counter)
    block_counts = collections.Counter()
    texts = []
    for e in msp:
        t = e.dxftype()
        lay = e.dxf.get("layer", "0")
        ent_counts[t] += 1
        layer_counts[lay] += 1
        layer_ent[lay][t] += 1
        if t == "INSERT":
            block_counts[e.dxf.name] += 1
            for a in e.attribs:
                tx = text_of(a)
                if tx.strip():
                    texts.append((lay, tx.strip()))
        tx = text_of(e)
        if tx.strip():
            texts.append((lay, tx.strip()))

    # 电气/机电关键标注抽取
    pat = re.compile(
        r"(WDZ|BYJ|YJV|YJY|BV|BVR|JDG|SC\d|KBG|MR\d|CT\d|NH-|ZR-|"
        r"\bAL\d?\b|\bALE\b|\bAP\d?\b|\bAPE\b|\bATD\b|"
        r"DN\d+|BV-\d|RVS|RVVP|KVV|桥架|配电箱|灯具|插座|开关|接地|防雷|应急照明)",
        re.I,
    )
    key_texts = collections.Counter(tx for _, tx in texts if pat.search(tx))
    text_by_layer = collections.Counter(lay for lay, _ in texts)

    result = {
        "file": os.path.basename(args.dxf),
        "dxf_version": doc.dxfversion,
        "header": units,
        "total_entities": sum(ent_counts.values()),
        "entity_types": dict(ent_counts.most_common()),
        "layer_counts": dict(layer_counts.most_common()),
        "layer_entity_top": {
            k: dict(v.most_common(6)) for k, v in
            sorted(layer_ent.items(), key=lambda kv: -sum(kv[1].values()))[:args.top]
        },
        "insert_blocks_top": dict(block_counts.most_common(args.top)),
        "text_count": len(texts),
        "text_by_layer": dict(text_by_layer.most_common(args.top)),
        "key_annotations_top": dict(key_texts.most_common(80)),
    }
    if args.output:
        with open(args.output, "w", encoding="utf-8") as f:
            json.dump(result, f, ensure_ascii=False, indent=2)
    print("file:", result["file"], "ver:", result["dxf_version"], "entities:", result["total_entities"])
    print("header:", units)
    print("top layers:", list(result["layer_counts"].items())[:20])
    print("top blocks:", list(result["insert_blocks_top"].items())[:15])
    print("key annotations:", list(result["key_annotations_top"].items())[:25])


if __name__ == "__main__":
    main()
