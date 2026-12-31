import ezdxf, collections, os, json, re
import jgcommon as _J
D=os.path.join(_J.default_base(),"dxf_pod")
P=_J.default_base()
def tally(files):
    agg=collections.defaultdict(collections.Counter)
    for fn in files:
        doc=ezdxf.readfile(os.path.join(D,fn)); m=doc.modelspace()
        for e in m.query("INSERT"):
            n=e.dxf.name
            if n.startswith("H-DTDFFS"):
                w=round(abs(e.dxf.xscale)); h=round(abs(e.dxf.yscale))
                agg[n][(min(w,h),max(w,h))]+=1
    return agg
def boq_cat(building):
    boq=json.load(open(os.path.join(P,"gc_boq_baseline.json"),encoding="utf-8"))["items"]
    cats=collections.defaultdict(collections.Counter)
    names=collections.Counter()
    for x in boq:
        if x["building"]!=building or x["discipline"]!="暖通空调": continue
        nm=x["name"]
        if not any(k in nm for k in ("风口","散流","百叶","排烟口")): continue
        if "风阀" in nm and "风口" not in nm: continue
        m=re.search(r"(\d+)[\*xX](\d+)|D(\d+)", nm)
        if not m:
            cat=re.sub(r"[0-9.]+平?方?米?$","",nm).strip()
            cats[cat][("面积","m2")]+=x["qty"]; continue
        if m.group(3):
            a=b=int(m.group(3)); cat=nm[:m.start()].strip()
        else:
            a,b=int(m.group(1)),int(m.group(2)); cat=nm[:m.start()].strip()
        # 含“带风阀”的归到后缀类
        cats[cat][(min(a,b),max(a,b))]+=x["qty"]
    return cats
if __name__=="__main__":
    import sys
    building=sys.argv[1]; files=sys.argv[2:]
    agg=tally(files); cats=boq_cat(building)
    print("######## 清单口径:",building)
    for cat,cnt in cats.items():
        print(f"  [{cat}] 合计 {sum(cnt.values()):.0f}")
    print("######## 块 vs 清单 重叠（按尺寸一致的数量求和）")
    for cat,cnt in cats.items():
        best=[]
        for bn,c in agg.items():
            ov=sum(min(v,cnt[k]) for k,v in c.items() if k in cnt)
            tot=sum(c.values())
            best.append((ov,bn,tot))
        best.sort(reverse=True)
        print(f"== {cat} (清单 {sum(cnt.values()):.0f}) → 最佳块: "+", ".join(f"{bn} ov={ov:.0f}/{tot}" for ov,bn,tot in best[:4]))
