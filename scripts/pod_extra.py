# -*- coding: utf-8 -*-
"""补提暖通缺图：从嵌套 zip 取出 top-level DWG 并转为 DXF（裙房 3P/4P/5P、地库平时 B1P/B2P/JFP、人防 B1P、设备表等）"""
import os, re, sys, zipfile, subprocess, glob
import jgcommon as _J

SRC = os.environ.get("JG_RAW_DWG") or os.path.join(_J.default_base(), "raw_dwg")
RAW = os.path.join(_J.default_base(), "raw_pod")
DXF = os.path.join(_J.default_base(), "dxf_pod")
EXE = _J.find_dwg2dxf()

WANT = [
    "1#商业-3P-AB.dwg", "1#商业-3P-CD.dwg", "1#商业-4P-AB.dwg", "1#商业-4P-CD.dwg", "1#商业-5P-CD.dwg",
    "南区地下车库-B1P(平时平面)20170111.dwg", "南区地下车库-B2P(平时平面)20170111.dwg",
    "南区地下车库-JFP(20161105).dwg", "南区地下车库-B1P(20161018)BD.dwg",
    "目录、设备表1~4、详图.dwg", "主机系统图.dwg", "说明.dwg",
]

def decode(n):
    try:
        return n.encode("cp437").decode("gbk")
    except Exception:
        return n

def find_dwg(want):
    """在 SRC 下递归找同名 dwg（先找散文件，再找 zip 内）"""
    for root, dirs, files in os.walk(SRC):
        for f in files:
            if f == want:
                return ("file", os.path.join(root, f))
    for zipf in glob.glob(os.path.join(SRC, "**", "*.zip"), recursive=True):
        try:
            zf = zipfile.ZipFile(zipf)
        except Exception:
            continue
        for i, zi in enumerate(zf.infolist()):
            nm = decode(zi.filename)
            base = nm.replace("\\", "/").split("/")[-1]
            if base == want and "/" not in nm.strip("/"):
                return ("zip", zipf, zi.filename)
        # 有些 zip 层级多一层，退一步按 basename 匹配最浅路径
        cand = []
        for zi in zf.infolist():
            nm = decode(zi.filename)
            base = nm.replace("\\", "/").split("/")[-1]
            if base == want:
                cand.append((nm.count("/"), zi.filename))
        if cand:
            cand.sort()
            return ("zip", zipf, cand[0][1])
    return None

def main():
    ok = 0
    for w in WANT:
        tgt = os.path.join(RAW, w)
        if not os.path.exists(tgt):
            r = find_dwg(w)
            if not r:
                print("NOT FOUND", w); continue
            if r[0] == "file":
                import shutil; shutil.copy2(r[1], tgt)
            else:
                _, zipf, member = r
                zf = zipfile.ZipFile(zipf)
                with open(tgt, "wb") as f:
                    f.write(zf.read(member))
            print("extracted", w, os.path.getsize(tgt))
        o = os.path.join(DXF, w.replace(".dwg", ".dxf"))
        if not os.path.exists(o):
            subprocess.run([EXE, "-y", "-o", o, tgt], check=False,
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        if os.path.exists(o):
            ok += 1
            print("dxf ok", os.path.basename(o), os.path.getsize(o))
        else:
            print("dxf FAIL", w)
    print("done", ok, "/", len(WANT))

if __name__ == "__main__":
    main()
