# -*- coding: utf-8 -*-
"""环境自检 / 一键安装依赖。

用法：
    python bootstrap.py            # 只检查，不改环境（退出码 0=全部通过，1=有缺项）
    python bootstrap.py --install  # 缺包时用 pip 安装（默认联网）
    python bootstrap.py --install --offline   # 用技能包 wheels/ 离线安装
    python bootstrap.py --fetch-runtime       # 从发布页下载完整包，补齐 bin/ 与 wheels/（精简包用）
    python bootstrap.py --fetch-runtime 本地完整包.zip   # 或用本地/自定义 URL 的完整包
    python bootstrap.py --json     # 输出 JSON（给 jgcalc 用）

检查项：Python 版本、ezdxf / openpyxl / xlrd、dwg2dxf 转换器、规则与模板完整性。
"""
import os, sys, json, subprocess, importlib, argparse

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.dirname(HERE)
sys.path.insert(0, HERE)
import jgcommon as J  # noqa: E402

MODULES = [("ezdxf", "ezdxf"), ("openpyxl", "openpyxl"), ("xlrd", "xlrd")]
MIN_PY = (3, 10)
REQ_FILE = os.path.join(SKILL, "requirements.txt")
# 精简包不含运行时（bin/ + wheels/，约 27MB，平台技能包限 3MB）；需要时从发布页完整包补齐
RUNTIME_PAGE = "https://mechanical-cad-takeoff.app.workbuddy.host/"
RUNTIME_SHARE = "I6WXN5BLJZ"
RUNTIME_ZIP = "机电CAD算量与定额套用-v%s.zip" % J.VERSION
RUNTIME_SUBDIRS = ("bin", "wheels")


def page_url():
    return RUNTIME_PAGE + "?sharecode=" + RUNTIME_SHARE


def runtime_url():
    if os.environ.get("JG_RUNTIME_URL"):
        return os.environ["JG_RUNTIME_URL"]
    import urllib.parse
    return RUNTIME_PAGE + urllib.parse.quote(RUNTIME_ZIP) + "?sharecode=" + RUNTIME_SHARE


def runtime_urls():
    """候选完整包地址：JG_RUNTIME_URL > 当前版本 zip > 发布页上实际列出的完整包（跳过精简包）。"""
    if os.environ.get("JG_RUNTIME_URL"):
        return [os.environ["JG_RUNTIME_URL"]]
    import re, urllib.parse, urllib.request
    out = [runtime_url()]
    try:
        req = urllib.request.Request(page_url(), headers={"User-Agent": "jgcalc-bootstrap/%s" % J.VERSION})
        html = urllib.request.urlopen(req, timeout=20).read().decode("utf-8", "ignore")
        for href in re.findall(r'href="([^"]+\.zip)"', html):
            name = urllib.parse.unquote(href.split("?")[0]).split("/")[-1]
            if "精简包" in name:
                continue
            u = RUNTIME_PAGE + urllib.parse.quote(name) + "?sharecode=" + RUNTIME_SHARE
            if u not in out:
                out.append(u)
    except Exception:  # noqa: BLE001  发布页不可达时保持版本地址
        pass
    return out


def fetch_runtime(src=None, dest=None):
    """从完整包（zip：本地路径或 URL）中提取 bin/ 与 wheels/ 到技能目录。

    返回 (ok, 说明)。仅在技能目录不可写、下载失败或包内没有运行时目录时返回 False。
    """
    import tempfile, zipfile, shutil
    dest = dest or SKILL
    tmp = None
    try:
        if src and os.path.isfile(src):
            zpath = src
            print("读取本地完整包：", src)
        else:
            import urllib.request
            cands = [src] if src else runtime_urls()
            zpath, err = None, None
            for u in cands:
                try:
                    print("下载完整包（约 27MB）：", u)
                    tmp = tempfile.NamedTemporaryFile(prefix="jg_runtime_", suffix=".zip", delete=False)
                    tmp.close()
                    req = urllib.request.Request(u, headers={"User-Agent": "jgcalc-bootstrap/%s" % J.VERSION})
                    with urllib.request.urlopen(req, timeout=90) as r, open(tmp.name, "wb") as f:
                        total = int(r.headers.get("Content-Length") or 0)
                        done = 0
                        while True:
                            chunk = r.read(1 << 16)
                            if not chunk:
                                break
                            f.write(chunk)
                            done += len(chunk)
                            if total:
                                print("\r  %.1f / %.1f MB" % (done / 1048576, total / 1048576), end="", flush=True)
                        print()
                    if total and done < total:
                        err = "下载不完整（%d / %d 字节）" % (done, total)
                        continue
                    zpath = tmp.name
                    break
                except Exception as e:  # noqa: BLE001
                    err = e
                    print("  该地址不可用：", e)
            if not zpath:
                return False, "下载失败：%s（可手动下载完整包后用 --fetch-runtime <本地zip>）" % err
        n = 0
        got = set()
        with zipfile.ZipFile(zpath) as z:
            for name in z.namelist():
                if name.endswith("/"):
                    continue
                parts = name.replace("\\", "/").split("/")
                idx = next((i for i, p in enumerate(parts) if p in RUNTIME_SUBDIRS), None)
                if idx is None:
                    continue
                rel = "/".join(parts[idx:])
                out = os.path.join(dest, *rel.split("/"))
                os.makedirs(os.path.dirname(out), exist_ok=True)
                with z.open(name) as s, open(out, "wb") as d:
                    shutil.copyfileobj(s, d)
                got.add(parts[idx])
                n += 1
        if not n:
            return False, "包内没有 bin/ 或 wheels/ 目录（不是完整技能包？）"
        return True, f"已补齐 {n} 个文件（{'+'.join(sorted(got))}）→ {dest}"
    except Exception as e:  # noqa: BLE001
        return False, "失败：%s（可手动下载完整包解压覆盖技能目录，或用 --fetch-runtime <本地zip>）" % e
    finally:
        if tmp and os.path.exists(tmp.name):
            try:
                os.remove(tmp.name)
            except OSError:
                pass


def check_py():
    v = sys.version_info
    ok = (v.major, v.minor) >= MIN_PY
    return {"key": "python", "title": "Python 版本", "ok": ok, "critical": True,
            "detail": f"当前 {v.major}.{v.minor}.{v.micro}，要求 >= {MIN_PY[0]}.{MIN_PY[1]}",
            "fix": "安装 Python 3.10+（离线 wheel 为 cp313，建议 3.13）"}


def check_mod(mod, dist=None):
    try:
        m = importlib.import_module(mod)
        ver = getattr(m, "__version__", "")
        return {"key": mod, "title": f"依赖 {mod}", "ok": True, "critical": True,
                "detail": f"已安装 {ver}".strip(), "fix": ""}
    except Exception as e:
        return {"key": mod, "title": f"依赖 {mod}", "ok": False, "critical": True,
                "detail": f"导入失败：{e}",
                "fix": f"pip install {dist or mod}（或 --install --offline 用技能包 wheels/）"}


def check_exe():
    exe = J.find_dwg2dxf()
    ok = bool(exe)
    return {"key": "dwg2dxf", "title": "DWG→DXF 转换器（LibreDWG）", "ok": ok, "critical": True,
            "detail": exe or "未找到",
            "fix": "精简包不含转换器：执行 python scripts/bootstrap.py --fetch-runtime 从发布页完整包补齐 bin/ 与 wheels/；或手动把完整包的 bin/ 复制到技能目录，或设置 JG_DWG2DXF"}


def check_assets():
    need = [os.path.join(J.RULES, "rfi_rules.json"),
            os.path.join(J.RULES, "region_shanghai.json"),
            os.path.join(J.TEMPLATES, "答疑清单-（项目名称）.xlsx"),
            os.path.join(J.TEMPLATES, "疑点确认清单-（项目名称）.xlsx")]
    missing = [os.path.relpath(p, SKILL) for p in need if not os.path.exists(p)]
    wheels = len([x for x in os.listdir(J.WHEELS) if x.endswith(".whl")]) if os.path.isdir(J.WHEELS) else 0
    return {"key": "assets", "title": "规则 / 模板 / 离线包", "ok": not missing, "critical": False,
            "detail": (f"齐全（离线 wheel {wheels} 个）" if not missing else "缺少：" + "、".join(missing)),
            "fix": "重新解压完整技能包"}


def run_all():
    out = [check_py()]
    for mod, dist in MODULES:
        out.append(check_mod(mod, dist))
    out.append(check_exe())
    out.append(check_assets())
    return out


def install(offline=False):
    cmd = [sys.executable, "-m", "pip", "install", "-r", REQ_FILE]
    if offline:
        cmd += ["--no-index", "--find-links", J.WHEELS]
    print("执行：", " ".join(cmd))
    p = subprocess.run(cmd)
    return p.returncode == 0


def main():
    ap = argparse.ArgumentParser(description="机电算量技能包 · 环境自检")
    ap.add_argument("--install", action="store_true", help="缺依赖时安装")
    ap.add_argument("--offline", action="store_true", help="配合 --install：只用 wheels/ 离线安装")
    ap.add_argument("--fetch-runtime", nargs="?", const=True, default=None, metavar="URL或ZIP",
                    help="从发布页完整包（或给定 zip / URL）补齐 bin/ 与 wheels/，精简包用")
    ap.add_argument("--json", action="store_true", help="输出 JSON")
    a = ap.parse_args()

    if a.fetch_runtime is not None:
        ok, msg = fetch_runtime(None if a.fetch_runtime is True else a.fetch_runtime)
        print(("运行时补齐：" if ok else "运行时补齐失败：") + msg)
        if not ok:
            sys.exit(1)

    res = run_all()
    if a.install:
        missing_mods = [r for r in res if r["key"] in [m for m, _ in MODULES] and not r["ok"]]
        if missing_mods:
            if not install(a.offline):
                print("！！依赖安装失败，请检查网络或 wheels/ 是否与当前 Python 版本匹配（离线包为 cp313）")
            res = run_all()
        else:
            print("依赖已齐全，无需安装。")

    if a.json:
        print(json.dumps(res, ensure_ascii=False, indent=1))
    else:
        print(f"== 机电 CAD 算量技能包 · 环境自检（v{J.VERSION}） ==")
        for r in res:
            print(f"  [{'通过' if r['ok'] else '缺项'}] {r['title']}：{r['detail']}")
            if not r["ok"] and r.get("fix"):
                print(f"          处理：{r['fix']}")
        bad = [r for r in res if not r["ok"] and r["critical"]]
        print("—" * 46)
        print("结论：全部通过，可开始使用。" if not bad else f"结论：有 {len(bad)} 项关键缺项，按上面的「处理」修好后重跑。")
        if bad:
            print("缺依赖时执行：python scripts/bootstrap.py --install --offline")
            print("精简包缺 dwg2dxf / wheels 时：python scripts/bootstrap.py --fetch-runtime --install --offline")
    sys.exit(0 if all(r["ok"] or not r["critical"] for r in res) else 1)


if __name__ == "__main__":
    main()
