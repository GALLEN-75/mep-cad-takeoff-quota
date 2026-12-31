# -*- coding: utf-8 -*-
"""jgcalc 公共库：技能包定位、项目配置、命名与外部命令调用。"""
import os, sys, json, re, shutil, subprocess, datetime

SCRIPTS = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.dirname(SCRIPTS)
RULES = os.path.join(SKILL, "rules")
REGIONS = RULES
TEMPLATES = os.path.join(SKILL, "templates")
WHEELS = os.path.join(SKILL, "wheels")
BIN = os.path.join(SKILL, "bin")
VERSION = "1.0.2"


def default_base():
    """未显式指定项目工作目录时的兜底：JG_BASE / JG_PILOT → 技能包内 sample/。"""
    for k in ("JG_BASE", "JG_PILOT"):
        v = os.environ.get(k)
        if v:
            return v
    return os.path.join(SKILL, "sample")


LEGACY_TOOLS = BIN
LEGACY_PILOT = default_base()

DIRS = {"drawings": "01_图纸", "boq": "02_清单", "out": "03_输出", "work": "04_工作"}


def safe_name(s):
    """文件名安全化：只替换 Windows 非法字符，保留中文与全角括号。"""
    s = (s or "").strip() or "未命名项目"
    return re.sub(r'[\\/:*?"<>|\r\n\t]', "_", s)


def find_dwg2dxf():
    cands = [os.environ.get("JG_DWG2DXF"), os.path.join(BIN, "dwg2dxf.exe"),
             shutil.which("dwg2dxf"), os.path.join(LEGACY_TOOLS, "dwg2dxf.exe")]
    for c in cands:
        if c and os.path.exists(c):
            return c
    return None


def find_project(start=None):
    p = os.path.abspath(start or os.environ.get("JG_PROJECT") or os.getcwd())
    while True:
        if os.path.exists(os.path.join(p, "project.json")):
            return p
        q = os.path.dirname(p)
        if q == p:
            return None
        p = q


def load_project(path=None):
    """读取 project.json，并给出绝对路径：_dir / _work / _out / _drawings / _boq。"""
    base = os.path.abspath(path) if path else find_project()
    if not base or not os.path.exists(os.path.join(base, "project.json")):
        raise FileNotFoundError("未找到 project.json；请先运行：jgcalc.py init <项目目录> --name 项目名 ...")
    cfg = json.load(open(os.path.join(base, "project.json"), encoding="utf-8"))
    paths = dict(DIRS)
    paths.update(cfg.get("paths") or {})
    cfg["_dir"] = base
    for k, v in paths.items():
        cfg["_" + k] = v if os.path.isabs(v) else os.path.join(base, v)
        os.makedirs(cfg["_" + k], exist_ok=True)
    return cfg


def write_project(base, cfg):
    with open(os.path.join(base, "project.json"), "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)


def doc_basename(kind, project):
    """成果命名统一：答疑清单-（项目名称）/ 疑点确认清单-（项目名称）。"""
    prefix = {"rfi": "答疑清单", "questions": "疑点确认清单"}[kind]
    return prefix + "-" + safe_name(project)


def run(cmd, env=None, cwd=None, check=True, capture=False):
    e = dict(os.environ)
    if env:
        e.update({k: str(v) for k, v in env.items() if v is not None})
    p = subprocess.run(cmd, env=e, cwd=cwd, capture_output=capture, text=True, encoding="utf-8", errors="replace")
    if check and p.returncode != 0:
        raise RuntimeError(f"命令失败（{p.returncode}）：{' '.join(map(str, cmd))}\n{(p.stdout or '')[-800:]}\n{(p.stderr or '')[-800:]}")
    return p


def py_script(name):
    return [sys.executable, os.path.join(SCRIPTS, name)]


def today():
    return datetime.date.today().isoformat()
