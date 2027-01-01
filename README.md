# 机电 CAD 算量 · 上手指南（先看这一页）

给综合机电项目用：把 CAD 图纸 + 招标清单变成 **可核对的分专业工程量、答疑清单（按当时当地规范）、疑点确认清单（甲方填写）**。定位是「快速提量 + 口径留痕」，不替代广联达 GQI/GBQ；规则明确的自动出量，其余标待核。

## 0. 安装与分发

> **下载地址（v1.0.2）**
> - 发布页（国内访问快，含两个包）：<https://mechanical-cad-takeoff.app.workbuddy.host/?sharecode=I6WXN5BLJZ>
> - GitHub Release：<https://github.com/GALLEN-75/mep-cad-takeoff-quota/releases/tag/v1.0.2>（附件 `mep-cad-takeoff-quota-v1.0.2.zip` 完整包 / `mep-cad-takeoff-quota-v1.0.2-lite.zip` 精简包）
> - 专业版（付费，含价格对比与版本矩阵）：<https://mep-cad-takeoff-pro.app.workbuddy.host/?sharecode=NSE23LKRJ4>（平台内购买未开通前走**微信预约**：加微信 `lixiao809433` 备注「专业版」，锁定首发 ¥199，30 天后恢复 ¥299）
> - 精简包补运行时：默认从发布页自动发现完整包；也可直接指定 GitHub Release 完整包 URL：
>   `python scripts/bootstrap.py --fetch-runtime https://github.com/GALLEN-75/mep-cad-takeoff-quota/releases/download/v1.0.2/mep-cad-takeoff-quota-v1.0.2.zip --install --offline`

> **许可与商业合作**：技能本体个人与非商业用途免费（详见 `LICENSE`）；企业内部批量使用、对外提供收费服务、二次分发需取得商业授权。企业定制 / 单项目顾问 / 培训与陪跑见 `COMMERCIAL.md`（参考区间：定制 ¥8,000–30,000 起、单项目顾问 ¥3,000–20,000 / 项目、培训 ¥1,500–3,000 / 人·期）。商务联系：微信 lixiao809433 / 邮箱 lixiao6684@126.com / [GitHub Issue](https://github.com/GALLEN-75/mep-cad-takeoff-quota/issues)。
> 专业版（付费，含商业使用授权与托管运行）价格对比：<https://mep-cad-takeoff-pro.app.workbuddy.host/?sharecode=NSE23LKRJ4>；平台内购买未开通前走**微信预约**（`lixiao809433`，备注「专业版」）。

**压缩包解压即用**，无安装程序、不写注册表。两种包按用途选：

| 包 | 大小 | 用途 |
|---|---|---|
| 精简包（推荐，平台上传用） | **0.29 MB** / 47 文件 | 脚本 + 规则 + 模板 + `LICENSE` / `COMMERCIAL.md`，**不含** `bin/` 与 `wheels/`。开放平台 / WorkBuddy 技能包有 3 MB 上限，只能传这个 |
| 完整包 | 27.27 MB / 60 文件 | 精简包 + `bin/`（LibreDWG 转换器 + 4 个 DLL，36 MB 解压后）+ `wheels/`（cp313 离线依赖，19 MB）。用于本地解压、或给精简包补齐运行时 |

| 步骤 | 做法 |
|---|---|
| ① 放置 | 把 `机电CAD算量与定额套用/` 整个文件夹解压到 `%USERPROFILE%\.workbuddy\skills\`（WorkBuddy 个人技能目录），或在 WorkBuddy 专家/技能管理 / 开放平台导入压缩包（传精简包） |
| ② 补运行时（仅精简包） | 联网：`python scripts/bootstrap.py --fetch-runtime --install --offline`（自动从发布页下载完整包，只取 `bin/` 与 `wheels/` 补进技能目录）；离线：下载完整包后 `python scripts/bootstrap.py --fetch-runtime D://下载//机电CAD算量与定额套用-v1.0.2.zip --install --offline`；或手动把完整包的 `bin/`、`wheels/` 复制到技能目录 |
| ③ 自检 | `python scripts/jgcalc.py check` → 全绿；再跑 `python scripts/jgcalc.py selftest`（无样板数据时应为 12/12） |
| ④ 开始 | 按下面第 1 节建项目 |

- 换机器后无需改任何路径：脚本内的兜底目录是 `JG_BASE` → `JG_PILOT` → 技能包内 `sample/`（不存在时只跑结构类检查并提示）。
- 不补 `bin/` 也能用：`check` 会提示缺转换器，可设环境变量 `JG_DWG2DXF` 指向本机 LibreDWG 的 `dwg2dxf`（或直接提供 DXF 图纸）；依赖也可联网 `pip install ezdxf openpyxl xlrd`。
- 包内已脱敏：`rules/rfi_rules.json` 的 `meta.project` 用占位「（项目名称）」，换项目时由 `init_project.py` / `resolve_rules.py` 写入实际项目名；24 条规则均为通用表述、无 `if_project` 专属项；`SKILL.md` 的样板章节与两份模板封面用「样板项目」/「（项目名称）」表述。

## 1. 三分钟跑通

```bash
cd 技能包目录/scripts
python jgcalc.py check                 # ① 环境自检：Python / ezdxf / openpyxl / xlrd / dwg2dxf
python jgcalc.py init D:/项目/某某广场 --name 某某广场 --region shanghai \
       --baseline 2025-06-01 --location 上海市浦东新区      # ② 建项目（会在该目录生成 project.json 与 01~04 子目录）
# ③ 把图纸放进 01_图纸/，招标/报价清单放进 02_清单/
cd D:/项目/某某广场
python <技能包>/scripts/jgcalc.py all   # ④ 按现有输入尽量一次跑完；成果在 03_输出/
```

缺依赖时：`python jgcalc.py check` 会指出缺什么；`python scripts/bootstrap.py --install --offline` 用技能包 `wheels/` 离线装（cp313，Python 3.13）。

## 2. 项目目录规范

```
某某广场/
├─ project.json      项目配置：项目名 / 地区 / 基准日 / 所在地 / 抗震 / 定额 / 清单规范 / 税率
├─ 01_图纸/          原始 DWG 或 DXF
├─ 02_清单/          招标清单、报价表（.xls / .xlsx）
├─ 03_输出/          成果：答疑清单-某某广场.xlsx/.html、疑点确认清单-某某广场.xlsx/.html、对量表
└─ 04_工作/          中间 JSON：清单基准、图幅归类规则 pod_sheet_rules.json、图幅配置 pod_parking_sheets.json、
                     算量结果、图例映射、项目答疑规则库 rfi_rules.json
```

`project.json` 里只有 `project`、`region`、`baseline_date` 必填；地点、抗震、定额、清单规范默认取地区包，可逐项覆盖。

## 3. 命令一览（`python scripts/jgcalc.py ...`，在项目目录下执行，或加 `-p 项目目录`）

| 子命令 | 做什么 | 主要输入 → 输出 |
|---|---|---|
| `check` | 环境自检 | — |
| `init` | 新项目脚手架 | 参数 → `project.json`、目录、`04_工作/rfi_rules.json` |
| `survey` | DWG→DXF + 图纸普查 | `01_图纸/*.dwg` → `04_工作/dxf/`、`survey/*.survey.json` |
| `boq` | 清单解析（自动认表头，列映射可配） | `02_清单/*.xls` → `04_工作/gc_boq_baseline.json` |
| `sheets` | 图幅归类：规则表 → 逐张图幅的单体/专业/楼层 + 算量取图清单；`--check` 只列未归类图纸（退出码 1=有问题），`--freeze` 复制规则表到项目，`--list` 打印归类表 | `04_工作/pod_sheet_rules.json` + `dxf_pod/_index.json` → `pod_parking_sheets.json` |
| `takeoff` | 自动算量（裙房/地库引擎，读上一步的取图段） | `pod_parking_sheets.json` + `dxf_pod/_index.json` + 清单基准 → `cad_takeoff_region_pod_parking.json` |
| `legend learn/pending` | 暖通图例块库：入库 / 列待认领块 | `hvac_legend_map.json` → `rules/hvac_legend_blocks.json` |
| `rfi` | 答疑清单（按基准日 + 地区包 + 规则库） | 清单基准 + 算量 JSON → `03_输出/答疑清单-项目名.xlsx/.html` |
| `questions` | 疑点确认清单（甲方填写版） | 4 个 JSON → `03_输出/疑点确认清单-项目名.xlsx/.html` |
| `checkrules` | 规则库体检（标准引用 / 占位符 / if_project / 地区包） | `04_工作/rfi_rules.json` |
| `all` | 按现有输入依次跑完 | 见上 |
| `selftest` | 技能包自测（30 秒知道有没有改坏） | — |

塔楼/单专业引擎（`cad_takeoff.py`、`cad_takeoff_multi.py`、`export_*`）的用法见 `SKILL.md` 第 4.5 步；它们同样读取环境变量 `JG_BASE`（由 `jgcalc` 指向 `04_工作/`）。

## 4. 成果怎么看、给谁

| 成果 | 给谁 | 看什么 |
|---|---|---|
| `答疑清单-项目名.xlsx` | 招标人 / 设计 / 造价（发函） | 24 条口径类问题：依据哪部规范、本项目触发事实、影响、我方倾向；`02_标准适用性` 逐部标准判「基准日已实施 / 基准日后才施行」；后 3 列黄色区填答复 |
| `疑点确认清单-项目名.xlsx` | 甲方 / 设计（确认） | 14 项数量类矛盾（Q-xx），附 77 条清单条目明细、32 行暖通图例代号、依据图纸；「甲方结论」为下拉选项 |
| 对量表（`export_*` 产物） | 内部复核 | 逐条清单量 vs 图面量、置信度 A/B/C/C-/D、差异率 |
| `hvac_legend_map.json` / 图例映射表 | 暖通专业 | 风口/风阀块名 + 插入比例 → 规格；风阀代号 → 功能 |

**分工原则**：口径类问题（怎么算、算不算、按哪版、缺哪项）进《答疑清单》；数量类矛盾进《疑点确认清单》；两张单不混。**严禁用清单或答复数字反填 CAD 识别量。**

## 5. 换项目 / 换地区要改哪里

- **换项目**：`jgcalc.py init` 一条命令；`project.json` 里的 `project` 决定两张单的文件名与标题，`baseline_date` 决定标准时点。
- **换地区**：复制 `rules/region_shanghai.json` 为 `rules/region_<地区>.json`，改 `region / quota / boq_standard / seismic_intensity / vat_notes / standards`（标准清单含实施日期与核验依据）。目前内置上海包。
- **换清单格式**：改 `rules/boq_column_map.json`（列名匹配规则、sheet 名、专业行对照），不改代码；解析后核对总条数与合价是否与清单一致。
- **换图纸命名（裙房/地库图幅归类）**：改 `rules/pod_sheet_rules.json` 或项目内 `04_工作/pod_sheet_rules.json`（`jgcalc.py sheets --freeze` 复制）——`classify` 写「文件名 → 单体/专业/楼层」规则（`eq / starts / ends / contains / any / regex`，`floor_zone` 可用 `{1}` 取捕获组），`takeoff` 写每个单体取哪几张图（按 `role` 或 `files`）、图例占位 `legend_n`、入算范围 `used_roles`。改完 `jgcalc.py sheets --check` 直到「未归类 0 张」，再 `jgcalc.py sheets` 重建配置；样本 55 张图幅 29 条规则见该文件的 `classify`。
- **换规则/加规则**：`rules/rfi_rules.json` 的 `rules`；项目专属规则用 `trigger.if_project` 限定，换项目自动不触发；改完跑 `jgcalc.py checkrules`。

## 6. 常见问题

- **`check` 报缺 dwg2dxf**：确认 `技能包/bin/` 下 exe 与 4 个 dll 齐全（或设 `JG_DWG2DXF` 指向可执行文件）。
- **`takeoff` 报缺 `dxf_pod/_index.json`**：裙房/地库引擎按图幅索引算量，索引由 `pod_index.py` 对 `04_工作/dxf_pod/` 生成；塔楼等按 `SKILL.md` 第 4.5 步分专业引擎跑。
- **`sheets --check` 报「未归类」**：图纸文件名没命中 `04_工作/pod_sheet_rules.json` 的任何规则，按列出的文件名补 `classify` 规则（或临时改 `defaults`），再跑 `sheets` 重建配置；同时留意「取图组引用了索引里不存在的文件」告警，说明 `takeoff.groups` 的 `files` 列表还是旧文件名。
- **`questions` 缺 JSON**：它依赖算量结果 + 清单基准 + 暖通图例映射 + 图幅配置四件，缺哪件按提示先补哪件。
- **换项目后答疑条数变化**：正常。24 条规则均由清单/算量数据触发，新项目清单实况不同则触发条数不同；自己新增的项目专属规则用 `trigger.if_project` 限定后，换项目自动不触发。
- **Excel 打开时重跑失败**：先关掉 WPS/Excel 里打开的成果文件（文件被占用）。

## 7. 边界与自测

- 图纸信息上限：桥架内电缆路径、竖向翻弯、预留长度、吊顶内/超高系数、系统调试等依赖系统图与施工约定，纯图形解析无法全覆盖，已在各成果里标待核，须人工复核。
- 每次改脚本或改规则后跑 `python scripts/jgcalc.py selftest`（有样板数据 17 项，无样板数据 12 项）：校验规则库、模板、图幅归类规则、样板数据关键计数（2,531 条清单 / 591 条算量 / 55 张图幅 / 14 项疑点 / 24 条答疑）。样板数据不在时自动跳过数据类断言，只跑结构类检查。
