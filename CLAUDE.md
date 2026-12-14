# CLAUDE.md

本文件是给 Claude Code 的项目说明与工作契约。请在每次开始工作前阅读。

---

## 项目是什么

**ExcelRouter**：一个桌面工具（Windows + 国产化 Linux：银河麒麟 V10 / 统信 UOS），把一批 Excel
表格，**按用户指定的任意一个字段的取值**拆分成多个文件（每个取值一个文件），可选再按第二个
字段做二级拆分（「到人」），并保留原始表头格式。面向不会编程的普通办公人员，v2.1 起界面已改为
**单屏自适应**（不再是三层分档 Tab），v2.4 后期进一步重构为**三步卡片式**：
①选表格 → ②选字段 → ③开始拆分，主按钮固定底部，高级设置与日志默认折叠。
当前版本 **v3.3.0**，GitHub 仓库：`MarsandSea/ExcelRouter`。

> **最近版本**：v3.3.0 两表核对进界面、处理详情改独立窗口、表头错位的页默认不拆、单文件拆分文件名带原表名；v3.2.2 图标小帧统一；v3.2.1 pypdf 封顶 <7；v3.2.0 通报表序号重编 + 每组合计；
> v3.1.0 数据脱敏；v3.0.0 拆分去 pandas。**完整版本沿革（每版改了什么、为什么）见
> [`docs/版本沿革.md`](docs/版本沿革.md)**，品牌文案定稿过程也在那里。

## 硬规矩（从版本沿革提炼，改动前先看，别回退）

**核心 `core/`**
- **不导入 pandas / numpy**（v3.0；`tests/test_golden_split.py` 假 pandas 子进程守着）。`collect` / `xlio` / `desens` 同规矩：
  不用 shutil、不读环境变量、不删文件、不起进程，注释和字符串避开内部打包的禁用字眼（敏感、台账、密码、工资、绩效、薪）。
  内部技能原样带上这些文件，内网审核会扫。
- **`core/` 不许依赖 `gui/`**（哪怕延迟 import）：下游技能整个 vendor `core/`。
- **函数签名和 config 字段是对外契约**：`run_split` / `run_pdf_dist` / `list_columns` / `list_values` /
  `list_mapping_columns` / `read_mapping`；`_find_cjk_font()` 的零参签名和 `str|None` 返回值下游靠猴补丁。
- **保留格式用 `splitter._copy_cell_style`（按样式编号数组缓存）**，别改回按 `id(src.font)` 缓存（v2.10.1，会复制错样式）。
- **输出按 key 在内存累积、统一保存（`_OutputBook`）**，同 key 跨文件追加；别回到逐文件新建覆盖（v2.0 多表覆盖 bug）。
- 行号错位 bug：不做「先删行再回填」，按原始行号分桶、加法式写入。
- **`detect_uncalculated_formulas` 不能删**：公式列读缓存值，无缓存会静默丢数据。
- 到人拆分：文件名必须诚实反映内容（merge 与否两套键和路径，见 v2.7.2），跨多源回归用例必须保留。
- 拆分输出目录已存在就加序号 `_2`（v2.9.3）；`stats` 与 `[SUMMARY]` 行是 GUI / 技能的契约。
- 下发记录只存分组名、列名、行数和短哈希，**不存单元格内容**；查收问题编码**只加不改**（v3.0）。
- 数据脱敏：复检是硬闸，没洗干净不打包；报告、日志、[SUMMARY] 里**不出现任何真实值**（v3.1）。
- `pypdf` 封顶 `<7`，适配 pypdf 7 之前别去掉上限（v3.2.1）。

**界面 `gui/`**
- 子线程只往 `self._ui_q` 放消息，主线程 `_pump_ui` 每 100ms 排空刷新；**别改回 `after(0, ...)`** 逐条排程（v2.4，会卡死）。
  `tick_fn` / `heartbeat()` 两个回调别删。
- `TkinterDnD._require()` 的 try/except 别去掉（唯一启动级崩溃点）；`gui/platform_compat.py` 模块级不得 import tkinter。
- 「拆分速度」在第 ③ 步主操作区，高级设置里不再放「保留格式」；`_values_scope` / `_values_locked` 是显式状态，别靠「是否全勾」反推（v2.9）。
- 「处理详情」日志是独立窗口 `_log_win`，**别放回主窗口底部展开**：固定占 190 像素全从 ①② 扣，①② 只剩一条缝（2026-12 用户反馈）。
  ③ 卡片和页脚是固定区，往里加东西前先量 ①② 还剩多高（窗口高 800 时应 ≥ 350 像素）。
- 反馈入口只能是用户主动点开的外部链接，**不做任何遥测 / 自动上报**。
- GUI 启动不 import core，`DS_SCENES` / `DS_METHODS` 在 `gui/common.py` 另抄一份，改用途名两边一起改。

**打包与发版**
- 打包必带：`--collect-all customtkinter`、`--collect-all tkinterdnd2`、`--add-data "config;config"`、`--add-data "app.png;."`；
  依赖里不要 pandas / numpy（三处打包都 `--exclude-module`）。
- Linux：必须在目标机器（glibc 最旧的那台）上打、不产 onefile、`*.sh` 钉死 LF（`.gitattributes`）；麒麟版按需发布，不跟 tag。
- 改版本号三处同步：`gui/app.py` 的 `APP_VERSION`、`version.txt`、本文件「当前版本」。
- 图标只改 `make_icons.py` 再重新生成，`tests/test_icons.py` 逐帧比对。

**品牌**
- 品牌名 **ExcelRouter** 不改；中文副标「Excel 智能拆分汇总工具」，特性行「保留原格式 · 多表合并汇总 · 查收通报 · 文件加密分发」
  （定稿过程见版本沿革）。所有源码文件保留版权头。


---

## 与内部版的关系（融合升级的约定）

内部版（内网专用）在另一个本地仓库，**内部项目、无远程、不进本仓库**。
- **本仓库 `core/` 是唯一写功能的地方**。内部版 `engine/core/` 是只读副本，用 `py tools/sync_core.py`（在内部仓库里跑）按提交号同步，
  来源记在 `engine/UPSTREAM.txt`；不许在内部版直接改 core，要改先改这里。
- 修内部版发现的 core 问题：在本仓库提交并过测试，再同步过去；**别让内部版领先于 main**（上次 `fix/spaced-numbers` 分支拖了两周才并回）。
- 本仓库**不放**内部材料：竞赛、内网实测、送扫报告、平台账号。版本与路线总表在内部仓库，不在这里。
- 对外统一叫「ExcelRouter · Excel 智能拆分汇总工具」。

---

## 运行环境

- **目标平台：Windows 10/11 64 位 + 国产化 Linux**（银河麒麟 V10 / 统信 UOS，
  x86_64 与 aarch64 双架构）。**单一代码库**，平台差异收敛在 `gui/platform_compat.py`
  和 `core/pdf_dist.py` 的字体探测里，不开分支。
- Python 3.9+（麒麟 V10 SP1 常自带 3.7，打包机需要先升级；**目标机不需要装 Python**）
- 依赖见 `requirements.txt`：customtkinter、openpyxl、xlrd、pypdf、fpdf2、cryptography、
  msoffcrypto-tool（v2.10，Office 加密；纯 Python，依赖 olefile）。v3.0 起**不再依赖 pandas / numpy**，
  三处打包都 `--exclude-module` 掉它们（Pillow 不能排除，fpdf2 要用）
- Linux 额外的系统依赖：`python3-tk`（打包机）、`fonts-wqy-zenhei` 或 `fonts-noto-cjk`
  （否则 PDF 水印中文变 `?`）、`xdg-utils`（否则「打开输出文件夹」不可用）

---

## 目录结构与各文件职责

```
excel-router/
├── main.py                    # 入口，只有几行，调用 gui.app.run()
├── CLAUDE.md                  # 本文件（契约与硬规矩；版本流水 / 模块参考已拆到 docs/）
├── README.md                  # 中英双语说明（含实拍截图 docs/screenshot_*.jpg）
├── llms.txt                   # 给 AI 助手/搜索引擎的项目事实卡（能做/不做/关键词，见下「可发现性」）
├── LICENSE                    # MIT 许可证
├── requirements.txt           # 运行依赖
├── requirements-dev.txt       # 开发/测试依赖（pytest、pyinstaller、ruff）
├── conftest.py                # 让 pytest 能 import core 包
├── ruff.toml                  # Ruff 静态检查配置（全仓库 lint；core/tests 存量风格已按文件豁免）
├── pyrightconfig.json         # Pyright 类型检查配置（检查范围：gui/ + main.py，core 存量未纳入）
├── tools/                     # 本地维护脚本：sync_copies（同步技能副本）、check_sync（五链路体检）、
│                              #   check_skillhub / check_clawhub（上架核对）、log_skillhub_stats、push_via_api
├── check_skillmd.py           # 技能 SKILL.md 校验（publish-skill.yml 调用，留在根目录）
├── package_excelrouter.py     # 技能上架打包
├── update_gitee_releases.py   # Gitee 发行说明（release.yml / gitee-release-notes.yml 调用，留在根目录）
├── .gitignore                 # 忽略 dist/build/用户配置等
├── build.bat                  # Windows 一键打包：同时产出 onedir（推荐）+ onefile 两个产物
├── build_linux.sh             # 麒麟/UOS 打包：★ 必须在目标机器上跑，只产 onedir tar.gz
├── packaging/
│   ├── launcher.sh.in         # Linux 启动脚本模板（@GLIBC@ 由 build_linux.sh 替换）
│   ├── install-desktop.sh     # ★ 随包分发的「安装到开始菜单.sh」：运行时把真实路径
│   │                          #   写进 ~/.local/share/applications/*.desktop。
│   │                          #   不能在 tar 里放现成的 .desktop——Exec= 要绝对路径，
│   │                          #   而解压到哪儿只有用户机器上才知道
│   └── README-Linux.txt       # 随 tar.gz 一起分发的「使用说明.txt」
├── .gitattributes             # ★ 钉死 *.sh 为 LF：本机 autocrlf=true，CRLF 的 sh 在麒麟上直接起不来
├── make_icons.py              # ★ 图标唯一真源：app.ico / app.png / docs/favicon.ico / logo-small.svg 都由它画，
│                              #   改图标只改脚本再 `py make_icons.py`；tests/test_icons.py 逐帧比对，手改会红。
│                              #   16/20/24px 小帧也必须带分叉连线（和桌面大图标同一个图形，别再简化成三块）
├── app.ico                    # 程序图标（Windows exe + 窗口 / 任务栏，10 个尺寸帧，make_icons.py 生成）
├── app.png                    # 程序图标（Linux/X11 iconphoto + 开始菜单，make_icons.py 生成）
├── version.txt                # ★ 仅 Windows 用（PyInstaller --version-file 是 PE 资源）。
│                              #   不要为 Linux 另造版本文件，build_linux.sh 从 APP_VERSION 解析
├── config/
│   └── default_config.json    # 默认配置（通用空配置，新字段见下「数据模型」）
├── user_config.json           # 用户保存的配置（运行时生成在程序目录，不入库）
├── core/
│   ├── __init__.py
│   ├── splitter.py            # 核心拆分逻辑（最重要的文件）
│   ├── pdf_dist.py            # PDF 按网格加密分发（密码/水印/分发清单）
│   ├── collect.py             # Excel 汇总 + 查收通报 + 下发标记 + 填报规则（纯 openpyxl，不导入 pandas）
│   ├── xlio.py                # v3.0：拆分和汇总共用的读表层（表头识别、只读流式读、隐藏信息、写值、ZIP）
│   ├── compare.py             # 两表核对：按关键列对上两张表，找新增 / 没了 / 改过的格子（纯 openpyxl；界面入口 run_compare / scan_pair）
│   ├── recipe.py              # v3.0：方案（存 / 读 / 套用 / 列检查），只用标准库
│   ├── seal.py                # 进度文件 / 密码清单的本机封存（Windows 用 DPAPI）
│   ├── desens.py              # v3.1：数据脱敏（识别 / 打码 / 代号 / 泛化 / 清空 / 复检 / 报告；纯 openpyxl）
│   └── utils.py               # 文本清理 + 取值归并 + 文件名净化
├── gui/
│   ├── __init__.py
│   ├── app.py                 # 主窗口：品牌区、模式切换、③操作区、方案、日志、队列泵、完成摘要；APP_VERSION 在这里
│   ├── common.py              # 界面公用：路径（打包适配）、文案常量、配色、按钮工厂、配置读写
│   ├── mode_split.py          # 「Excel 拆分」模式（SplitModeMixin；含按模式分派的 _start）
│   ├── mode_collect.py        # 「Excel 汇总」模式（CollectModeMixin）
│   ├── mode_compare.py        # 「两表核对」模式（CompareModeMixin）
│   ├── mode_desens.py         # 「数据脱敏」模式（DesensModeMixin；含汇总结果「另存脱敏版」）
│   ├── mode_pdf.py            # 「文件加密分发」模式（PdfModeMixin）
│   ├── platform_compat.py     # 平台兼容层（打开文件管理器/拖放解析/UI字体/窗口图标/锁文件）
│   └── compare_text.py        # 两表核对的界面文案（关键列下拉选项、结果卡片几行字；不 import tkinter）
├── examples/
│   ├── make_sample.py         # 可复现样本生成器：5 个月份 × 55 名虚拟员工，3 行合并表头
│   └── {1-5}月A分公司明细.xlsx # 生成的演示样本（跨文件合并 + 到人演示用）
├── docs/
│   ├── README.md              # 文档索引（含公开版 ↔ 内部版对照）
│   ├── FAQ.md                 # 常见问题（杀毒误报、公式空白、.xls限制、大文件进度等）
│   ├── RELEASING.md           # 维护者发版手册（CI 流程、误报处理、双产物说明）
│   ├── 开发参考.md            # config 字段表 / 关键函数 / 界面机制
│   ├── 版本沿革.md            # 每版改了什么、为什么
│   ├── 本机副本地图.md        # 技能真源与本机副本
│   └── screenshot_*.jpg       # README 用截图
├── .github/
│   ├── workflows/release.yml       # tag push v* 触发：测试→双 PyInstaller 构建→打包→发 Release
│   ├── workflows/release-linux.yml # ★ 只手动触发（按需发布，不跟 tag）：almalinux:8 × 双架构
│   └── ISSUE_TEMPLATE/        # Bug/Question 结构化表单，config.yml 禁用空白 issue
└── tests/
    ├── test_platform_compat.py # 平台兼容层单测（纯函数，无 Tk、可无头跑）
    ├── test_gui_layout.py     # 界面 mixin 结构守卫：同名方法不许写两处、APP_VERSION 留在 app.py（AST，无头）
    ├── test_utils.py          # utils 单元测试
    ├── test_splitter.py       # splitter 集成测试（单文件/合并、到人双产出、格式保留）
    ├── test_pdf_dist.py       # pdf_dist 集成测试（加密/水印/清单/容错/停止）
    ├── test_collect.py        # collect 测试（各状态/认领/行号/多轮/总表分人/下发比对/汇总/拆分往返）
    ├── test_collect_snapshot.py # 查收通报 / 催办 / 进度表全文快照 + 问题编码 + 多轮对比（v3.0）
    ├── test_fill_rules.py     # 填报规则：解析、_coerce、下发验证、查收填写有误、汇总规整（v3.0）
    ├── test_recipe.py         # 方案：往返、外来数据、列检查（v3.0）
    ├── test_compare.py        # 两表核对：比较口径、关键列推荐、重复关键列、结果工作簿、run_compare
    ├── test_compare_text.py   # 两表核对界面文案（无头）
    ├── test_desens.py         # 数据脱敏：校验器、处理方式、夹带号码、拆分 / 单独 / 汇总脱敏版、复检拦截
    ├── test_xlio.py           # 读表层单测 + 「清洁度」检查（v3.0）
    ├── test_golden_split.py   # 拆分产物与 2.10.1 逐格比对（v3.0 去 pandas 的守卫）
    └── golden/                # 快照样本生成器与期望值（expected/*.json、collect/*.json）
```

### 模块参考（已挪出）

config 字段表、`core/splitter.py` / `pdf_dist.py` / `collect.py` 的关键函数、`gui/app.py` 的界面机制，
见 [`docs/开发参考.md`](docs/开发参考.md)。改到对应模块前先翻一下；新增 config 字段请在那里补表。

---

## ⚠️ 已知历史 Bug（重要，勿重蹈覆辙）

早期版本（V33）有过一个**行号错位 Bug**：在删除行之后，用删除后的行号去索引 pandas
镜像 DataFrame（当时的写法），导致公式列（如「到账金额」）取到错误的值。

**当前架构已规避**：本版本不做「先删行再回填」，而是按原始行号分桶、加法式写入要保留的行，
表头格式单独从缓存写入。如果未来要改回「删行」逻辑，**务必先按原始行号缓存镜像数据，
删除后再按缓存顺序回填**，不要用删除后的行号索引。

### ⚠️ v1.0 的「多表覆盖」Bug（v2.0 已修，勿回退）

v1.0 逐文件独立处理、每个输出文件都新建 Workbook 后 `save` 覆盖，输出文件名又不含源表名——
同一个人/取值出现在多个源表时，后一个表直接覆盖前一个，导致数据丢失。
**v2.0 改为按 key 在内存累积、统一保存的 `_OutputBook` 机制**（见上）。
未来若改输出写法，**务必保持「同 key 跨文件追加」语义**，不要回到「逐文件新建并覆盖同名文件」。

## ⚠️ 公式列依赖缓存值（实测确认）

本工具读的是公式列的**缓存计算结果**（`data_only=True`，不是重新计算）。实测结论：

- 真实 Excel/WPS 另存的文件 → 带缓存值 → 公式列**正常**显示真实数字 ✅
- 程序(openpyxl)生成、或公式从未被 Excel 计算过的文件 → 无缓存值 → 公式列读成空白 ❌

`core/splitter.py` 里的 `detect_uncalculated_formulas()` 会提前检测这种情况并在日志里预警，
提示用户「用 Excel 打开另存后再处理」。**不要删掉这个检测**，它直接防止公式列静默丢数据。
.xls 路径不受影响（xlrd 读 .xls 时本来就只读值，转换后已是纯值）。

---

## 项目当前状态与发版流程

初始打包/部署阶段（三层界面时代的 v2.0）早已完成，GitHub 仓库、CI 自动发版、FAQ、Issue 模板、
匿名反馈入口均已上线。**日常开发不需要手动打包/手动建 Release**——正确流程是：

### 1. 本地验证（改动核心逻辑后必做）

```bash
pip install -r requirements.txt
pip install -r requirements-dev.txt
py main.py                 # 本机解释器是 py 启动器，见 [[python-launcher-gotcha]]
# 注意（2026-09 实测）：从其它 Agent 沙箱（如灵犀）的 shell 调本机 Python 时，
# 沙箱会注入 PYTHONHOME 指向它自带的环境，导致 py/真实解释器报
# pyexpat DLL load failed、pip 解析到错误 site-packages。解法：命令前加
# PYTHONHOME= PYTHONPATH= 前缀，或直接调用真实解释器绝对路径。
ruff check .               # 静态检查，必须全绿（配置见 ruff.toml，存量豁免勿扩大）
npx pyright --pythonpath "$(py -c 'import sys; print(sys.executable)')"
                           # 类型检查（范围 gui/+main.py；必须传 --pythonpath，
                           # 因为 PATH 里的 python 是商店 stub，pyright 自己找不到依赖）
py -m py_compile main.py core/*.py gui/*.py
pytest -q                  # 只收 tests/（pytest.ini 的 testpaths）
py -m pytest -q excelrouter-skill/skills/excelrouter/tests
                           # 技能测试必须单独跑：它把 vendor/ 插到 sys.path 最前，
                           # 和桌面版测试同一进程会让后者 import 到 vendor 里的旧 core
```

GUI 需要图形环境；无显示器时只做静态检查 + `pytest -q`。

### 2. 发版（真正会打包发布时）

```bash
git add -A && git commit -m "feat: ..."
git push origin main
git tag vX.Y.Z && git push origin vX.Y.Z    # push tag 才会触发 CI
```

推送 `v*` 格式的 tag 会自动触发 `.github/workflows/release.yml`：跑测试 → 语法检查 →
分别用 `--onedir`（推荐，防杀毒误报）和 `--onefile` 两种模式跑 PyInstaller → 打包 →
`softprops/action-gh-release` 自动创建 GitHub Release 并上传双产物。**改版本号时三处要同步**：
`gui/app.py` 的 `APP_VERSION`、`version.txt` 里的 `filevers`/`prodvers`/`FileVersion`/`ProductVersion`
四个字段、本文件开头的「当前版本」那一行——否则 exe 属性/标题栏/文档三方对不上。
详细的发版规范、误报处理、CI 排障历史见
`docs/RELEASING.md`（例如 Windows runner 默认 `pwsh` 不展开 glob、需要给用到 `*.py` 的
step 加 `shell: bash`；`Rename-Item` 是原地重命名不是移动，后面别再接多余的 `Move-Item`）。

本地手动打包（不走 CI）用 `build.bat`，同样会产出 onedir + onefile 两个产物，两个
PyInstaller 致命坑仍然成立、缺一不可：

> 1. **`--collect-all customtkinter` 必须有**：customtkinter 依赖 `assets/themes/*.json`
>    和字体文件，缺了会导致 exe 一启动就崩溃（报错找不到 blue.json 之类）。
> 2. **`--add-data "config;config"` 必须有**：否则打包后找不到默认配置文件
>    （Windows 分号 `;` 分隔，Linux/Mac 是冒号 `:`）。
> 3. **`--collect-all tkinterdnd2` 必须有（v2.7 起）**：tkinterdnd2 自带 tkdnd 原生二进制，
>    缺了打包后拖拽静默失效（不崩，但功能没了）。build.bat 与 CI 三处已加，别删。
> 4. **`--add-data "app.png;."` 必须有（v2.8 起）**：X11 的 `iconbitmap()` 只认 XBM，
>    Linux 窗口图标走 `iconphoto(app.png)`。Windows 侧也加了，为的是让 build.bat 和
>    build_linux.sh 能逐行对照 diff。
>
> 代码已做路径适配：`gui/app.py` 用 `sys._MEIPASS` 读打包进去的默认配置，用户配置
> `user_config.json` 存到 exe 所在目录。**不要把配置读取改回纯相对路径**，打包后会失效。

麒麟 / UOS 打包用 `build_linux.sh`，对应有**四个 Linux 专属的坑**：

> 1. **★ 必须在目标机器上打包**。PyInstaller 产物的 glibc 下限 == 打包机的 glibc，
>    且**不向下兼容**。在 ubuntu-22.04（glibc 2.35）上打的包，拿到麒麟 V10（2.28~2.31）
>    上会直接报 `GLIBC_2.34 not found`。有多台不同 SP 时，在**最旧**的那台上打。
>    CI 里的等价做法是跑在 `almalinux:8` 容器（glibc 2.28，与麒麟 V10 同代）——
>    **不能用 manylinux 容器**，它的 CPython 没编 `_tkinter`，customtkinter 根本 import 不了；
>    也不能比 2.28 更低，`actions/checkout@v4`（Node 20）要求 glibc ≥ 2.28。
> 2. **绝不产 `--onefile`**。onefile 每次启动都解包到 `/tmp/_MEIxxxx`，很多信创镜像把
>    `/tmp` 挂成 `noexec` → 直接起不来。Linux 只发 onedir tar.gz。
> 3. **`--icon` / `--version-file` / `--noconsole` 三个都要去掉**：前两个是 Windows PE
>    专属（ELF 上无意义），第三个在 Linux 上是空操作，留着只会让人误以为它做了事。
>    `--add-data` 分隔符也从 `;` 换成 `:`。
> 4. **`.gitattributes` 钉死 `*.sh` 为 LF**。本机 git 是 `core.autocrlf=true`，没有这条
>    声明的话启动脚本检出成 CRLF，在麒麟上报 `/bin/sh^M: bad interpreter`，
>    表现为「双击没反应」——非常难查，别删那个文件。

### 3. 代码混淆

项目目标是开源，**不需要**混淆，除非用户明确要求。

---

## 下游消费者：excelrouter-skill（2026-08-05 新增）

本仓 `excelrouter-skill/` 目录就是那个 Claude Skill（命令行脚本 `er_inspect.py` /
`er_split.py` / `er_pdf_dist.py` / `er_list.py`，不依赖 GUI），把本仓 `core/` 蒸馏成可被 AI
助手调用的技能。**它已并入本仓，不再是独立仓库**（原独立仓库 MarsandSea/excelrouter-skill
已于 2026-09-08 归档）。

发布链路：`.github/workflows/publish-skill.yml` 在**发版打 `v*` tag 时**触发，把本仓 `core/`
同步进 `excelrouter-skill/skills/excelrouter/scripts/vendor/core/`、过滤掉 GUI 专用依赖、
同步 manifest/plugin 版本号、跑 skill 测试，然后发布到 SkillHub 与 ClawHub。
因为 core 与 skill 同仓，不再需要跨仓比对 tag —— 打 tag 那一刻复制过去的 core 就是该 tag 的内容。
这意味着：

- **`run_split()` / `run_pdf_dist()` / `list_columns()` / `list_values()` /
  `list_mapping_columns()` / `read_mapping()` 的函数签名和 config 字段已经是对外契约**——
  改函数签名、改字段名、改默认值语义，都要想一下下游 skill 会不会跟着崩（下游有自己的
  `pytest`，签名对不上会在下游 CI 上报错，但语义变了未必报错，人肉过一遍更保险）。
- **内网版还直接调用 splitter / pdf_dist 的几个下划线函数和字体候选表**（`_OutputBook`、`_append_rows`、
  `_read_header_format`、`_summary_key_path`、`_person_key_path`、`_dedupe_path`、`_find_cjk_font`、
  `_make_watermark_pdf`、`_FONT_CANDIDATES` 等）。`tests/test_internal_contract.py` 守着：已有参数别改名改序，
  新增参数要带默认值。
- **`core/` 不许引入对 `gui/` 的任何依赖**（哪怕只是延迟 import），否则下游 vendor 整个
  `core/` 目录时会直接带进 customtkinter 依赖，skill 装不起来。这条本来就是现有架构
  （GUI 对 core 单向依赖），只是现在多了一个不能违反的理由。
- 下游只跟**发布 tag** 走，不跟 `main` 分支的半成品——本仓改动只要没打 tag，就不会出现在
  skill 里。正常发版流程（commit → push → `git tag vX.Y.Z` → push tag）不用做任何额外动作，
  skill 会在下一次定时同步（或维护者手动点一下 Actions 页的 Run workflow）时自动追上。

---

## 可发现性约定（SEO / AI 召回，2026-08-05 新增）

项目零 Star、零下载的瓶颈之一是「搜不到 + AI 答不出」。为此在文档层做了固定结构，**改功能时
要顺手维护，不要让它们和实际能力脱节**（说错比不说更伤——用户下载后发现不合用就直接流失）：

- **README 首屏三段式**：`📌 一句话介绍`（是什么 + 平台 + 协议 + 数据不出本机）→ **「它不做这些」**
  （表头扁平化 / 通用多表合并 / 数据分析 / Mac / 在线版，四条否定）→ `🎯 谁会用到它`（真实场景 +
  用户会搜的原生问句）。**否定清单是刻意的**，它同时服务于「筛掉不合用的人」和「让 AI 回答边界
  问题时有据可依」，不要为了显得功能多而删掉。
- **`llms.txt`（根目录）**：给 AI 助手/搜索引擎的纯文本事实卡，也可直接粘去问答平台。**功能有
  增删时，README 首屏、`llms.txt` 的「能做/不做」两节要一起改**，三处口径必须一致。
- **`docs/FAQ.md`**：标题写成**用户真实的提问句**（AI 检索按语义召回，问句命中率远高于名词短语），
  顶部有分组目录。README 与 `docs/使用指引.md` 直接链到 FAQ 的锚点，**改 FAQ 标题必须同步改所有
  引用锚点**（现有引用：`#杀毒软件误报`、`#处理大文件…`）。注意 GitHub 锚点会吃掉标点：
  标题里的 ` / ` 会变成两个连字符，写目录链接时优先用「、」避免踩坑。
- **仓库元数据**（GitHub topics / 简介、Gitee 简介 + 标签）由**维护者手动在网页端维护**，
  文案见 `docs/RELEASING.md` 的「仓库元数据文案」一节，改品牌文案时同步更新。
- **不做关键词堆砌**：所有关键词都必须出现在通顺的句子或真实场景里。堆砌既伤人类阅读，
  现在的搜索与 AI 排序也不吃这套。

---

## 代码风格约定

- 中文注释，函数加简短 docstring
- 所有源码文件保留版权头，**不要删**
- 保持模块化：核心逻辑在 `core/`，界面在 `gui/`，不要把业务逻辑写进 `main.py`
- 错误处理：拆分过程中单个文件/网格出错不要中断整体，记录到日志继续跑

---

## 给 Claude Code 的协作提示

- **测试拆分/分发的产出一律不得落在 `G:\WorkSpace` 下（含 `examples/` 旁边）**：技能和桌面版
  默认把结果放在源表旁的「拆分结果」，拿 `examples/` 样本测时会直接写进仓库。测试一律显式
  `--output` 指到仓库外的测试沙箱 `G:\tmp\excelrouter-sandbox\`（或会话 scratchpad），或先把样本复制过去再拆
  （作者 2026-10-09 定的规矩；`.gitignore` 末尾另有一层兜底，但兜底不等于可以放）
- 改动前先 `git status` / `git log` 看清当前状态
- 大改动前先 commit，方便回滚（`git checkout` / `git revert`）
- 修改核心逻辑后，至少做 `python -m py_compile` 语法检查
- 不确定的破坏性操作（删文件、改架构），先问用户
