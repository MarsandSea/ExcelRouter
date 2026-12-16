# 发版手册（维护者用）

给项目维护者（当前是 AbeLin）看的操作手册：怎么发新版本、怎么防杀毒软件误报、
误报真的发生了该怎么处理。目标是**发版全程自动化，人只需要打一个 tag**。

---

## 1. 日常发版流程

1. 改动代码，本地跑一遍验证：
   ```bash
   pytest -q
   python -m py_compile main.py core/*.py gui/*.py
   ```
2. 更新版本号（三处要一致，缺一会导致 exe 属性 / 标题栏 / 文档互相对不上）：
   - `gui/app.py` 的 `APP_VERSION` 常量（窗口标题、反馈按钮里都引用它）
   - `version.txt` 的 `filevers` / `prodvers` / `FileVersion` / `ProductVersion` 四个字段
     （**仅 Windows 用**：`--version-file` 是 PE 版本资源。**不要为 Linux 另造版本文件**，
     `build_linux.sh` 直接从 `gui/app.py` 的 `APP_VERSION` 解析，不引入第四处定义）
   - `CLAUDE.md` 开头「当前版本」那一行
3. Commit、push 到 `main`。
4. 打 tag 并推送，**这一步会自动触发 CI 发版**（`vX.X.X` 换成实际版本号，
   比如 `v2.5.0`；千万别抄本手册里的旧示例，早已被占用会直接 push 失败）：
   ```bash
   git tag vX.X.X
   git push origin vX.X.X
   ```
5. 去仓库 **Actions** 页看 `Release` 工作流跑完（约 3-5 分钟），跑绿后
   **Releases** 页会自动出现两个 Windows 产物：
   - `ExcelRouter-vX.X.X-win64.zip`（onedir，推荐分发）
   - `ExcelRouter-vX.X.X.exe`（onefile，备选）

   **麒麟产物不在这一步自动产生** —— 它是独立的手动流水线，按需发布，见 §1.7。
6. 下载到本机，脱离开发环境（换个目录）冒烟测试：能正常打开、识别列、跑通一次拆分。
7. **Release 说明里带上 AI 助手引导**（固定一句，别漏）：「在用 AI 助手
   （WorkBuddy / Claude / WPS 灵犀）？同内核 Skill 版见
   [excelrouter-skill](https://github.com/MarsandSea/ExcelRouter/tree/main/excelrouter-skill)，
   WorkBuddy 可从 [SkillHub](https://skillhub.cn/skills/excelrouter) 一键安装。」
   —— 从桌面版用户里筛 AI 助手用户，属合规引流方向（见营销计划「客户端优先」铁律）。

CI 配置见 `.github/workflows/release.yml`（Windows）与 `.github/workflows/release-linux.yml`
（麒麟 / UOS）。两者都会先跑 `pytest -q` 拦住测试不过的版本。**刻意做成两个独立 workflow
而不是一个 OS matrix**：release.yml 还兼着 Gitee 镜像与 Gitee Release 上传，改 matrix 要给
五个 step 挂 `if:`；更重要的是**全新平台不该有能力阻断已验证的 Windows 发版**——
独立 workflow 下 Linux 挂掉只是绿色 Release 旁边一个红勾。
`softprops/action-gh-release` 是幂等的，谁先跑完谁建 Release，另一个追加附件；
`generate_release_notes` 只留在 Windows 那条，避免重复生成发布说明。

---

## 1.7 麒麟 / 信创版发版（v2.8.0 起，**按需发布**）

### 节奏：不用每个版本都跟

麒麟版**刻意不跟随 tag 自动发布**，`Release (Linux)` 工作流只能手动触发，
而且**分两步跑**：

| 步骤 | 操作 | 结果 |
|---|---|---|
| ① 构建 | Actions → `Release (Linux)` → Run workflow → 填 tag，**「发布到 Release 页」留空** | tar.gz 只出现在该次运行的 **Artifacts** 里（能下载，但不公开） |
| ② 验收 | 下载 Artifacts 里的包，拷到真机，按本节末尾的清单过一遍 | —— |
| ③ 发布 | 用**同一个 tag** 再跑一次，这次**勾上「发布到 Release 页」** | tar.gz 挂到公开 Release 页 |

这么设计的理由：麒麟产物应当在真机上验收过才发给同事，而真机验收是有成本的。
包一旦挂上 Release 页，同事随时可能下载——未验收的包待在那儿，
比「麒麟版停在上一个版本」糟糕得多。默认不发布，是为了让「忘了验收」的
默认后果是**没发出去**，而不是**发了个坏包**。
Windows 侧完全不受影响，照常每个 tag 自动发。

> 第 ① 步同时也是**流水线自检**：glibc 下限断言、中文水印用例是否真的 PASS
> 都在构建阶段跑。第一次启用 `aarch64` 那一路时尤其要先只构建——
> 免费 ARM runner 仅限公开仓库，且这条路径此前没在真实 CI 上跑过。

**什么时候值得更新麒麟版：**

- core 的拆分 / PDF 逻辑有实质变化（`core/splitter.py`、`core/pdf_dist.py`）
- 修了影响 Linux 的 bug（平台兼容层、字体探测、打包脚本）
- 麒麟用户实际报了问题
- 攒了几个版本，想统一推一次

**不值得更新的：** 纯 Windows 的 UI 微调、杀毒误报处理、只动文档的版本。
麒麟版版本号落后于 Windows 是**正常状态**，README 的产物表已经说明了这一点。

发布后记得在 Release 说明里提一句「本版含/不含麒麟产物」，免得用户在附件列表里找不到。

**Gitee 同步（v2.9.3 起）**：第 ③ 步勾选发布时，除 GitHub 外还会把两个包传到 **Gitee 同 tag 的发行版**
（国内同事主要从这里下），并把 Gitee 发行版标题补上「银河麒麟 · 统信 UOS」、正文换成麒麟下载指引。
Gitee 上用**固定文件名** `ExcelRouter-Linux-x86_64.tar.gz` / `ExcelRouter-Linux-aarch64.tar.gz`，
于是有两条**永久最新版链接**，可以直接发群、做二维码，每次发版自动指向新包：

- x86_64：`https://gitee.com/marsandsea/ExcelRouter/releases/download/latest/ExcelRouter-Linux-x86_64.tar.gz`
- ARM：`https://gitee.com/marsandsea/ExcelRouter/releases/download/latest/ExcelRouter-Linux-aarch64.tar.gz`

前提是 Windows 流水线已在 Gitee 建好该 tag 的发行版；没建好这一步会**报红**（故意不吞错）。
⚠ **Gitee 社区版附件总容量只有 1GB**（单文件 ≤100MB）。满了之后 release.yml 的
Gitee 上传（`continue-on-error`）会**静默失败**。清理用 Actions 页的「清理 Gitee 旧附件」
（`prune-gitee-attachments.yml`，只手动触发）：先默认 `dry_run=true` 跑一遍看清单，
再取消勾选真删；只删附件，发行版页面、tag、源码包和 GitHub Releases 都不动。
约定**保留最近 2 个版本**。2026-10-10 首次清理（v2.9.0 及更早 10 个附件）释放 486MB，
用量从约 910MB 降到约 420MB。每版占用：Windows 三件约 155MB，加麒麟双架构约 270MB，
大约每发两个完整版本清一次。

**发完要看 Gitee 上有没有附件**：网络断了也是同样的静默失败（v3.3.0 发版时 GitHub 打包机传 Gitee
`Connection was reset`，三件全没传上，永久下载链接 404）。现在每个文件会自动重试 4 次；还是没传上，
用 Actions 页的「补传 Gitee 发行版附件」（`gitee-upload-assets.yml`，只手动触发，填 tag）：
从 GitHub 发行版下载三件再传 Gitee，已有的跳过。别重跑整个 release.yml——它会再建一次 Gitee 发行版，
同名已存在就失败，上传步骤被跳过。
补传默认用 **Windows 打包机**：v3.3.0 补传时 Linux 打包机传 Gitee 30 分钟传不完一个包（重试 5 次全超时），
换 Windows 打包机后三件 50 分钟传完。一个 30MB 的包正常也要传 7~25 分钟，别把超时改短。

**不用记着去清**：`gitee-quota.yml` 会在 Windows 发版、麒麟发布、真删清理之后各跑一次，
统计全部附件用量（按 1000MB 保守算）。**剩余不到 300MB**（放不下下一个完整版本）时，
自动开 Issue「Gitee 附件空间快满了」并 @ 维护者，正文带各版本占用表和清理入口；
已有未关闭的同名 Issue 就追加评论。清理后复查回到安全线以下，Issue 自动关闭。
也可以在 Actions 页手动跑「Gitee 附件容量检查」看当前用量。

**国内其他分发渠道（2026-10 调研结论，均未接入）**：
- **中国移动云盘分享链接**：同事人人都有，内网信创机可能更容易访问；网传不限速、单文件 8GB，
  但没查到官方说明，是否要登录也未确认。适合手动上传一次、把分享链接发工作群作补充，先用小文件实测。
- **AtomGit（开放原子基金会，原 GitCode）**：国内服务器、信创背景契合，有发行版附件；
  附件上限和上传接口没查到官方说明，暂不接进自动流程。
- **麒麟软件商店 / 统信 UOS 应用商店**：体验最好（商店搜到即装），但要开发者实名、可能要软著、
  按规范重打 deb 包，统信审核 3–5 个工作日。长期目标，不是快速渠道。
- GitHub 加速镜像：第三方站点，稳定性无保障，不推荐给同事用。

### CI 与真机的分工

CI 在 `almalinux:8` 容器里构建（glibc 2.28，与麒麟 V10 同代），并有一条
**glibc 下限断言**：用 `objdump -T` 取产物所有 `GLIBC_2.x` 符号的最大值，
高于 `GLIBC_2.28` 就直接 fail。这把「能不能在麒麟上跑」从一个期望变成了机器可校验的
不变量——依赖 wheel 升级导致的回归会被自动抓住，**别把这一步去掉**。

容器选型的两条硬约束（改之前先读）：

- **不能用 manylinux 镜像**：它的 CPython 没编 `_tkinter`，customtkinter 根本 import 不了。
- **不能比 glibc 2.28 更低**：`actions/checkout@v4` 跑在 Node 20 上，要求 glibc ≥ 2.28。
  AlmaLinux 8 恰好踩在这条线上，同时也低于麒麟 V10 的 glibc——两个约束的唯一交集。
- 容器里**不能用 `actions/setup-python`**（它下载的二进制是对着新 glibc 编的），
  必须 `dnf install python3.12`。

### 用户系统比 CI 产物更旧怎么办

让用户在自己机器上打包：`./build_linux.sh`。脚本会做环境自检（Python ≥3.9、
`tkinter`、中文字体）并用中文给出确切的补救命令，打完还会打印产物真实的 glibc 下限。
FAQ 里「麒麟上启动报 GLIBC_2.xx not found 怎么办」已经写成用户能照做的步骤。

### 真机验收清单（x86_64 与 aarch64 各跑一遍）

开头先记录 `uname -m` 和 `getconf GNU_LIBC_VERSION`。

- [ ] `tar -xzf` 后 `./启动ExcelRouter.sh`，窗口 5 秒内出现
- [ ] 改用**图形归档器**解压再启动（验证启动脚本的 `chmod +x` 兜底）
- [ ] 解压到**含空格和中文**的路径（`~/我的 工具/`）再启动
- [ ] 标题栏与任务栏是应用图标，不是 Tk 默认羽毛
- [ ] 界面中文无方框 / 豆腐块
- [ ] 拖入 xlsx / 文件夹 / **文件名含空格和中文**的文件都能识别；
      若拖拽不可用，提示语退到「粘贴路径」且**程序没崩**
- [ ] 跑完自动打开输出文件夹（peony）；「📂 打开输出文件夹」按钮可用；
      没有文件管理器时有**可见警告**而不是毫无反应
- [ ] 用 **WPS for Linux** 打开某个源表再跑 →「文件正被打开」预警触发
- [ ] PDF 模式：日志出现「🔤 水印字体：...」；**打开输出 PDF，水印中文不是 `???`**
- [ ] PDF 模式：日志显示 **AES-256**（确认该架构上 `cryptography` wheel 装上了，
      没有降级到 RC4-128）
- [ ] 文件加密分发：选一个 xlsx 一起分发 → 输出的 xlsx 用 **WPS for Linux** 打开要求输密码，
      输对能打开、内容和原表一样（验 msoffcrypto-tool 打进了包）
- [ ] 负向：`ER_CJK_FONT=/etc/hostname`（真实文件但不是字体）→ 不崩，正常降级
- [ ] 负向：卸掉中文字体 → ⚠ 带 `apt install` 补救提示，PDF 仍生成，不崩
- [ ] fcitx 中文输入法能在「输出目录」输入框里打中文（验启动脚本的 `XMODIFIERS`）
- [ ] 把 tar 包拷到**另一台同架构麒麟**（最好是更旧的 SP）启动 ← 真正验 glibc 下限

### 杀毒 / VirusTotal

Linux 产物不需要走 §3 的 VirusTotal 例行检查——国内杀毒引擎的误报面集中在 Windows PE，
tar.gz + ELF 不在那个雷区里。§2「为什么要两种打包形态」也只适用于 Windows：
**Linux 侧只发 onedir**，理由见 CLAUDE.md 的 Linux 打包坑第 2 条（`/tmp` 常被挂 `noexec`）。

---

## 1.5 Gitee 同步（国内下载主路径）

**背景**：GitHub 在国内访问慢、目标用户（普通办公人员）多数没有账号，实测下载转化率
很低。所以 GitHub 只作为「开源可查」的权威背书，**国内实际下载入口改为 Gitee**
（`https://gitee.com/Marsandsea/Excelrouter`，国内直连快、免登录直下）。CI 每次发版会
自动把代码 + tag 镜像过去，并在 Gitee 一并创建同款 Release（同样的 zip + exe 两个产物）。

**首次启用需要在 GitHub 仓库加一个 secret**（`Settings → Secrets and variables →
Actions → New repository secret`），名字必须是 **`GITEE`**（大小写敏感，workflow 里
直接引用 `secrets.GITEE`）：

| Secret 名 | 值 |
|---|---|
| `GITEE` | Gitee 私人令牌（Gitee 个人设置 → 安全设置 → 私人令牌，新建时勾选仓库/projects 读写权限） |

推送代码走 `https://oauth2:<token>@gitee.com/...`（Gitee HTTPS 认证的固定写法，用户名
写死 `oauth2`、密码位置放令牌，不需要单独的用户名 secret）；调用 Gitee API v5 创建
Release/上传附件时，同一个令牌作为 `access_token` 参数传入。

**这一步是尽力而为（`continue-on-error: true`）**：Gitee 挂了、令牌过期、限流等任何
失败都只会在 Actions 日志里留一条黄色警告，**不会导致本次 GitHub Release 失败**——
GitHub 始终是权威源，Gitee 只是下游镜像。如果发现 Gitee 侧长期没同步上，去 Actions
日志里看 `Mirror code + tag to Gitee` / `Create Gitee Release` / `Upload assets to
Gitee Release` 这三步的报错信息，通常是 token 过期或权限不够。

**Gitee release 的名称/正文是搜索门面**：百度搜 `excelrouter` 排第一的就是 Gitee 发行版页，
摘要取自 release 正文和「最后提交信息」（即打 tag 那个 commit 的标题）。正文模板在
`.github/gitee_release_body.md`（`{ver}` 占位），CI 与回填脚本 `update_gitee_releases.py` 共用；
改模板后可用 `GITEE_TOKEN=... py update_gitee_releases.py --all` 重刷历史版本。
发版 commit 的标题也尽量写成用户看得懂的一句话，别只写「版本号 x.y.z」。

代码镜像用的是**强制推送**（`git push gitee HEAD:main --force`），因为 Gitee 那边定位
是纯镜像、不接受人工直接改动；如果有人手动在 Gitee 上提交了内容，下次发版会被覆盖。

---

## 1.6 仓库元数据文案（GitHub / Gitee，手动维护）

仓库的**简介**和**标签/topics** 是站内搜索、外部搜索引擎和 AI 召回都会读的字段，
CI 不会自动维护，**改品牌文案或增删大功能时手动同步一次**。以下为定稿文案，直接复制粘贴。

### GitHub（`Settings` 页顶部 About 的齿轮按钮）

**Description**（350 字符内，中英各一句，兼顾国内外检索）：

```
Windows / 麒麟信创桌面工具：按任意字段（部门/区域/工号）批量拆分 Excel，保留复杂表头格式，可跨文件合并、二级拆到人、自动打包 ZIP 分发；另附 PDF 加密水印分发。免安装、MIT 开源、数据不出本机 · Split a whole folder of Excel files by any column on Windows and Kylin Linux — original formatting preserved, cross-file merge, per-person output, ZIP packaging, plus PDF password + watermark distribution. Free, MIT, 100% local.
```

**Topics**（只允许小写字母/数字/连字符，最多 20 个）：

```
excel excel-splitter split-excel xlsx spreadsheet openpyxl python windows linux kylin desktop-app gui customtkinter office-automation batch-processing pdf-encryption watermark chinese
```

也可以用 gh CLI 一次性设置：

```bash
gh repo edit MarsandSea/ExcelRouter --add-topic excel,excel-splitter,split-excel,xlsx,spreadsheet,openpyxl,python,windows,desktop-app,gui,customtkinter,office-automation,batch-processing,pdf-encryption,watermark,no-code,chinese
```

### Gitee（仓库 → 管理 → 基本信息）

**仓库简介**：

```
ExcelRouter · Excel 智能拆分汇总工具：把一批 Excel 按部门/区域/工号等任意字段的取值批量拆成多个文件，保留原复杂表头格式，可跨文件合并、二级拆到人、自动打包 ZIP 分发；也能把同一套模板的多个表合并汇总，发下去让人填的表还能先查出谁没交、谁漏填；另支持 PDF 按网格加密 + 水印分发。Windows 与银河麒麟/UOS 信创系统均可用，免安装，MIT 开源免费，数据全程本机处理不上传。
```

**标签**（Gitee 支持中文标签，国内搜索主要吃这些词）：

```
Excel  Excel拆分  批量拆分  表格拆分  复杂表头  办公自动化  报表分发  开源免费  本地处理  Windows  麒麟  信创  Python  PDF加密
```

顺手把 Gitee 的**开源许可证**选成 MIT、**编程语言**选 Python、**项目分类**选「办公软件 /
开发工具」类目——这些字段都参与 Gitee 站内搜索排序，留空等于放弃排名。

> Gitee 仓库是 CI 强制推送的纯镜像，但**简介、标签、分类这些元数据不在 git 里，
> 不会被镜像覆盖**，放心在网页端改。

### 技能市场显示名与审核（SkillHub）

显示名的排法（原写在 manifest.yaml 注释里，2026-10-19 挪到这里——技能包里不放搜索排名笔记）：

名字必须把目标关键词放到**最开头**（实测 2026-09-10）：
  SkillHub 搜索只看 display_name 的字面连续匹配，description/tags 都不参与；
  且「开头命中」权重极高（竞品 144 下载就能压 118 万下载的热门），
  「中间命中」几乎不加分（连续子串存在但被品牌前缀顶到第 15 字以后 → 0 分）。
所以品牌 ExcelRouter 退到末尾，把 excel拆分/表格拆分/PDF加密分发 放最前面。
2026-10-11（v2.10.1 技能接入汇总 / 查收）复测 skillhub.cn 网页搜索（按 score 排）后更正上面一条：
网页版中段命中也算分——旧名里第 9 字的「表格拆分」排第 2、第 14 字的「PDF加密」排第 3；
「中段几乎不加分」只在 WorkBuddy 客户端搜索里观察到。所以已排上的词一个不丢：
开头「Excel拆分」不动，「拆分合并」「表格拆分」「拆分汇总」「PDF加密分发」都是连续子串。
「excel合并」「表格汇总」不在名字里连续出现，靠 description 里的「多个 Excel 合并成一个、表格汇总」被网页搜索读到。
显示名不写「文件加密」：丢掉已排第 3 的「PDF加密」，又像通用加密软件；Word/Excel/PPT 也能加密写在描述里。

**技能包里不放引流内容**（2026-10-19，3.1.0 被 SkillHub 审核判「可疑」退回）：SKILL.md 原有「交叉引流」一节，让 AI 在合适时机主动推荐桌面版并给出安装包直链，引擎证据就是那条「直接下载……约 29 MB」。现在只保留「用户自己问起界面版时，给项目主页」，SKILL.md / README / manifest 里都不放安装包直链，也不写「安全扫描结论为安全」这类自证。桌面版的推广放在 GitHub / Gitee 页面和公众号，不放进技能包。

修好后以**技能单独的 3.1.1** 重发（手动跑 Publish skill，不勾 sync_core；手动触发时版本取 SKILL.md 的 version）。桌面版还是 3.1.0。**桌面版下一个 tag 别用 v3.1.1**（技能那边这个版本号已占），直接 v3.1.2 或 v3.2.0。

---

## 2. 为什么要两种打包形态

`--onefile` 单文件版每次启动都会把 Python 解释器和依赖**解压到系统临时目录再执行**，
这个「自解压后执行」的行为模式与蠕虫/木马的启动方式高度相似，是杀毒软件（尤其
Windows Defender）**启发式误报**的主要触发点之一；另一个触发点是 PyInstaller
官方预编译 Bootloader 的哈希值被广泛用于打包各类程序（含恶意程序），本身已经
被部分厂商标记为可疑。

`--onedir` 版把依赖以普通文件夹形式摊开，运行时不需要自解压，能大幅降低这类
启发式误报概率，因此**默认推荐用户下载 onedir 版**（见 README 的下载区）。
onefile 版仍然提供，图个方便，但风险自担并在文档里提前说明。

---

## 3. 每次发版后：VirusTotal 例行检查

发布新版本后，顺手查一次两个产物在 VirusTotal 上的检出情况：

1. 打开 https://www.virustotal.com/
2. 分别上传 `ExcelRouter-vX.X.X-win64.zip`（或解压后的 exe）和
   `ExcelRouter-vX.X.X.exe`
3. 记录检出引擎数量（如 `2/70`），对比两种形态的差异
4. 如果某个杀毒引擎误报，记下厂商名字——下一步要用

这一步不阻塞发版，是**观测**，用于判断要不要走第 4 步的误报申诉。

**验收标准：国内主流杀毒软件（Windows Defender、360、QQ电脑管家、火绒等）干净即可**，
目标用户是国内普通办公人员，这几家才是真实影响他们下载/使用信任的关键。冷门/海外引擎
（如 Bkav、Gridinsoft、Yandex 等）零星误报**不需要逐个申诉**——v2.5.0 实测 3/64、
全部是这类小众引擎，国内主流全部干净，判定为可接受，未做任何申诉动作。

> **PDF 加密分发功能引入 cryptography 依赖后（2026-07）**：cryptography 是本项目
> 打包产物里**第一个 C 扩展 + 加密类库**（此前全是纯 Python），加密类 .pyd/DLL 是
> 杀毒启发式的敏感面。它是 Python 生态最主流的加密库（官方签名 wheel、PyInstaller
> 内置 hook），预期风险可控，但**引入后的第一个版本要重点做本节的 VirusTotal 检查**，
> 对比上一版检出数是否明显上升；若国内主流引擎出现新误报，按第 4 步申诉处理。

> **文件加密分发引入 msoffcrypto-tool 后（2026-10，v2.10）**：它和依赖 olefile 都是纯 Python
> （MIT / BSD，合计不到 1 MB），加密走已经打进包的 cryptography，不新增原生二进制面；
> 但「会给 Office 文件加密的程序」是勒索软件启发式会看的特征之一，v2.10.0 发版时按本节
> 做一次 VirusTotal 对比检查。

> **拖拽功能引入 tkinterdnd2 后（2026-09，v2.7）**：tkinterdnd2 自带 tkdnd 原生 dll
> （PyInstaller 由 `--collect-all tkinterdnd2` 收进产物），又增加一块原生二进制面。
> v2.7.0 发版时同样按本节做 VirusTotal 对比检查；另外发版后要实测一次**打包版的拖拽**
> （拖拖拽文件夹进窗口应该触发自动扫描），验证 collect-all 生效了。

---

## 4. 真的遇到误报：处理流程

按性价比从高到低排序，**不要一上来就上重武器**：

### 4.1 向对应厂商提交误报申诉（首选，免费）

- **Windows Defender / Microsoft**：提交到
  [Microsoft Security Intelligence 误报反馈门户](https://www.microsoft.com/en-us/wdsi/filesubmission)，
  选择 "Software developer" → 上传文件 → 说明是开源项目 + 附 GitHub 链接。
  通常数天内会更新云端库，之后同一份文件哈希不再被拦截。
- **其他厂商**（火绒、360、QQ管家等）：各家一般都有类似的「文件误报申诉」入口，
  搜「厂商名 + 误报申诉」即可找到，操作方式类似。

### 4.2 如果同一版本反复被新误报（触发式，非默认执行）

说明公共 Bootloader 的哈希污染已经比较严重，可以考虑**自编译 PyInstaller
Bootloader**：从源码克隆 PyInstaller，用本地 C 编译器（GCC）重新编译
Bootloader，产出的二进制哈希是唯一的，不在任何公共特征库里。参考
[PyInstaller 官方文档 - Building the Bootloader](https://pyinstaller.org/en/stable/bootloader-building.html)。

这一步有实际的时间成本（需要装 C 编译环境、重新验证打包流程），**只有在
第 4.1 步不够用、且误报持续影响用户信任时才做**，不是每次发版的标配。

### 4.3 不做的事（成本不划算，明确记录以免以后纠结）

- **不用 Nuitka 重写打包链路**：真编译能进一步降低误报，但迁移成本高，
  与「零维护」的项目定位冲突。
- **不买 EV 代码签名证书**：数千元/年，本项目是免费开源工具，不构成收益模型，
  不值得为此掏钱。

---

## 5. 内部版本（如果需要，不走公共 Release）

如果需要一份带公司内部署名的定制版本（例如 `CompanyName` 改成内部邮箱），
**不要**把这类版本上传到公共 GitHub Release ——会有隐私/合规风险，也会让
公共受众困惑「这是不是带后门的企业定制版」。

正确做法：本地单独跑一次 `pyinstaller`，把 `--version-file` 换成一份内部专用
的版本信息文件，产物只发到公司内部群/网盘，不进 CI、不进公共 Release。
