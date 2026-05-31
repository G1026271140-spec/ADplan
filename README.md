# ADplanner 策划小助手 / AdPlan Auditor

ADplanner 策划小助手是一个面向广告、营销、品牌策划场景的 Codex 项目。它可以读取你的策划案雏形、文案、PPT、PDF、表格、图片或链接，把你的想法与本地案例库和公开网络案例进行对照，输出一份结构化的策划参考报告。

这个项目适合在你已经有一个初步策划方向，但还不确定“这个点子是否足够新”“哪些部分像已有案例”“哪些地方可以优化”“后续是否需要创意视觉或 PPT 参考”时使用。它不会替你简单套模板，而是把策划拆成洞察、策略、创意机制、传播路径、视觉表达、落地风险等维度，结合成熟案例给出参考价值判断和修改建议。

## 这个仓库包含什么

本仓库主要包含三部分：

```text
adplan-auditor-agent/
  AGENTS.md                         项目级使用规则和流程约束
  SKILL.md                          adplan-auditor 技能主体说明
  README.md                         当前新用户使用手册
  START_HERE.md                     快速入口说明
  references/                       评分规则、流程规则、报告结构、素材政策等参考文件
  scripts/                          文档解析、报告生成、设计参考、预览服务等脚本
  templates/                        报告或输出模板
  agents/                           Codex agent 配置示例
  adplan-local-cases-mcp/           本地 MCP 知识库实例
  outputs/                          本地运行产物目录，已加入 .gitignore，不再提交到 GitHub
```

其中 `adplan-local-cases-mcp/` 是一个本地 MCP 知识库实例。它展示了如何把你电脑里的策划案、广告案例、竞品资料做成一个本地 SQLite 索引，并通过 MCP 工具暴露给 Codex 调用。它不是云数据库，也不会自动上传你的案例资料；默认所有案例内容都留在本机。

## 适合什么情况使用

你可以在这些场景里使用本项目：

1. 已经有一份广告策划案、营销方案、品牌 Campaign 方案，希望判断它与已有市场案例的相似度和参考价值。
2. 只有一句核心文案、一个活动机制、一个传播想法，希望扩展成更完整的策略参考。
3. 想把本地积累的案例库接入 Codex，让模型在评估时优先参考自己的资料库。
4. 需要把报告输出成 Excel，方便团队内部复盘、评审、归档或二次编辑。
5. 默认报告完成后，还想继续生成创意设计参考图或 PPT 设计参考。
6. 想做专项分析，例如竞品广告分析、消费者洞察、媒介排期、问卷设计、短视频脚本等。

不太适合的情况：

1. 完全没有策划方向，只想让系统从零生成品牌全案。
2. 希望直接复制某个成熟案例的视觉、口号、IP、版式或商标角色。
3. 希望把敏感内部资料上传到云端数据库。本项目的本地 MCP 示例更适合处理这类资料。

## 支持的输入

项目支持以下输入形式：

```text
PDF / PPTX / DOCX / XLSX / 图片 / 链接 / 纯文本
```

典型输入包括：

```text
一页活动想法
一句广告文案
完整 Campaign PPT
品牌年度传播方案
竞品案例 PDF
市场调研表格
社媒传播截图
公开网页链接
```

如果文件很长，项目会先做紧凑抽取，把关键信息压缩为更适合分析的 `compact_proposal.json`，再基于抽取结果生成检索词和报告结构。

## 输出结果

默认流程会生成一个 Excel 报告，通常包含三张核心工作表：

```text
策划参考值评估
可参考案例
创意修改建议
```

报告会覆盖：

1. 当前策划案的核心想法、目标、受众和传播路径。
2. 本地案例库与公开网络案例中的参考对象。
3. 同品牌、同公司案例的排除说明，除非你明确要求纳入评分。
4. 策划参考值评分与原因。
5. 具体可修改的创意建议。
6. 后续是否适合继续生成创意设计参考图或 PPT 设计参考。

生成物默认写入 `outputs/`。这个目录现在是本地运行产物目录，已经从 GitHub 版本库中移除并加入 `.gitignore`，以后不会再把历史报告、测试图片、预览缓存等内容提交上去。

## 环境要求

推荐环境：

```text
Windows 10 / Windows 11
Git
Python 3.10 或更高版本
Node.js 18 或更高版本
Codex Desktop 或支持 MCP 的 Codex 运行环境
```

本地 MCP 知识库实例依赖：

```text
mcp>=1.2.0
pypdf>=5.0.0
```

这些依赖写在：

```text
adplan-local-cases-mcp/requirements.txt
```

如果你只想使用 `adplan-local-cases-mcp` 这个本地知识库示例，Python 环境就足够了。如果你要完整运行报告、预览、设计参考、PPT 参考等功能，还需要确保 Node.js 可用，并在 Codex 项目环境中运行。

## 快速开始

先克隆仓库：

```powershell
git clone https://github.com/G1026271140-spec/ADplan.git
cd ADplan
```

如果你已经在 Codex Desktop 中打开这个项目，可以直接上传策划案或输入策划文本，然后让 Codex 使用本项目的规则进行评估。

新用户可以这样开始：

```text
请使用 adplan-auditor 评估我上传的策划案。默认本地案例库和网络公开案例按照 1:1 参考，不要把同公司或同品牌案例纳入评分。
```

如果还没有策划案，可以先输入一句文案或一个活动想法，例如：

```text
我想做一个面向大学生的运动打卡活动，核心机制是连续 21 天完成挑战后获得品牌联名周边，请帮我评估这个策划方向的参考价值。
```

## 标准项目流程

一次标准评估大致会经过这些步骤：

```text
读取用户输入
  -> 抽取策划案关键信息
  -> 生成检索词
  -> 检索本地 MCP 案例库
  -> 检索公开网络案例
  -> 排除同品牌/同公司案例
  -> 评估策划参考值
  -> 写入 Excel 报告
  -> 询问是否继续生成创意设计参考图或 PPT 设计参考
  -> 启动本地 HTML 预览
```

默认策略是本地案例库和公开网络案例保持 1:1 的平衡参考。如果某一侧证据质量不足，报告会说明限制，而不是强行凑数。

## A/B/C 三类使用流程

项目内部把需求分成三类流程，方便控制输出范围。

### A 固定流程

适合新用户、需求还不清楚、或需要完整默认评估的情况。

流程是：

```text
解析策划案 -> 搜索案例 -> 生成默认 Excel 报告 -> 询问是否需要创意设计参考图或 PPT 设计参考
```

### B 半固定流程

适合你已经有默认报告，又想追加专项分析。

例如：

```text
还能生成点别的什么吗？
帮我追加竞品广告分析
帮我补一个消费者洞察画像
帮我把媒介排期和预算也分析一下
```

追加内容会作为新的工作表附在报告后面。

### C 自定义流程

适合你想跳过默认报告，直接做某一个输出。

例如：

```text
只要 PPT 设计参考
只生成创意设计参考图
只做竞品广告分析
把这组设计图整理成 PPT 参考
```

自定义流程开始前通常需要确认，因为它会改变默认输出结构。

## 本地 MCP 知识库实例

仓库里的 `adplan-local-cases-mcp/` 是一个本地 MCP 知识库实例。它的作用是：

1. 扫描你本机的案例资料文件夹。
2. 提取 `txt/md/csv/json/docx/pptx/xlsx/pdf` 中的文本。
3. 写入 SQLite 全文检索数据库。
4. 按 SHIFT、ROTATE、CONTEXT 三套创意模型给案例打标签。
5. 通过 MCP 工具向 Codex 提供本地案例搜索能力。

这个示例默认使用下面的本地资料库路径：

```text
..\策划案数据库
```

你可以把它改成任何你自己的本地文件夹。

### 本地 MCP 示例目录

```text
adplan-local-cases-mcp/
  README_zh.md                      本地 MCP 示例说明
  requirements.txt                  Python 依赖
  config_snippet.toml               Codex MCP 配置片段
  build_index.bat                   Windows 一键建索引脚本
  preview_server.bat                Windows 一键启动预览脚本
  test_search.bat                   Windows 一键测试搜索脚本
  scripts/
    index_local_library.py          扫描本地资料并建立 SQLite 索引
    mcp_local_cases_server.py       MCP stdio 服务
    model_taxonomy.py               SHIFT/ROTATE/CONTEXT 分类模型
    preview_server.py               本地案例库预览服务
    test_search.py                  命令行搜索测试
  preview/
    index.html                      本地知识库预览页面
```

注意：`index/` 目录、SQLite 数据库、预览缓存和 Python 缓存都不会提交到 GitHub。它们应该由每个使用者在自己的电脑上生成。

## 创建本地案例数据库

第一步，准备本地案例资料文件夹。推荐在仓库同级目录创建：

```text
E:\智能体作业\策划案数据库
```

你可以放入这些文件：

```text
品牌案例 PDF
营销策划 PPTX
广告复盘 DOCX
竞品分析 XLSX
社媒文案 TXT / MD
结构化案例 JSON / CSV
```

第二步，安装本地 MCP 依赖：

```powershell
cd adplan-local-cases-mcp
python -m pip install -r requirements.txt
```

第三步，建立 SQLite 索引：

```powershell
python scripts\index_local_library.py --source "..\策划案数据库" --index ".\index\local_cases_relocated.sqlite" --reclassify-all
```

也可以在 Windows 上双击：

```text
adplan-local-cases-mcp/build_index.bat
```

建库成功后，会生成：

```text
adplan-local-cases-mcp/index/local_cases_relocated.sqlite
```

这个文件就是本地 MCP 知识库使用的 SQLite 数据库。

## 预览本地案例库

你可以先用本地预览页检查资料是否成功入库：

```powershell
cd adplan-local-cases-mcp
python scripts\preview_server.py --source "..\策划案数据库" --index ".\index\local_cases_relocated.sqlite" --port 8765
```

然后打开：

```text
http://127.0.0.1:8765
```

预览页支持：

1. 按关键词搜索案例。
2. 查看案例名称、路径、命中文本片段。
3. 按 SHIFT、ROTATE、CONTEXT 创意维度浏览。
4. 手动同步新加入的资料。

也可以双击：

```text
adplan-local-cases-mcp/preview_server.bat
```

## 测试本地搜索

建库后，可以先用命令行测试搜索是否正常：

```powershell
cd adplan-local-cases-mcp
python scripts\test_search.py --index ".\index\local_cases_relocated.sqlite" --query "小红书 运动 打卡 挑战 奖励机制"
```

如果能看到 `file_id`、`file_name`、`snippet` 等结果，说明 SQLite 索引已经可用。

## 连接本地 MCP 知识库

如果你使用 Codex 或其他支持 MCP 的运行环境，需要把 `local_cases` MCP 服务接进去。

本仓库提供了配置片段：

```text
adplan-local-cases-mcp/config_snippet.toml
```

典型配置如下：

```toml
web_search = "live"

[mcp_servers.local_cases]
command = "python"
args = ["scripts\\mcp_local_cases_server.py"]
cwd = "..\\adplan-local-cases-mcp"
enabled = true
startup_timeout_sec = 20
tool_timeout_sec = 120

[mcp_servers.local_cases.env]
PYTHONUTF8 = "1"
PYTHONIOENCODING = "utf-8"
LOCAL_CASE_LIBRARY_ROOT = "..\\策划案数据库"
LOCAL_CASE_INDEX = "index\\local_cases_relocated.sqlite"
MAX_SNIPPET_CHARS = "800"
DEFAULT_TOP_K = "10"
```

如果你的 `adplan-local-cases-mcp` 放在仓库内部，而不是仓库同级目录，可以把 `cwd` 改成：

```toml
cwd = ".\\adplan-local-cases-mcp"
```

关键环境变量说明：

```text
LOCAL_CASE_LIBRARY_ROOT   原始案例资料文件夹
LOCAL_CASE_INDEX          SQLite 索引文件路径
MAX_SNIPPET_CHARS         每条搜索结果最多返回多少字符
DEFAULT_TOP_K             默认返回多少条搜索结果
```

连接成功后，评估流程会优先通过 `local_cases` 检索本地案例，然后再与公开网络案例做平衡对照。

## MCP 工具能力

`local_cases` 服务暴露这些工具：

```text
local_case_search          搜索本地案例库，只返回摘要和证据片段
local_case_open            按 file_id 打开某个案例的局部内容
local_case_metadata        查看文件元信息和模型分类
local_case_model_browse    按 SHIFT/ROTATE/CONTEXT 维度浏览案例
```

默认报告通常只需要 `local_case_search`。只有当某个本地案例特别相关时，才会进一步打开局部内容，避免读取过多原始资料。

## 创意模型标签

本地 MCP 示例会给案例打三类标签：

```text
SHIFT    广告创意飞轮，例如 Surprise、Hybrid、Immersion、Frame Shift、Transformation
ROTATE   创意操作模型，例如 Replace、Opposite、Twist、Add、Take away、Exchange
CONTEXT  环境要素，例如媒体/视觉、语言/文案、游戏/参与
```

这些标签不是最终评分，而是帮助你快速理解案例的创意结构。例如，当你想找“游戏化参与机制”的案例时，可以按 `CONTEXT=game` 浏览；当你想找“沉浸式参与”的案例时，可以结合 `SHIFT=I` 和 `CONTEXT=game`。

## 默认报告之后还能做什么

默认 Excel 报告完成后，项目会询问：

```text
当前已经生成策划参考报告，仍可继续进行创意设计参考图和 PPT 设计参考，是否需要？
```

### 创意设计参考图

当你明确需要时，项目会读取报告中参考价值较高或风险较高的部分，生成差异化设计提示词，必要时调用本地图像生成能力，并打包：

```text
设计参考图_PROMPTS.txt
设计参考_参考的策划案品牌_策划参考值_设计的是哪一部分.jpg
design_reference_manifest.json
design_reference_images.zip
```

设计参考图只能作为方向参考，不能复制原案例的视觉、logo、slogan、版式或商标角色。

### PPT 设计参考

当你明确需要 PPT 参考时，项目会走外部 PPT skill 路由策略：

```text
默认使用 ../guizang-ppt-skill-main
需要多种不同风格或更广设计探索时使用 ../ppt-master-main
```

本仓库不会用本地脚本、python-pptx 或手写 OOXML 直接生成 PPTX。

## 本地预览报告

报告、设计参考图、PPT 参考完成后，可以启动模块化预览页。只生成报告时：

```powershell
python scripts\preview_server.py outputs\<output_folder> --background
```

如果包含创意设计参考图：

```powershell
python scripts\preview_server.py outputs\<output_folder> --design-dir <design_reference_dir> --background
```

如果包含 PPT 项目：

```powershell
python scripts\preview_server.py outputs\<output_folder> --ppt-project <ppt_project_path> --background
```

预览页面可以只显示报告，也可以组合显示报告、设计图和 PPT 模块。

## 文件和版本管理约定

本仓库现在采用以下约定：

1. `outputs/` 是本地运行产物目录，不提交到 GitHub。
2. `adplan-local-cases-mcp/index/` 是本地 SQLite 索引目录，不提交到 GitHub。
3. `node_modules/`、`.codex/`、缓存、临时文件、Excel 锁文件不提交。
4. 需要复现的流程写入脚本和 README，不依赖提交历史产物。
5. 本地案例库默认留在用户电脑上，不上传到远端仓库。

## 常见问题

### 我一定要有本地案例库吗？

不一定。没有本地案例库时，也可以用公开网络案例做评估。但如果你有自己的案例积累，接入本地 MCP 知识库后，报告会更贴近你的行业、品牌和团队经验。

### 本地案例库会上传到 GitHub 吗？

不会。`adplan-local-cases-mcp/index/`、SQLite 数据库和预览缓存都已经加入 `.gitignore`。你自己的原始案例资料也建议放在仓库外，例如 `..\策划案数据库`。

### 为什么要排除同公司或同品牌案例？

默认报告要判断“可参考但不抄袭”的外部成熟案例价值。如果同品牌、同公司、同集团案例参与评分，容易把已有内部资产误判为外部参考价值。除非你明确要求，否则这些案例会记录在 `可参考案例` 中，但不纳入评分。

### 支持中文文件名吗？

支持。建议在 Windows 环境下设置 UTF-8 输出，配置里也默认包含：

```text
PYTHONUTF8 = 1
PYTHONIOENCODING = utf-8
```

### 新增案例后需要重建数据库吗？

需要重新运行索引脚本。脚本支持增量更新，未变化的文件会跳过，新增或修改的文件会重新写入索引。

```powershell
cd adplan-local-cases-mcp
python scripts\index_local_library.py --source "..\策划案数据库" --index ".\index\local_cases_relocated.sqlite" --reclassify-all
```

### 如何确认 GitHub 上已经没有旧 outputs？

执行：

```powershell
git ls-files outputs
```

如果没有输出，说明 `outputs/` 已经不再被 Git 跟踪。之后生成的新报告仍会留在本地 `outputs/`，但不会进入 GitHub。

## 推荐第一次使用方式

如果你是第一次使用这个项目，建议按这个顺序来：

1. 克隆仓库并打开项目。
2. 准备一个本地案例资料文件夹，例如 `..\策划案数据库`。
3. 进入 `adplan-local-cases-mcp/` 安装依赖并建立索引。
4. 用 `test_search.py` 搜索一次，确认本地案例库可用。
5. 把 `config_snippet.toml` 接入 Codex 的 MCP 配置。
6. 上传或输入一份策划案。
7. 先跑 A 固定流程，生成默认 Excel 报告。
8. 根据报告结果决定是否继续做创意设计参考图或 PPT 设计参考。

这样你可以先得到稳定的策划评估，再按需要扩展视觉和提案输出。
