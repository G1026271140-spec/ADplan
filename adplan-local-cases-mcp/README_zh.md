# AdPlan Local Cases MCP（Windows）

这个项目把本地策划案/广告案例资料库接入 Codex MCP，并额外按两个创意模型生成分类数据库：

- `SHIFT` 广告创意飞轮：Surprise、Hybrid、Immersion、Frame Shift、Transformation。
- `ROTATE` 创意操作模型：Replace、Opposite、Twist、Add、Take away、Exchange。
- `CONTEXT` 环境要素环：媒体/视觉、语言/文案、游戏/参与。

默认本地资料库路径：

```text
..\策划案数据库
```

## 1. 安装依赖

```powershell
cd ..\adplan-local-cases-mcp
python -m pip install -r requirements.txt
```

## 2. 建立索引和模型分类

```powershell
python scripts\index_local_library.py --source "..\策划案数据库" --index ".\index\local_cases_relocated.sqlite" --reclassify-all
```

也可以双击 `build_index.bat`。索引脚本会：

- 提取 `txt/md/csv/json/docx/pptx/xlsx/pdf` 的文本。
- 写入全文搜索表 `files/chunks/chunks_fts`。
- 写入模型分类表 `model_dimensions/file_model_scores/file_model_summary`。
- 新内容加入资料库后再次运行即可增量更新；未变化文件会跳过，缺失分类的文件会补分类。

## 3. 本地预览页

```powershell
python scripts\preview_server.py --source "..\策划案数据库" --index ".\index\local_cases_relocated.sqlite" --port 8765
```

然后打开：

```text
http://127.0.0.1:8765
```

也可以双击 `preview_server.bat`。预览服务会每 60 秒扫描一次资料库并同步 SQLite，因此新加入的案例会进入知识库、案例库和模型分类视图。页面支持：

- 关键词搜索，例如 `游戏`、`汽车`、`打卡`、`文案`。
- 按 `SHIFT`、`ROTATE`、`CONTEXT` 三列模型维度筛选。
- 查看每个案例的主分类、分数、命中词、证据片段和本地路径。
- 点击右上角 `同步` 手动刷新。

## 4. 测试搜索

```powershell
python scripts\test_search.py --index ".\index\local_cases_relocated.sqlite" --query "小红书 运动 打卡 挑战 奖励机制"
```

也可以双击 `test_search.bat`。

## 5. MCP 配置

类型：`STDIO`

名称：

```text
local_cases
```

启动命令：

```text
python
```

参数：

```text
..\adplan-local-cases-mcp\scripts\mcp_local_cases_server.py
```

工作目录：

```text
..\adplan-local-cases-mcp
```

环境变量：

```text
LOCAL_CASE_LIBRARY_ROOT = ..\策划案数据库
LOCAL_CASE_INDEX = index\local_cases_relocated.sqlite
MAX_SNIPPET_CHARS = 800
DEFAULT_TOP_K = 10
```

## 6. MCP 工具

- `local_case_search`：搜索本地案例库，只返回摘要。
- `local_case_open`：按 `file_id` 打开局部内容，限制字符数。
- `local_case_metadata`：读取文件元信息和模型分类。
- `local_case_model_browse`：按模型维度浏览知识库。比如用户说“我想看游戏当前的知识库”，可调用 `context_dimension="game"`；如果说“看沉浸参与类游戏案例”，可调用 `shift_dimension="I", context_dimension="game"`。

## 7. 主要数据库表

- `files`：文件级元数据。
- `chunks` / `chunks_fts`：正文切片与全文索引。
- `model_dimensions`：SHIFT、ROTATE、CONTEXT 的维度定义。
- `file_model_scores`：每个文件在每个维度上的分数、命中词、证据片段。
- `file_model_summary`：每个文件的主 SHIFT、主 ROTATE、主 CONTEXT 标签。
