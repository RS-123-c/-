# DeepAgent 配电网能碳业务专家系统

本项目实现两个核心业务场景：

1. **园区碳排放核算**（Book1.xlsx 分钟级汇总 → 排放因子 → 碳排放量；服务端可一键生成 **Word .docx**，与 Cursor 中 Word MCP 同源 `uvx` 进程）
2. **实时天气 → 空调用能优化建议**（高德实况 + Book1 历史画像）

**书面报告（.docx）**：**服务端**：`POST /reports/carbon-docx`，或 `POST /agent/run` / `POST /v1/chat/completions` 中带 `generate_carbon_docx: true`（仅碳核算场景生效），在 **`data/`** 下写出文件。**Cursor** 中仍可连接 **Office-Word-MCP-Server**（见 `.cursor/mcp.json` 的 `szu-office-word-docx`）手工编排；生成文件可用 **WPS / Word** 打开。

系统采用「DeepAgent + LangChain 任务规划 + MCP 风格工具注册中心 + LangChain Tools 映射 + FastAPI 接口」组织；业务工具各有 **独立 stdio MCP** 进程（见 `app/mcp_services/`），便于 Cursor / Open WebUI 按需接入。

## 目录说明

- `app/`：核心代码（含 `app/mcp_services/` 独立 MCP 入口）
- `templates/`：可选参考模板（碳核算 Word 由服务端 MCP 或 Cursor Word MCP 生成）
- `data/`：`Book1.xlsx`、策略库及 **Word MCP 默认工作目录**（`szu-office-word-docx` 的 `cwd`）
- `scripts/`：示例数据与演示脚本

## 快速启动

### 1. 安装依赖

```bash
pip install -r requirements.txt
```

### 2. 生成示例 Excel 数据（若尚无 Book1）

```bash
python scripts/create_sample_data.py
```

### 3. 启动服务

```bash
python demo.py
```

服务默认运行在 `http://127.0.0.1:8000`。

## Cursor：独立 MCP 与 Word 编排

项目 `.cursor/mcp.json` 中配置：

- **7 个**本仓库 Python 工具（`python -m app.mcp_services...`，含 `PYTHONPATH`）
- **1 个** `szu-office-word-docx`：`uvx --from office-word-mcp-server word_mcp_server`，`cwd` 指向 `data/`

本机需已安装 **[uv](https://docs.astral.sh/uv/getting-started/installation/)** 且可执行 `uvx`。可在项目 `data/` 目录下手动启动 Word MCP 验证：`uvx --from office-word-mcp-server word_mcp_server`（与 `.cursor/mcp.json` 中配置一致）。

## LangChain / 大模型配置

若使用 LangChain + 大模型做意图与规划，请配置：

- `LLM_API_KEY`
- `LLM_MODEL`
- `LLM_BASE_URL`（可选）

若未配置，系统自动回退为**本地规则规划**。

## A2：MCP 注册中心 → LangChain Tools

- 注册中心维护工具元数据（当前 **7** 个业务工具，无「报告模板填充」）
- `LangChainMCPAdapter` 映射为 LangChain `StructuredTool`
- 规划器读取工具描述生成计划；**场景一**固定 3 步：汇总电量 → 因子 → 碳排放

## 主要接口

### 健康检查
- `GET /health`

### 查询工具清单
- `GET /tools`

### Word 文档助手（LLM + Word MCP）
- `POST /word/assistant`：body `{"user_input":"…"}`，与 WebUI 模型 `bishe2-word-assistant` 同源逻辑

### Agent 规划调试 / 预览 / 执行
- `POST /agent/debug`、`/agent/preview`、`/agent/run`
- `POST /agent/run` 请求体可含 `generate_carbon_docx: true`：碳核算成功时额外在 **`data/`** 生成 `.docx`，响应字段 `carbon_docx`（失败时为 `carbon_docx_error`）；可含 **`generate_cooling_docx: true`**：场景二时在 **`data/`** 生成空调建议 `.docx`（`structured_result.cooling_docx`）

### 碳核算 Word 报告（服务端 Word MCP）
- `POST /reports/carbon-docx`：body **二选一** — `{"user_input": "…"}`（与 agent 相同自然语言）或 `{"structured_result": {…}}`（须为 `POST /agent/run` 返回的 `structured_result`，`scene` 为 `carbon_report`）；可选 `filename`（仅 basename，`.docx`）

### Open WebUI：OpenAI 兼容
- `GET /v1/models`
- `POST /v1/chat/completions`（支持 `stream: true`）；请求体可选 **`generate_carbon_docx: true`**，碳核算时在助手正文末尾追加已生成的 Word 绝对路径（失败则追加错误说明）；场景二可选 **`generate_cooling_docx`**（`true`/`false`；省略时见下方 **空调 Word 自动**）

**API Base URL** 填 `http://127.0.0.1:8000/v1`（按实际部署修改）。

在 Open WebUI 中：**连接 → OpenAI API**，**API Key** 可填任意非空占位（本服务不校验 Key）。

**模型二选一**

| 模型 ID | 用途 |
|---------|------|
| `bishe2-deepagent` | 深圳大学能碳业务（碳核算、空调建议等）；可配合 `generate_carbon_docx` / `generate_cooling_docx` 或 `.env` 自动生成标准 Word |
| `bishe2-word-assistant` | **自由 Word**：用自然语言在 `data/` 下**新建**或**编辑**已有 `.docx`；优先 **`word_read_styled_outline`**（读 Word 样式+启发式角色）与 **`word_list_paragraphs`**；需 **LLM_API_KEY** 与 **uvx** |

同一连接下切换模型即可：查碳排用 `bishe2-deepagent`；说「把 `深圳大学_碳排放核算_当前.docx` 里标题改成红色黑体 18 磅」等改用 `bishe2-word-assistant`（只需 basename）。

**格式成功样例**：每次对话会在系统提示中自动附上 `data/` 下参考文档的段落样式表（默认 **`深圳大学_碳排放核算_当前.docx`**，可用环境变量 **`BISHE2_WORD_FORMAT_REFERENCE`** 改成别的 basename）。你手动调好版式后保存该文件，助手即可对齐同一套「主标题 / 小节 / 正文」逻辑。

调试等价接口：`POST /word/assistant`，body `{"user_input":"…"}`，返回 JSON（含 `assistant_text`、`tool_trace`）。

**一键自动生成 Word（推荐）**：在项目根目录 `.env` 增加一行并**重启 bishe2 服务**：

```env
BISHE2_WEBUI_AUTO_CARBON_DOCX=true
```

此后通过 WebUI 的聊天（`/v1/chat/completions`）完成**碳核算**时，服务端会自动在 `data/` 下生成 `.docx`，并在助手回复**末尾**追加 `[已生成 Word 报告]` 与绝对路径（需本机已安装 **uv** 且可执行 **uvx**）。

**空调建议 Word（场景二）**：默认**不**自动生成；在 `.env` 中设置 **`BISHE2_WEBUI_AUTO_COOLING_DOCX=true`** 并重启后，Open WebUI 走 `/v1/chat/completions` 且未传 `generate_cooling_docx` 时，场景二会每轮写出 **`data/`** 下 `.docx`。否则仅在自然语言里明确要求 Word/docx、或请求体 `generate_cooling_docx: true`、或规划器 `export_word_report` 时生成。

**同一文档上换时段更新**：开启 `BISHE2_WEBUI_AUTO_CARBON_DOCX` 且未在请求里指定 `filename` 时，默认每次写入 **`data/深圳大学_碳排放核算_当前.docx`**（先删后建，内容为**最新一次**核算结果，路径不变）。查别的时间段时仍打开该文件即可看到最新报告。可选环境变量：

- `BISHE2_CARBON_DOCX_FIXED_OUTPUT=你的报告.docx` — 凡未显式传 `filename` 的生成均用此 basename（覆盖写入）。
- `BISHE2_CARBON_DOCX_ROLLING_NAME=其它名.docx` — 在未设置 `BISHE2_CARBON_DOCX_FIXED_OUTPUT`、且开启 `BISHE2_WEBUI_AUTO_CARBON_DOCX` 时，用此名作为默认滚动文件（默认 `深圳大学_碳排放核算_当前.docx`）。

说明：服务端重建会**整份替换**该 Word 内由程序写入的正文；若你在 Word 里手写备注且需长期保留，请在 Word 中**另存备份**，或把固定输出改成一个你不再让服务覆盖的文件名。

其它方式：请求体中带 `generate_carbon_docx: true`（若客户端支持附加字段），或用 **Pipe / 外部脚本** 调用 `POST /reports/carbon-docx`。

## 演示脚本

```bash
python scripts/run_demo_cases.py
```

## 天气 API 配置

**本项目天气接口统一选用高德开放平台**。配置环境变量：

- `AMAP_API_KEY=你的高德 Key`（也支持别名 `AMAP_KEY`）

项目启动时会加载根目录 `.env`（不会覆盖已在环境中的变量）。

**若在 Windows「系统环境变量」里新增或修改了 Key，必须完全退出并重新打开 Cursor（以及已打开的终端），再运行 Python**，否则当前进程仍是旧环境，会一直走 mock。

未配置 Key 时返回 mock 天气，便于演示。

## Open WebUI：`open-webui serve` 报错（PyTorch / LangChain / LRScheduler）

若在**全局 Python**（例如 `D:\python`）里执行 `open-webui serve` 出现：

- `PyTorch >= 2.4 is required but found 2.x`
- `Failed to initialize NumPy: _ARRAY_API not found`
- `NameError: name 'LRScheduler' is not defined`（多由 **torch、numpy、transformers、sentence-transformers** 版本互斥引起）

说明 **Open WebUI 与当前环境里其它包冲突**，不建议继续在同一全局环境硬修。

**推荐做法：用 Docker 跑 Open WebUI**（与 bishe2、与本机 `D:\python` 隔离）：

```powershell
docker run -d -p 3000:8080 --add-host=host.docker.internal:host-gateway -v open-webui:/app/backend/data --name open-webui ghcr.io/open-webui/open-webui:main
```

浏览器打开 `http://localhost:3000`；连接 bishe2 时 API Base 填 `http://host.docker.internal:8000/v1`（先在本机运行 `python demo.py`）。

**备选**：单独建虚拟环境，仅用于 Open WebUI，再 `pip install open-webui`；仍失败时再配合升级 `torch`（≥2.4）与匹配的 `numpy`，或改用官方文档中的安装方式。
