"""
Deep Agent 唯一入口：配置在文件开头；依赖见同目录 `pyproject.toml`。

运行（在 `deepagent_template` 目录下）::

    uv sync
    uv run python run_deep_agent.py

仓库根需存在 `data/Book1.xlsx`、`templates/校园空调节能通俗策略.md`（可选）等；业务代码在
`skills/szu_tool_bindings/`，**不**再依赖 `app` 包。
"""
from __future__ import annotations

# =============================================================================
# 用户配置（同名环境变量优先；可与仓库根目录 `.env` 联用）
# =============================================================================
import os
import re
from pathlib import Path
from typing import Any, Dict

_TEMPLATE_DIR = Path(__file__).resolve().parent
_PROJECT_ROOT = _TEMPLATE_DIR.parent

try:
    from dotenv import load_dotenv

    load_dotenv(_PROJECT_ROOT / ".env", override=False)
except ImportError:
    pass


def _env_bool(name: str, default: str = "") -> bool:
    v = (os.getenv(name) or default).strip().lower()
    return v in ("1", "true", "yes", "on")


# --- LLM：LiteLLM（DashScope 等）或 OpenAI 兼容 ---
MODEL_NAME = (os.getenv("MODEL_NAME") or "").strip()
API_KEY = (os.getenv("API_KEY") or os.getenv("LLM_API_KEY") or "").strip()
API_BASE = (os.getenv("API_BASE") or os.getenv("LLM_BASE_URL") or "").strip()
LLM_MODEL = (os.getenv("LLM_MODEL") or "gpt-4o-mini").strip()
BISHE2_LITELLM_MAX_TOKENS = int(os.getenv("BISHE2_LITELLM_MAX_TOKENS", "4096"))

_USE_LITELLM = _env_bool("BISHE2_USE_LITELLM", "") or bool(
    (os.getenv("MODEL_NAME") or "").strip() and (os.getenv("API_KEY") or os.getenv("LLM_API_KEY") or "").strip()
)

# --- 业务数据 / 模板目录（由 _ensure_skills_runtime_env 写入 os.environ；也可事先自行 export）---
# BISHE2_SKILLS_REPO_ROOT、BISHE2_SKILLS_DATA_DIR（Book1.xlsx）、BISHE2_SKILLS_TEMPLATE_DIR（空调策略 md）

# --- Word MCP（stdio，与主工程约定一致）---
BISHE2_AGENT_WORD_MCP = _env_bool("BISHE2_AGENT_WORD_MCP", "true")
_DATA_DIR = str((_PROJECT_ROOT / "data").resolve())
WORD_DOCUMENT_MCP_SERVER = {
    "docx-mcp": {
      "transport": "stdio",
      "command": "uvx",
      "args": [
        "--from", "office-word-mcp-server", "word_mcp_server"
      ]
    },
}

# --- 系统提示（深大能碳业务）---
SYSTEM_PROMPT = """你是深圳大学（深大）校园能碳业务助手。数据基础为 Book1.xlsx 分钟级用电（约 2020-05～2020-12）。

业务规则：
- carbon_report：须调用 aggregate_szu_consumption → get_emission_factor → calculate_carbon_emission（可按需调整参数，但须完成碳核算链）。
- weather_inquiry：仅实况天气时只须 get_weather；勿拉 Book1 历史。
- cooling_optimization：须结合实况与历史，依次使用 get_weather、summarize_szu_dataset_meta、analyze_szu_temp_ac_profile、generate_szu_ac_advice（可穿插思考，但不要跳过最终建议）。

文档生成规则（重点）：
- 若用户要求“碳核算报告 docx”，优先使用固定模板函数 generate_carbon_accounting_docx（参数化填充）。
- 若用户要求“节能建议报告 docx”，优先使用固定模板函数 generate_energy_saving_advice_docx（参数化填充）。
- 若用户要求“带图表分析”，先调用 export_szu_analysis_chart_bundle（或单图函数），再将图表路径通过 chart_image_paths 传给文档函数完成嵌图。
- 图表入报告时，除 chart_image_paths 外，还应把分析结论通过 analysis_insights 传给文档函数，确保报告含“图表解读”而不只是图片。
- 上述两类报告生成时，不要调用 Word MCP 工具；应使用固定模板函数以保证结果稳定、可复现。
- 仅当用户是“通用 Word 编辑/排版/改写已有文档”需求时，才使用 Word MCP 工具。

深度分析建议：
- 对 Book1 的深度分析优先调用 analyze_szu_energy_patterns，并按需补充导出趋势曲线（export_szu_trend_line_chart）、分项柱状图（export_szu_breakdown_bar_chart）、温度-负荷散点图（export_szu_temp_ac_scatter_chart）。
- 若用户是“查询某一天空调数据（如 2020-05-01）”，优先使用 query_szu_ac_data（query_date=该日期；默认按整天过滤）。
- 生成建议时尽量结合峰谷时段、空调占比、温度相关性给出可执行动作，而非泛化建议。
- 若用户指定“文件名/文件名称”，必须把纯文件名传入 filename 参数（如 xxx.png / xxx.docx），并在答复中返回最终保存路径。

不要编造工具返回；参数不确定时用合理默认（如未给月份则 2020-05）。不要随意使用 write_file / execute / task 等内置能力处理与能碳业务无关的请求，除非用户明确要求。
"""




def _build_chat_model():
    if _USE_LITELLM and API_KEY and (MODEL_NAME or LLM_MODEL):
        from langchain_litellm import ChatLiteLLM

        return ChatLiteLLM(
            model=(MODEL_NAME or LLM_MODEL).strip(),
            api_key=API_KEY,
            api_base=API_BASE or None,
            temperature=0.0,
            max_tokens=BISHE2_LITELLM_MAX_TOKENS,
        )
    ak = (os.getenv("LLM_API_KEY") or os.getenv("OPENAI_API_KEY") or "").strip()
    if not ak:
        return None
    from langchain_openai import ChatOpenAI

    kwargs: Dict[str, Any] = {
        "api_key": ak,
        "model": LLM_MODEL,
        "temperature": 0,
        "timeout": 120.0,
        "max_retries": 0,
    }
    bu = (os.getenv("LLM_BASE_URL") or os.getenv("OPENAI_BASE_URL") or "").strip()
    if bu:
        kwargs["base_url"] = bu
    return ChatOpenAI(**kwargs)


def _ensure_skills_runtime_env() -> None:
    """供 campus_tool_impl 解析数据与模板路径（不依赖 app.config）。"""
    root = str(_PROJECT_ROOT.resolve())
    os.environ["BISHE2_SKILLS_REPO_ROOT"] = root
    os.environ.setdefault("BISHE2_SKILLS_DATA_DIR", str((_PROJECT_ROOT / "data").resolve()))
    os.environ.setdefault("BISHE2_SKILLS_TEMPLATE_DIR", str((_PROJECT_ROOT / "templates").resolve()))


def _load_szu_tools():
    import sys
    from importlib.util import module_from_spec, spec_from_file_location

    _ensure_skills_runtime_env()
    bindings_dir = str((_TEMPLATE_DIR / "skills" / "szu_tool_bindings").resolve())
    if bindings_dir not in sys.path:
        sys.path.insert(0, bindings_dir)

    path = _TEMPLATE_DIR / "skills" / "szu_tool_bindings" / "tool_bindings.py"
    spec = spec_from_file_location("szu_tool_bindings", path)
    if spec is None or spec.loader is None:
        raise RuntimeError("无法加载 skills/szu_tool_bindings/tool_bindings.py")
    mod = module_from_spec(spec)
    spec.loader.exec_module(mod)
    return list(mod.get_szu_tools())


# =============================================================================
# 运行逻辑
# =============================================================================
import argparse
import asyncio
import json
import sys
from typing import Optional

from deepagents import create_deep_agent
from deepagents.backends.filesystem import FilesystemBackend
from langchain_mcp_adapters.client import MultiServerMCPClient
from langgraph.checkpoint.memory import MemorySaver

_AGENT_SINGLETON: dict[str, Any] = {"agent": None, "mcp_client": None, "model_ready": False}


async def _load_word_mcp_tools() -> tuple[list[Any], MultiServerMCPClient | None]:
    if not BISHE2_AGENT_WORD_MCP:
        return [], None
    client = MultiServerMCPClient(WORD_DOCUMENT_MCP_SERVER)
    tools = list(await client.get_tools())
    return tools, client


def _materialize_docx_from_agent_text(agent_text: str) -> str | None:
    """
    Best-effort safety net: if the agent *claims* it saved a .docx but the tool
    didn't actually write a file, we create one under ./data so the run output
    matches reality.
    """
    if not agent_text:
        return None

    # Common patterns in agent replies.
    m = re.search(r"\*\*([^*\n\r]+?\.docx)\*\*", agent_text, flags=re.IGNORECASE)
    if not m:
        m = re.search(r"文件名称为[:：]\s*([^\s]+?\.docx)\b", agent_text, flags=re.IGNORECASE)
    if not m:
        return None

    filename = Path(m.group(1)).name
    out_dir = (_PROJECT_ROOT / "data").resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    out_path = (out_dir / filename).resolve()

    try:
        from docx import Document  # python-docx
    except Exception:
        return None

    doc = Document()
    # First non-empty line as title; otherwise fall back to filename.
    lines = [ln.strip() for ln in agent_text.splitlines() if ln.strip()]
    title = lines[0] if lines else filename
    doc.add_heading(title, level=0)

    # Add the whole agent text for traceability.
    for ln in lines[1:]:
        doc.add_paragraph(ln)

    # Always overwrite so the Word content matches the final agent text.
    # Write to a temp file then replace atomically to avoid corrupt/partial docx.
    tmp_path = out_path.with_name(f".{out_path.name}.tmp")
    doc.save(str(tmp_path))
    try:
        os.replace(str(tmp_path), str(out_path))
        return str(out_path)
    except PermissionError:
        # Common on Windows when the target docx is open in Word.
        alt_path = out_path.with_name(f"{out_path.stem}_from_agent{out_path.suffix}")
        try:
            os.replace(str(tmp_path), str(alt_path))
            return str(alt_path)
        finally:
            try:
                if tmp_path.exists():
                    tmp_path.unlink(missing_ok=True)
            except Exception:
                pass


async def amain(user_query: str) -> None:
    agent_text, result = await invoke_deep_agent(user_query=user_query, thread_id="deepagent-template")
    print(f"Agent 响应:\n{agent_text}")
    if not result.get("messages"):
        print(json.dumps(result, indent=2, ensure_ascii=False, default=str))


async def _get_or_create_agent() -> tuple[Any, Optional[MultiServerMCPClient]]:
    if _AGENT_SINGLETON["agent"] is not None and _AGENT_SINGLETON["model_ready"]:
        return _AGENT_SINGLETON["agent"], _AGENT_SINGLETON["mcp_client"]

    model = _build_chat_model()
    if model is None:
        raise RuntimeError("未配置聊天模型：请设置 MODEL_NAME+API_KEY+API_BASE 或 LLM_API_KEY+LLM_MODEL。")

    szu_tools = _load_szu_tools()
    word_tools: list[Any] = []
    mcp_client: MultiServerMCPClient | None = None
    if BISHE2_AGENT_WORD_MCP:
        word_tools, mcp_client = await _load_word_mcp_tools()
    all_tools: list[Any] = [*szu_tools, *word_tools]

    backend = FilesystemBackend(root_dir=str(_TEMPLATE_DIR.resolve()))
    agent = create_deep_agent(
        model=model,
        tools=all_tools,
        system_prompt=SYSTEM_PROMPT,
        backend=backend,
        skills=["/skills/"],
        checkpointer=MemorySaver(),
        name="bishe2-deepagent-template",
    )
    _AGENT_SINGLETON["agent"] = agent
    _AGENT_SINGLETON["mcp_client"] = mcp_client
    _AGENT_SINGLETON["model_ready"] = True
    return agent, mcp_client


async def invoke_deep_agent(user_query: str, thread_id: str = "deepagent-api") -> tuple[str, Dict[str, Any]]:
    """
    Reusable API entry for app/api.py.
    Returns: (assistant_text, raw_result)
    """
    agent, _ = await _get_or_create_agent()
    result = await agent.ainvoke(
        {"messages": [{"role": "user", "content": user_query}]},
        {"recursion_limit": 64, "configurable": {"thread_id": thread_id}},
    )
    messages = result.get("messages") or []
    if not messages:
        return json.dumps(result, ensure_ascii=False, default=str), result
    last = messages[-1]
    content = getattr(last, "content", None)
    return (content if content is not None else str(last)), result


def main() -> None:
    parser = argparse.ArgumentParser(description="Deep Agent（深大能碳，入口为 run_deep_agent.py）")
    # parser.add_argument(
    #      "query",
    #       nargs="?",
    #       default=(
    #           "请按校园能碳场景二：先取深圳大学区位实况天气，再读取 Book1 数据集元信息、"
    #         "做气温-空调画像分析，并生成通俗空调节电建议（可调用 generate_szu_ac_advice）。"
    #          "用一两句话总结要点。"
    #          "将分析结果整理成一份文档，文档标题为：空调节电建议.docx"
    #      ),
    #      help="用户指令（默认演示场景二链路）",
    #  )
    # parser.add_argument(
    #     "query",
    #     nargs="?",
    #     default=(
    #         f"""生成一份2020-05-01到2020-06-12的碳排放核算报告,文件名称为：深圳大学_碳排放核算234.docx。
    #         输出你的逻辑思维链，做了哪些事情，调用了什么工具。
    #         """
    #     ),
    #     help="用户指令（默认演示场景二链路）"
    # )
    # parser.add_argument(
    #     "query",
    #     nargs="?",
    #     default=(
    #         f"""生成一份2020-05-01到2020-06-12的空调曲线图。
            
    #         """
    #     ),
    #     help="用户指令（默认演示场景二链路）"
    # )
    parser.add_argument(
        "query",
        nargs="?",
        default=(
            f"""查询2020-05-01的空调数据。它的变化趋势是怎么样的，并给出当天的节能建议与绘图分析，整理成一个文档报告。
            文件名：123.docx
            """
        ),
        help="用户指令（默认演示场景二链路）"
    )
    # parser.add_argument(
    #     "query",
    #     nargs="?",
    #     default=(
    #         f"""你能实现哪些功能，你觉得针对你能实现的场景而言，有什么可以改进的地方吗。"""
    #     ),
    #     help="用户指令（默认演示场景二链路）"
    # )
    args = parser.parse_args()

    if sys.platform == "win32":
        asyncio.set_event_loop_policy(asyncio.WindowsSelectorEventLoopPolicy())

    try:
        asyncio.run(amain(args.query))
    except ValueError as e:
        print(f"配置错误: {e}")
        sys.exit(1)
    except Exception as e:
        print(f"执行出错：{type(e).__name__} - {e}")
        import traceback

        traceback.print_exc()
        sys.exit(1)


if __name__ == "__main__":
    main()
