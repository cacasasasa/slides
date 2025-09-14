# --- robust import bootstrap: keep this at the very top ---
import sys, types, importlib.util
from pathlib import Path

HERE = Path(__file__).resolve()
ROOT = HERE.parent
APP_DIR = ROOT / "app"

if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

if "app" not in sys.modules:
    m = types.ModuleType("app")
    m.__path__ = [str(APP_DIR)] if APP_DIR.exists() else []
    sys.modules["app"] = m

try:
    import app.models  # noqa
except Exception:
    mp = ROOT / "models.py"
    if mp.exists():
        spec = importlib.util.spec_from_file_location("app.models", mp)
        mod = importlib.module_from_spec(spec)
        assert spec and spec.loader
        spec.loader.exec_module(mod)  # type: ignore
        sys.modules["app.models"] = mod

try:
    import app.render  # noqa
except Exception:
    rp = ROOT / "render.py"
    if rp.exists():
        spec = importlib.util.spec_from_file_location("app.render", rp)
        mod = importlib.module_from_spec(spec)
        assert spec and spec.loader
        spec.loader.exec_module(mod)  # type: ignore
        sys.modules["app.render"] = mod
# --- end bootstrap ---

import os, json, asyncio
from typing import Optional

import gradio as gr

# 自动加载 .env
try:
    from dotenv import load_dotenv
    load_dotenv()
except Exception:
    pass

# 引入模型与渲染
RENDER_IMPORT_ERROR = None
try:
    from app.render import render_pptx
except Exception as e:
    render_pptx = None  # type: ignore
    RENDER_IMPORT_ERROR = f"导入 app.render.render_pptx 失败: {e}"

MODELS_IMPORT_ERROR = None
try:
    from app.models import SlideDeck  # type: ignore
except Exception as e:
    MODELS_IMPORT_ERROR = f"导入 app.models 失败: {e}"
    try:
        from models import SlideDeck  # type: ignore
        MODELS_IMPORT_ERROR = None
    except Exception:
        pass

# 引入 Agent 与 Runner（仅当不跳过 LLM 时会用到）
AGENT_IMPORT_ERROR = None
try:
    from agents import Agent, Runner  # type: ignore
except Exception as e:
    AGENT_IMPORT_ERROR = (
        "无法导入 agents 包，需要提供 Agent 与 Runner 类\n"
        f"原始错误: {e}"
    )
    Agent = Runner = None  # type: ignore


def build_user_need(topic: str, audience: str, sections: str) -> str:
    sec_list = [s.strip() for s in sections.split(",") if s.strip()]
    sec_text = "、".join(sec_list) if sec_list else "目标 成本 评估 指标 演示样例 与下一步路线"
    return f"主题是 {topic} 目标受众是 {audience} 希望包含 {sec_text}"


from pathlib import Path as _P

def read_input_file(path: str) -> str:
    p = _P(path).expanduser().resolve()
    if not p.exists():
        raise FileNotFoundError(f"找不到输入文件: {p}")
    ext = p.suffix.lower()
    if ext in [".txt", ".md", ".json"]:  # ← 新增 .json
        return p.read_text(encoding="utf-8")
    if ext == ".docx":
        from docx import Document
        doc = Document(str(p))
        return "\n".join(par.text for par in doc.paragraphs)
    if ext == ".pdf":
        from pypdf import PdfReader
        reader = PdfReader(str(p))
        texts = []
        for page in reader.pages:
            try:
                texts.append(page.extract_text() or "")
            except Exception:
                texts.append("")
        text = "\n".join(texts).strip()
        if not text:
            raise ValueError("PDF 似乎是扫描件 无法直接提取文字 请先 OCR 或换可复制文本的文件")
        return text
    raise ValueError(f"暂不支持的文件类型: {ext} 仅支持 .txt .md .docx .pdf .json")


def deck_preview_dict(deck: "SlideDeck") -> dict:
    return {
        "topic": deck.topic,
        "num_slides": len(deck.slides),
        "slides": [
            {
                "type": getattr(s, "type", "content"),
                "title": getattr(s, "title", ""),
                "has_image": bool(getattr(s, "image", None)),
                "has_table": bool(getattr(s, "table", None)),
                "has_chart": bool(getattr(s, "chart", None)),
                "viz_title": getattr(s, "viz_title", None),
                "has_notes": bool(getattr(s, "notes", None)),
            }
            for s in deck.slides
        ],
    }


def _clip(s: str, max_len: int) -> str:
    if not isinstance(s, str):
        return s
    return s if len(s) <= max_len else s[:max_len]


def _qc_autofix(deck: SlideDeck) -> SlideDeck:
    for idx, s in enumerate(deck.slides):
        if getattr(s, "title", None):
            s.title = _clip(s.title, 15)
        blt = getattr(s, "bullets", None) or []
        blt = blt[:8]
        blt = [_clip(str(x), 20) for x in blt]
        s.bullets = blt
        is_cover = idx == 0
        is_last = idx == len(deck.slides) - 1
        if not is_cover and not is_last and not getattr(s, "notes", None):
            s.notes = "；".join([f"要点{j+1}：{x}" for j, x in enumerate(s.bullets)]) or "本页口播说明"
        # visual_suggestion 兜底（兼容老数据）
        if not getattr(s, "visual_suggestion", None):
            if getattr(s, "chart", None):
                try:
                    ctype = s.chart.type if hasattr(s.chart, "type") else s.chart.get("type")
                except Exception:
                    ctype = "column"
                s.visual_suggestion = f"结合{ctype}图展示关键维度对比"
            elif getattr(s, "table", None):
                s.visual_suggestion = "用表格展示关键指标对比"
            else:
                s.visual_suggestion = "条列式信息为主 如有指标可增补简短表格"
    return deck


# -------- JSON 序列化兼容函数 --------
def _to_json(model) -> str:
    if hasattr(model, "model_dump"):   # pydantic v2
        data = model.model_dump()
    else:                              # pydantic v1
        data = model.dict()
    return json.dumps(data, ensure_ascii=False, indent=2)


async def run_generation(
    topic: str,
    audience: str,
    sections: str,
    planner_prompt: str,
    writer_prompt: str,
    orchestrator_prompt: str,
    input_file: Optional[str],
    template_file: Optional[str],
    bg_image: Optional[str],
    render_toggle: bool,
    output_name: str,
    api_key: str,
    skip_llm: bool,   # ← 新增：跳过 Planner/Writer
):
    # 只有在不跳过 LLM 时才强制需要 API key
    if not skip_llm:
        if api_key:
            os.environ["OPENAI_API_KEY"] = api_key
        elif not os.getenv("OPENAI_API_KEY"):
            return (None, None, None, "❌ 请提供 OPENAI_API_KEY 或在界面输入，或启用“跳过 LLM”直接渲染 JSON", None)

    if MODELS_IMPORT_ERROR:
        return (None, None, None, f"❌ {MODELS_IMPORT_ERROR}", None)
    if AGENT_IMPORT_ERROR and not skip_llm:
        return (None, None, None, f"❌ {AGENT_IMPORT_ERROR}", None)
    if RENDER_IMPORT_ERROR and render_toggle:
        return (None, None, None, f"❌ {RENDER_IMPORT_ERROR}", None)

    # 读取输入（支持 .json）
    if input_file:
        user_need = read_input_file(input_file)
        log = f"📂 已读取输入文件: {input_file}\n"
    else:
        user_need = build_user_need(topic, audience, sections)
        log = "🔹 使用 Topic/Audience/Sections 组装需求\n"

    refined = None

    # 如果选择跳过 LLM，尝试把输入直接当作 SlideDeck JSON
    if skip_llm and input_file:
        try:
            data = json.loads(user_need)
            refined = SlideDeck(**data)  # 直接构造
            log += "⏭ 跳过 Planner/Writer：使用上传的 SlideDeck JSON\n"
        except Exception as e:
            return (None, None, None, f"❌ JSON 解析失败：{e}", None)

    # 否则走 Planner → Writer
    if refined is None:
        log += "🔹 Step 1 Planner\n"
        planner = Agent(name="Planner", instructions=planner_prompt, output_type=SlideDeck)  # type: ignore
        plan_result = await Runner.run(planner, user_need)  # type: ignore
        deck = plan_result.final_output_as(SlideDeck)

        log += "🔹 Step 2 Writer\n"
        writer = Agent(name="Writer", instructions=writer_prompt, output_type=SlideDeck)  # type: ignore
        write_result = await Runner.run(writer, _to_json(deck))
        refined = write_result.final_output_as(SlideDeck)

    # 本地兜底质检
    refined = _qc_autofix(refined)

    # Step 3 Orchestrator（可选；即便跳过 LLM，也可以用它做质检/补齐）
    if orchestrator_prompt.strip():
        log += "🔹 Step 3 Orchestrator 质检\n"
        from json import loads, dumps
        try:
            # 某些环境下 refined 可能是 pydantic v1/v2，不同 dump 接口都兼容处理
            refined_json = refined.model_dump_json() if hasattr(refined, "model_dump_json") else json.dumps(refined.dict(), ensure_ascii=False)
        except Exception:
            refined_json = json.dumps(refined, default=lambda o: getattr(o, "__dict__", str(o)), ensure_ascii=False)

        orchestrator = Agent(name="Orchestrator", instructions=orchestrator_prompt, output_type=SlideDeck)  # type: ignore
        orch_in = {
            "deck": json.loads(refined_json),
            "render_context": {
                "path": str(_P(output_name or "output.pptx").expanduser().resolve()),
                "template_path": str(_P(template_file).expanduser().resolve()) if template_file else None,
                "bg_image": str(_P(bg_image).expanduser().resolve()) if bg_image else None
            }
        }
        orch = await Runner.run(orchestrator, json.dumps(orch_in, ensure_ascii=False))  # type: ignore
        try:
            refined = orch.final_output_as(SlideDeck)
        except Exception:
            log += "⚠️ Orchestrator 输出不合规 已回退至本地质检版本\n"

    # 预览
    preview = deck_preview_dict(refined)
    preview_json = json.dumps(preview, ensure_ascii=False, indent=2)

    # 可选渲染 只调用一次
    ppt_path = None
    if render_toggle:
        out_path = _P(output_name or "output.pptx").expanduser().resolve()
        log += f"🔹 渲染 PPT -> {out_path}\n"
        template = str(_P(template_file).resolve()) if template_file else None
        bg = str(_P(bg_image).resolve()) if bg_image else None
        ppt_path = render_pptx(deck=refined, path=str(out_path), template_path=template, bg_image=bg)

        try:
            # 同步保存最终 JSON
            _P(str(out_path).replace(".pptx", ".json")).write_text(
                refined.model_dump_json(indent=2, ensure_ascii=False), encoding="utf-8"
            )
            log += f"📝 已保存最终 SlideDeck JSON: {str(out_path).replace('.pptx', '.json')}\n"
        except Exception:
            pass

    log += "✅ 完成\n"
    return _to_json(refined), preview_json, ppt_path, log, ppt_path


with gr.Blocks(title="Slide Agent Prompt Playground", fill_height=True) as demo:
    gr.Markdown(
        "## Slide Agent Prompt Playground\n"
        "Planner → Writer → Orchestrator 三步链路，可一键渲染 PPT；支持直接上传完整 SlideDeck JSON"
    )

    with gr.Row():
        with gr.Column(scale=1):
            topic = gr.Textbox(label="Topic", value="Slide generation agent 的系统设计")
            audience = gr.Textbox(label="Audience", value="懂业务的AI产品经理")
            sections = gr.Textbox(label="Sections（逗号分隔）", value="目录, 章节示例, 图表页, 趋势, 总结")
            input_file = gr.File(
                label="输入文件（.txt .md .docx .pdf .json）",
                file_types=[".txt", ".md", ".docx", ".pdf", ".json"],
                interactive=True
            )

            with gr.Accordion("渲染选项（可选）", open=False):
                template = gr.File(label="PPTX 模板（可选）", file_types=[".pptx"], interactive=True)
                bg_image = gr.File(label="背景图片（可选）", file_types=[".png", ".jpg", ".jpeg"], interactive=True)
                render_toggle = gr.Checkbox(label="渲染 PPT", value=False)
                output_name = gr.Textbox(label="输出文件名", value="output.pptx")

            run_btn = gr.Button("运行", variant="primary")

        with gr.Column(scale=1):
            planner_prompt = gr.TextArea(label="Planner System Prompt", lines=14, value="请粘贴或使用默认")
            writer_prompt  = gr.TextArea(label="Writer System Prompt",  lines=14, value="请粘贴或使用默认")
            orchestrator_prompt = gr.TextArea(label="Orchestrator System Prompt",  lines=14, value="请粘贴或使用默认")

    with gr.Row():
        api_key = gr.Textbox(label="OpenAI API Key", type="password", placeholder="不跳过 LLM 时需要")
        skip_llm = gr.Checkbox(label="输入为完整 SlideDeck JSON（跳过 Planner/Writer）", value=False)

    with gr.Row():
        json_full = gr.Code(label="最终 SlideDeck JSON", language="json")
        json_preview = gr.Code(label="简要预览 JSON（含 type / has_image / viz_title）", language="json")

    with gr.Row():
        ppt_path_text = gr.Textbox(label="PPT 输出路径", interactive=False)
        ppt_file = gr.File(label="下载 PPT", interactive=False)
        logs = gr.Textbox(label="运行日志", interactive=False, lines=12)

    run_btn.click(
        fn=run_generation,
        inputs=[
            topic, audience, sections,
            planner_prompt, writer_prompt, orchestrator_prompt,
            input_file, template, bg_image,
            render_toggle, output_name,
            api_key, skip_llm,
        ],
        outputs=[json_full, json_preview, ppt_path_text, logs, ppt_file],
        api_name="run_generation"
    )

# ---- 兼容老版或新版 Gradio 启动 ----
if __name__ == "__main__":
    q = getattr(demo, "queue", None)
    if callable(q):
        try:
            demo.queue(concurrency_count=2, max_size=16).launch(
                server_name="0.0.0.0",
                server_port=7860,
                show_error=True
            )
        except TypeError:
            demo.queue().launch(
                server_name="0.0.0.0",
                server_port=7860,
                show_error=True
            )
    else:
        demo.launch(
            server_name="0.0.0.0",
            server_port=7860,
            show_error=True
        )
