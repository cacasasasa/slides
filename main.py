# main.py
import os, argparse, asyncio, json, time, base64, webbrowser
from pathlib import Path
from dotenv import load_dotenv
from app.models import SlideDeck
from app.render import render_pptx
from agents import Agent, Runner
import requests  # 新增

def load_prompts(path="app/prompts.yaml"):
    import yaml
    if not os.path.exists(path):
        raise FileNotFoundError(f"未找到 {path}")
    with open(path, "r", encoding="utf-8") as f:
        return yaml.safe_load(f)

def build_user_need(topic: str, audience: str, sections: str) -> str:
    sec_list = [s.strip() for s in sections.split(",") if s.strip()]
    sec_text = "、".join(sec_list) if sec_list else "目标 成本 评估 指标 演示样例 与下一步路线"
    return f"主题是 {topic} 目标受众是 {audience} 希望包含 {sec_text}"

def read_input_file(path: str) -> str:
    p = Path(path).expanduser().resolve()
    if not p.exists():
        raise FileNotFoundError(f"找不到输入文件: {p}")
    ext = p.suffix.lower()
    if ext in [".txt", ".md"]:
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
            raise ValueError("PDF 似乎是扫描件，无法直接提取文字。请先 OCR 或换可复制文本的文件。")
        return text
    raise ValueError(f"暂不支持的文件类型: {ext}（支持 .txt/.md/.docx/.pdf）")

def _clip(s: str, max_len: int) -> str:
    if not isinstance(s, str):
        return s
    return s if len(s) <= max_len else s[:max_len]

def _qc_autofix(deck: SlideDeck) -> SlideDeck:
    """轻量本地质检兜底 保证渲染稳定"""
    for idx, s in enumerate(deck.slides):
        if getattr(s, "title", None):
            s.title = _clip(s.title, 15)
        blt = getattr(s, "bullets", None) or []
        blt = blt[:8]
        blt = [_clip(str(x), 20) for x in blt]
        s.bullets = blt
        is_cover = idx == 0
        is_last = idx == len(deck.slides) - 1
        if not is_cover and not is_last:
            if not getattr(s, "notes", None):
                s.notes = "；".join([f"要点{j+1}：{x}" for j, x in enumerate(s.bullets)]) or "本页口播说明"
        if not getattr(s, "visual_suggestion", None):
            if getattr(s, "chart", None):
                try:
                    ctype = s.chart.type if hasattr(s.chart, "type") else s.chart.get("type")
                except Exception:
                    ctype = "column"
                s.visual_suggestion = f"结合{ctype}图展示关键维度对比"
            elif getattr(s, "table", None):
                s.visual_suggestion = "用两列表格展示关键指标对比"
            else:
                s.visual_suggestion = "条列式信息为主 如有指标可增补简短表格"
    return deck

# ===== Canva 集成开始 =====

def _b64(s: str) -> str:
    return base64.b64encode(s.encode("utf-8")).decode("utf-8")

def _get_canva_token() -> str:
    token = os.getenv("CANVA_ACCESS_TOKEN")
    if not token:
        raise RuntimeError("缺少 CANVA_ACCESS_TOKEN。可在 .env 中配置或通过环境变量导入。")
    return token

def _canva_import_file(pptx_path: Path, title: str, access_token: str) -> str:
    url = "https://api.canva.com/rest/v1/imports"
    headers = {
        "Authorization": f"Bearer {access_token}",
        "Content-Type": "application/octet-stream",
        "Import-Metadata": json.dumps({
            "title_base64": _b64(title),
            "mime_type": "application/vnd.openxmlformats-officedocument.presentationml.presentation"
        })
    }
    with open(pptx_path, "rb") as f:
        resp = requests.post(url, headers=headers, data=f, timeout=180)
    resp.raise_for_status()
    data = resp.json()
    return data["job"]["id"]

def _canva_poll_job(job_id: str, access_token: str, timeout_sec: int = 240, interval_sec: int = 3) -> dict:
    url = f"https://api.canva.com/rest/v1/imports/{job_id}"
    headers = {"Authorization": f"Bearer {access_token}"}
    start = time.time()
    while True:
        r = requests.get(url, headers=headers, timeout=30)
        r.raise_for_status()
        job = r.json()["job"]
        status = job["status"]
        if status == "success":
            return job["result"]["designs"][0]["urls"]  # 含 edit_url 与 view_url
        if status == "failed":
            err = job.get("error") or "unknown"
            raise RuntimeError(f"Canva 导入失败: {err}")
        if time.time() - start > timeout_sec:
            raise TimeoutError("Canva 导入轮询超时")
        time.sleep(interval_sec)

def push_to_canva(pptx_path: str, title: str = "未命名演示") -> dict:
    access_token = _get_canva_token()
    p = Path(pptx_path).expanduser().resolve()
    if not p.exists():
        raise FileNotFoundError(f"找不到 PPTX 文件: {p}")
    print("🔸 正在将 PPTX 导入 Canva...")
    job_id = _canva_import_file(p, title, access_token)
    print(f"🔸 导入任务创建成功 job_id={job_id} 正在轮询结果")
    urls = _canva_poll_job(job_id, access_token)
    edit_url = urls.get("edit_url")
    view_url = urls.get("view_url")
    print("🔶 Canva Edit URL:", edit_url)
    print("🔶 Canva View URL:", view_url)
    try:
        webbrowser.open(edit_url)
    except Exception:
        pass
    return urls

# ===== Canva 集成结束 =====

async def run_once(topic: str, audience: str, sections: str,
                   output: str, input_file: str | None,
                   template: str | None, bg: str | None,
                   canva: bool, canva_title: str | None):
    load_dotenv()
    prompts = load_prompts()

    planner = Agent(name="Planner", instructions=prompts["planner"], output_type=SlideDeck)
    writer  = Agent(name="Writer",  instructions=prompts["writer"],  output_type=SlideDeck)

    if input_file:
        user_need = read_input_file(input_file)
        print(f"📂 已读取输入文件: {input_file}")
    else:
        user_need = build_user_need(topic, audience, sections)

    print("🔹 Step 1: Planner...")
    plan_result = await Runner.run(planner, user_need)
    deck = plan_result.final_output_as(SlideDeck)

    print("🔹 Step 2: Writer...")
    write_result = await Runner.run(writer, deck.model_dump_json())
    refined = write_result.final_output_as(SlideDeck)

    refined = _qc_autofix(refined)

    orchestrator_json = None
    if "orchestrator" in prompts:
        print("🔹 Step 3: Orchestrator 质检...")
        orchestrator = Agent(name="Orchestrator", instructions=prompts["orchestrator"], output_type=SlideDeck)
        orch_in = {
            "deck": json.loads(refined.model_dump_json()),
            "render_context": {
                "path": str(Path(output).expanduser()),
                "template_path": str(Path(template).expanduser()) if template else None,
                "bg_image": str(Path(bg).expanduser()) if bg else None
            }
        }
        orch_result = await Runner.run(orchestrator, json.dumps(orch_in, ensure_ascii=False))
        try:
            refined = orch_result.final_output_as(SlideDeck)
        except Exception:
            pass
        orchestrator_json = refined.model_dump_json()

    print("🔹 渲染 PPT...")
    result_path = render_pptx(
        deck=refined,
        path=output,
        template_path=template,
        bg_image=bg,
    )
    print("✅ PPT 已生成:", result_path)

    try:
        out_json = Path(output).with_suffix(".json")
        out_json.write_text(refined.model_dump_json(indent=2, ensure_ascii=False), encoding="utf-8")
        print("📝 已保存最终 SlideDeck JSON:", out_json)
    except Exception:
        pass

    # Canva 导入
    if canva:
        title = canva_title or Path(output).stem
        try:
            push_to_canva(result_path, title=title)
        except Exception as e:
            print(f"⚠️ Canva 导入失败: {e}")

def parse_args():
    p = argparse.ArgumentParser(description="Slide generation agent runner")
    p.add_argument("--topic",     type=str, default="Slide generation agent 的系统设计")
    p.add_argument("--audience",  type=str, default="懂业务的AI产品经理")
    p.add_argument("--sections",  type=str, default="目标, 成本, 评估, 指标, 演示样例, 下一步路线")
    p.add_argument("--output",    type=str, default="output.pptx")
    p.add_argument("--input_file",type=str, default=None, help="输入文件（.txt/.md/.docx/.pdf）")
    p.add_argument("--template",  type=str, default=None, help="PPTX 模板路径（可选）")
    p.add_argument("--bg",        type=str, default=None, help="背景图片路径（可选）")
    # 新增 Canva 参数
    p.add_argument("--canva",     action="store_true", help="将生成的 PPT 导入 Canva 并打开编辑页")
    p.add_argument("--canva_title", type=str, default=None, help="导入 Canva 时的设计标题")
    return p.parse_args()

if __name__ == "__main__":
    args = parse_args()
    asyncio.run(run_once(
        args.topic, args.audience, args.sections,
        args.output, args.input_file, args.template, args.bg,
        args.canva, args.canva_title
    ))
