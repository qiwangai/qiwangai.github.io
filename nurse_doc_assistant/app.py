from __future__ import annotations

import json
import os
import re
import sys
import time
import uuid
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle


ROOT = Path(__file__).resolve().parent
STATIC_DIR = ROOT / "static"
GENERATED_DIR = ROOT / "generated"
GENERATED_DIR.mkdir(exist_ok=True)


def load_env_file(path: Path) -> None:
    if not path.exists():
        return
    for raw_line in path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        key = key.strip()
        value = value.strip().strip('"').strip("'")
        if key and key not in os.environ:
            os.environ[key] = value


load_env_file(ROOT / ".env")

HOST = os.getenv("HOST", "0.0.0.0" if os.getenv("PORT") else "127.0.0.1")
PORT = int(os.getenv("PORT") or os.getenv("NURSE_DOC_PORT", "8765"))
OPENAI_API_KEY = os.getenv("OPENAI_API_KEY", "")
OPENAI_MODEL = os.getenv("OPENAI_MODEL", "gpt-4.1-mini")
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "")
GEMINI_MODEL = os.getenv("GEMINI_MODEL", "gemini-3.5-flash")

SESSIONS: dict[str, dict[str, Any]] = {}


DOCUMENT_TYPES = {
    "护理计划": ["护理计划", "计划", "护理措施", "目标"],
    "护理总结": ["护理总结", "总结", "月度", "季度", "年度"],
    "质控整改报告": ["质控", "整改", "问题", "改进", "质量"],
    "交班记录": ["交班", "夜班", "白班", "重点病人"],
    "培训总结": ["培训", "学习", "考核", "带教"],
}


def now_label() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M")


def json_response(handler: BaseHTTPRequestHandler, data: Any, status: int = 200) -> None:
    payload = json.dumps(data, ensure_ascii=False).encode("utf-8")
    handler.send_response(status)
    handler.send_header("Content-Type", "application/json; charset=utf-8")
    handler.send_header("Content-Length", str(len(payload)))
    handler.end_headers()
    handler.wfile.write(payload)


def read_json(handler: BaseHTTPRequestHandler) -> dict[str, Any]:
    length = int(handler.headers.get("Content-Length", "0"))
    raw = handler.rfile.read(length).decode("utf-8") if length else "{}"
    return json.loads(raw or "{}")


def guess_doc_type(text: str) -> str:
    if any(word in text for word in ["总结", "月度", "季度", "年度"]):
        return "护理总结"
    if any(word in text for word in ["计划", "护理措施", "护理目标"]):
        return "护理计划"
    if any(word in text for word in ["交班", "夜班", "白班"]):
        return "交班记录"
    if "整改" in text or "质控整改" in text:
        return "质控整改报告"
    if any(word in text for word in ["培训", "学习", "考核", "带教"]):
        return "培训总结"
    scores: dict[str, int] = {}
    for doc_type, words in DOCUMENT_TYPES.items():
        scores[doc_type] = sum(1 for word in words if word in text)
    return max(scores, key=scores.get) if max(scores.values()) else "护理总结"


def extract_key_numbers(text: str) -> list[str]:
    patterns = [
        r"\d+\s*例",
        r"\d+\s*名",
        r"\d+\s*人",
        r"\d+\s*次",
        r"\d+%",
        r"\d+\.\d+%",
    ]
    found: list[str] = []
    for pattern in patterns:
        found.extend(re.findall(pattern, text))
    return list(dict.fromkeys(found))


def compact_text(messages: list[dict[str, str]]) -> str:
    return "\n".join(m.get("content", "") for m in messages if m.get("role") == "user")


def build_fallback_draft(session: dict[str, Any]) -> dict[str, Any]:
    user_text = compact_text(session["messages"])
    doc_type = guess_doc_type(user_text)
    department = session.get("department", "未选择科室")
    author = session.get("name", "护士")
    numbers = extract_key_numbers(user_text)
    date_text = datetime.now().strftime("%Y年%m月%d日")

    focus = user_text.strip() or "请补充本次文书的背景、重点事件、数据和希望呈现的语气。"
    title = f"{department}{doc_type}"
    numbers_text = "、".join(numbers) if numbers else "待补充"

    if doc_type == "护理计划":
        sections = [
            {
                "title": "一、基本情况",
                "content": f"根据{department}当前护理工作安排，围绕患者安全、围术期观察、基础护理和健康宣教制定本护理计划。已提供信息：{focus}",
                "bullets": [],
            },
            {
                "title": "二、护理目标",
                "content": "确保重点患者得到连续、规范、可追踪的护理服务，降低护理风险，提高患者舒适度和满意度。",
                "bullets": ["病情观察及时完整", "护理措施落实到位", "异常情况及时上报和处理"],
            },
            {
                "title": "三、护理措施",
                "content": "护士应根据患者病情、手术类型和科室制度执行个体化护理。",
                "bullets": ["加强生命体征监测和疼痛评估", "做好管路、皮肤、用药和跌倒风险管理", "完成健康宣教并记录患者反馈"],
            },
            {
                "title": "四、评价与追踪",
                "content": "每班交接重点问题，护士长或责任组长定期追踪计划落实情况。",
                "bullets": [],
            },
        ]
    elif doc_type == "质控整改报告":
        sections = [
            {
                "title": "一、质控概况",
                "content": f"{department}于{date_text}对护理质量相关工作进行梳理。涉及关键数据：{numbers_text}。原始描述：{focus}",
                "bullets": [],
            },
            {
                "title": "二、主要问题",
                "content": "结合现有信息，当前需重点关注记录完整性、流程执行一致性、异常事件闭环和患者安全风险。",
                "bullets": ["部分记录需进一步规范", "重点环节交接需强化", "整改责任和完成时限需明确"],
            },
            {
                "title": "三、原因分析",
                "content": "问题可能与人员培训、制度提醒、班次交接和质控反馈频率有关。",
                "bullets": [],
            },
            {
                "title": "四、整改措施",
                "content": "建立问题清单，明确责任人、完成时限和复查方式。",
                "bullets": ["开展专项培训", "完善交接核查表", "每周抽查并反馈结果"],
            },
        ]
    elif doc_type == "交班记录":
        sections = [
            {
                "title": "一、班次概况",
                "content": f"{department}本班整体运行平稳。重点数据：{numbers_text}。交班要点：{focus}",
                "bullets": [],
            },
            {
                "title": "二、重点患者与风险",
                "content": "请接班人员重点关注生命体征变化、疼痛、出入量、管路固定、用药反应及特殊治疗安排。",
                "bullets": [],
            },
            {
                "title": "三、待完成事项",
                "content": "未完成事项需在接班后优先核对，并在护理记录中形成闭环。",
                "bullets": ["复核医嘱和检查安排", "追踪异常指标", "完成患者及家属沟通记录"],
            },
        ]
    else:
        sections = [
            {
                "title": "一、工作概况",
                "content": f"{department}围绕护理安全、服务质量和流程改进开展相关工作。已提供信息：{focus}",
                "bullets": [],
            },
            {
                "title": "二、主要完成情况",
                "content": f"本阶段重点工作有序推进，相关数据包括：{numbers_text}。",
                "bullets": ["落实日常护理质量检查", "加强重点环节风险防控", "推进问题反馈和持续改进"],
            },
            {
                "title": "三、存在问题",
                "content": "部分细节仍需进一步规范，尤其是记录完整性、人员培训覆盖和整改闭环追踪。",
                "bullets": [],
            },
            {
                "title": "四、下一步计划",
                "content": "继续围绕患者安全和护理质量开展改进，定期复盘问题并形成可追踪记录。",
                "bullets": ["完善科室模板", "开展专项培训", "定期复查整改效果"],
            },
        ]

    return {
        "title": title,
        "doc_type": doc_type,
        "department": department,
        "author": author,
        "date": date_text,
        "summary": f"根据聊天内容生成的{doc_type}草稿，请由护士或护士长审核后使用。",
        "sections": sections,
        "action_items": [
            {"task": "补充缺失数据和患者隐私脱敏信息", "owner": "责任护士", "deadline": "提交前"},
            {"task": "护士长审核文书内容", "owner": "护士长", "deadline": "归档前"},
        ],
        "risks": ["本草稿不能替代临床判断", "涉及患者个人信息时需按医院制度脱敏"],
    }


def parse_json_text(text: str) -> dict[str, Any] | None:
    text = text.strip()
    if text.startswith("```"):
        text = re.sub(r"^```(?:json)?", "", text).strip()
        text = re.sub(r"```$", "", text).strip()
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        return None


def draft_prompt(session: dict[str, Any]) -> tuple[str, str]:
    user_text = compact_text(session["messages"])
    system_prompt = (
        "你是医院护理文书助手。根据护士的聊天内容，生成严谨、可审核、可导出为 Word 的中文护理文书草稿。"
        "不得编造具体患者身份信息。若信息不足，用'待补充'标记。只输出 JSON，不要输出 Markdown。"
    )
    schema_hint = {
        "title": "文书标题",
        "doc_type": "护理计划/护理总结/质控整改报告/交班记录/培训总结",
        "department": session.get("department", ""),
        "author": session.get("name", ""),
        "date": "日期",
        "summary": "一句话摘要",
        "sections": [{"title": "章节标题", "content": "段落内容", "bullets": ["要点"]}],
        "action_items": [{"task": "任务", "owner": "负责人", "deadline": "期限"}],
        "risks": ["注意事项"],
    }
    user_prompt = (
        f"科室：{session.get('department')}\n"
        f"姓名：{session.get('name')}\n"
        f"聊天内容：\n{user_text}\n\n"
        f"请严格按这个 JSON 结构输出：{json.dumps(schema_hint, ensure_ascii=False)}"
    )
    return system_prompt, user_prompt


def gemini_draft(session: dict[str, Any]) -> dict[str, Any] | None:
    if not GEMINI_API_KEY:
        return None

    system_prompt, user_prompt = draft_prompt(session)
    payload = {
        "model": GEMINI_MODEL,
        "messages": [
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt},
        ],
        "temperature": 0.4,
    }

    request = urllib.request.Request(
        "https://generativelanguage.googleapis.com/v1beta/openai/chat/completions",
        data=json.dumps(payload).encode("utf-8"),
        headers={
            "Authorization": f"Bearer {GEMINI_API_KEY}",
            "Content-Type": "application/json",
        },
        method="POST",
    )
    try:
        with urllib.request.urlopen(request, timeout=30) as response:
            data = json.loads(response.read().decode("utf-8"))
    except (urllib.error.URLError, urllib.error.HTTPError, TimeoutError):
        return None

    choices = data.get("choices") or []
    if not choices:
        return None
    message = choices[0].get("message", {})
    text = message.get("content", "")
    return parse_json_text(text)


def openai_draft(session: dict[str, Any]) -> dict[str, Any] | None:
    if not OPENAI_API_KEY:
        return None

    system_prompt, user_prompt = draft_prompt(session)
    payload = {
        "model": OPENAI_MODEL,
        "input": [
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt},
        ],
    }

    request = urllib.request.Request(
        "https://api.openai.com/v1/responses",
        data=json.dumps(payload).encode("utf-8"),
        headers={
            "Authorization": f"Bearer {OPENAI_API_KEY}",
            "Content-Type": "application/json",
        },
        method="POST",
    )
    try:
        with urllib.request.urlopen(request, timeout=30) as response:
            data = json.loads(response.read().decode("utf-8"))
    except (urllib.error.URLError, urllib.error.HTTPError, TimeoutError):
        return None

    text = ""
    for item in data.get("output", []):
        for content in item.get("content", []):
            if content.get("type") in {"output_text", "text"}:
                text += content.get("text", "")
    return parse_json_text(text)


def ai_draft(session: dict[str, Any]) -> tuple[dict[str, Any] | None, str]:
    draft = gemini_draft(session)
    if draft is not None:
        return draft, "Gemini"
    draft = openai_draft(session)
    if draft is not None:
        return draft, "OpenAI"
    return None, "demo"


def build_assistant_message(draft: dict[str, Any], provider: str) -> str:
    if provider != "demo":
        return (
            f"已由 {provider} AI 生成《{draft['title']}》草稿。"
            "你可以继续聊天补充数据、重点事件、整改措施、格式或语气要求，我会基于上下文继续修改；也可以直接导出 Word/PDF。"
        )
    return (
        f"当前没有连接 AI 接口，已用演示规则生成《{draft['title']}》草稿。"
        "正式使用时配置 GEMINI_API_KEY 或 OPENAI_API_KEY 后，就会切换为 AI 对话生成，可以继续追问、扩写、改语气和反复修改；也可以先导出 Word/PDF 体验流程。"
    )


def set_cell_text(cell: Any, text: str, bold: bool = False) -> None:
    cell.text = text
    for paragraph in cell.paragraphs:
        for run in paragraph.runs:
            run.bold = bold
            run.font.name = "SimSun"
            run._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")


def style_docx(document: Document) -> None:
    normal = document.styles["Normal"]
    normal.font.name = "SimSun"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    normal.font.size = Pt(11)


def add_bottom_border(paragraph: Any) -> None:
    p = paragraph._p
    p_pr = p.get_or_add_pPr()
    p_bdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "4F7CAC")
    p_bdr.append(bottom)
    p_pr.append(p_bdr)


def write_docx(draft: dict[str, Any], output_path: Path) -> None:
    document = Document()
    style_docx(document)

    title = document.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run(draft.get("title", "护理文书"))
    run.bold = True
    run.font.size = Pt(18)
    run.font.name = "SimHei"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
    add_bottom_border(title)

    meta = document.add_table(rows=2, cols=4)
    meta.style = "Table Grid"
    labels = ["文书类型", "科室", "撰写人", "日期"]
    values = [
        draft.get("doc_type", "待补充"),
        draft.get("department", "待补充"),
        draft.get("author", "待补充"),
        draft.get("date", "待补充"),
    ]
    for idx, label in enumerate(labels):
        set_cell_text(meta.cell(0, idx), label, True)
        set_cell_text(meta.cell(1, idx), values[idx])

    document.add_paragraph()
    summary = document.add_paragraph()
    summary.add_run("摘要：").bold = True
    summary.add_run(draft.get("summary", ""))

    for section in draft.get("sections", []):
        heading = document.add_paragraph()
        heading_run = heading.add_run(section.get("title", ""))
        heading_run.bold = True
        heading_run.font.size = Pt(13)
        heading_run.font.name = "SimHei"
        heading_run._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
        content = section.get("content", "")
        if content:
            document.add_paragraph(content)
        for bullet in section.get("bullets", []):
            document.add_paragraph(str(bullet), style="List Bullet")

    if draft.get("action_items"):
        document.add_paragraph("五、后续行动", style=None).runs[0].bold = True
        table = document.add_table(rows=1, cols=3)
        table.style = "Table Grid"
        for i, label in enumerate(["任务", "负责人", "期限"]):
            set_cell_text(table.cell(0, i), label, True)
        for item in draft["action_items"]:
            row = table.add_row().cells
            set_cell_text(row[0], item.get("task", ""))
            set_cell_text(row[1], item.get("owner", ""))
            set_cell_text(row[2], item.get("deadline", ""))

    if draft.get("risks"):
        document.add_paragraph()
        warning = document.add_paragraph()
        warning.add_run("注意事项：").bold = True
        warning.add_run("；".join(draft["risks"]))

    document.add_paragraph(f"生成时间：{now_label()}")
    document.save(output_path)


def pdf_styles() -> dict[str, ParagraphStyle]:
    pdfmetrics.registerFont(UnicodeCIDFont("STSong-Light"))
    base = getSampleStyleSheet()
    return {
        "title": ParagraphStyle(
            "ChineseTitle",
            parent=base["Title"],
            fontName="STSong-Light",
            fontSize=18,
            leading=24,
            alignment=TA_LEFT,
            spaceAfter=12,
        ),
        "body": ParagraphStyle(
            "ChineseBody",
            parent=base["BodyText"],
            fontName="STSong-Light",
            fontSize=10.5,
            leading=16,
            spaceAfter=8,
        ),
        "heading": ParagraphStyle(
            "ChineseHeading",
            parent=base["Heading2"],
            fontName="STSong-Light",
            fontSize=13,
            leading=18,
            spaceBefore=10,
            spaceAfter=6,
        ),
    }


def write_pdf(draft: dict[str, Any], output_path: Path) -> None:
    styles = pdf_styles()
    doc = SimpleDocTemplate(
        str(output_path),
        pagesize=A4,
        rightMargin=42,
        leftMargin=42,
        topMargin=48,
        bottomMargin=42,
    )
    story: list[Any] = [Paragraph(draft.get("title", "护理文书"), styles["title"])]

    meta = [
        ["文书类型", draft.get("doc_type", "待补充"), "科室", draft.get("department", "待补充")],
        ["撰写人", draft.get("author", "待补充"), "日期", draft.get("date", "待补充")],
    ]
    table = Table(meta, colWidths=[58, 160, 58, 160])
    table.setStyle(
        TableStyle(
            [
                ("FONTNAME", (0, 0), (-1, -1), "STSong-Light"),
                ("FONTSIZE", (0, 0), (-1, -1), 9.5),
                ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#EAF2F8")),
                ("BACKGROUND", (2, 0), (2, -1), colors.HexColor("#EAF2F8")),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#AAB7C4")),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 8),
                ("RIGHTPADDING", (0, 0), (-1, -1), 8),
            ]
        )
    )
    story.extend([table, Spacer(1, 12), Paragraph(f"摘要：{draft.get('summary', '')}", styles["body"])])

    for section in draft.get("sections", []):
        story.append(Paragraph(section.get("title", ""), styles["heading"]))
        if section.get("content"):
            story.append(Paragraph(section.get("content", ""), styles["body"]))
        for bullet in section.get("bullets", []):
            story.append(Paragraph(f"• {bullet}", styles["body"]))

    if draft.get("action_items"):
        story.append(Paragraph("五、后续行动", styles["heading"]))
        rows = [["任务", "负责人", "期限"]]
        for item in draft["action_items"]:
            rows.append([item.get("task", ""), item.get("owner", ""), item.get("deadline", "")])
        action_table = Table(rows, colWidths=[275, 85, 100])
        action_table.setStyle(
            TableStyle(
                [
                    ("FONTNAME", (0, 0), (-1, -1), "STSong-Light"),
                    ("FONTSIZE", (0, 0), (-1, -1), 9),
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#DDEBF7")),
                    ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#AAB7C4")),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 6),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                ]
            )
        )
        story.append(action_table)

    if draft.get("risks"):
        story.append(Spacer(1, 10))
        story.append(Paragraph(f"注意事项：{'；'.join(draft['risks'])}", styles["body"]))
    story.append(Paragraph(f"生成时间：{now_label()}", styles["body"]))
    doc.build(story)


def safe_file_stem(title: str) -> str:
    stem = re.sub(r"[^\w\u4e00-\u9fff-]+", "_", title).strip("_")
    return stem[:48] or "nursing_document"


class NurseDocHandler(BaseHTTPRequestHandler):
    server_version = "NurseDocAssistant/0.1"

    def do_HEAD(self) -> None:
        path = self.path.split("?", 1)[0]
        if path == "/healthz":
            self.send_response(200)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.end_headers()
            return
        if path == "/":
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.end_headers()
            return
        self.send_response(404)
        self.end_headers()

    def do_GET(self) -> None:
        path = self.path.split("?", 1)[0]
        if path == "/healthz":
            json_response(
                self,
                {
                    "ok": True,
                    "gemini_configured": bool(GEMINI_API_KEY),
                    "openai_configured": bool(OPENAI_API_KEY),
                },
            )
            return
        if path == "/":
            self.serve_file(STATIC_DIR / "index.html", "text/html; charset=utf-8")
            return
        if path.startswith("/static/"):
            filename = path.removeprefix("/static/")
            content_type = "text/plain"
            if filename.endswith(".css"):
                content_type = "text/css; charset=utf-8"
            elif filename.endswith(".js"):
                content_type = "application/javascript; charset=utf-8"
            self.serve_file(STATIC_DIR / filename, content_type)
            return
        if path.startswith("/generated/"):
            filename = urllib.parse.unquote(path.removeprefix("/generated/"))
            content_type = "application/octet-stream"
            if filename.endswith(".docx"):
                content_type = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            elif filename.endswith(".pdf"):
                content_type = "application/pdf"
            self.serve_file(GENERATED_DIR / filename, content_type)
            return
        json_response(self, {"error": "Not found"}, 404)

    def do_POST(self) -> None:
        if self.path == "/api/login":
            payload = read_json(self)
            session_id = uuid.uuid4().hex
            SESSIONS[session_id] = {
                "id": session_id,
                "name": payload.get("name") or "护士",
                "department": payload.get("department") or "未选择科室",
                "messages": [],
                "draft": None,
                "created_at": time.time(),
            }
            json_response(self, {"session_id": session_id, "session": SESSIONS[session_id]})
            return

        if self.path == "/api/chat":
            payload = read_json(self)
            session = SESSIONS.get(payload.get("session_id", ""))
            if not session:
                json_response(self, {"error": "会话不存在，请重新登录。"}, 401)
                return
            message = (payload.get("message") or "").strip()
            if not message:
                json_response(self, {"error": "请输入内容。"}, 400)
                return
            session["messages"].append({"role": "user", "content": message})
            draft, provider = ai_draft(session)
            if draft is None:
                draft = build_fallback_draft(session)
            session["draft"] = draft
            assistant_message = build_assistant_message(draft, provider)
            session["messages"].append({"role": "assistant", "content": assistant_message})
            json_response(self, {"message": assistant_message, "draft": draft, "provider": provider, "used_ai": provider != "demo"})
            return

        if self.path == "/api/export":
            payload = read_json(self)
            session = SESSIONS.get(payload.get("session_id", ""))
            if not session or not session.get("draft"):
                json_response(self, {"error": "还没有可导出的草稿。"}, 400)
                return
            draft = session["draft"]
            file_type = payload.get("type", "docx")
            stem = f"{safe_file_stem(draft.get('title', '护理文书'))}_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
            if file_type == "pdf":
                output_path = GENERATED_DIR / f"{stem}.pdf"
                write_pdf(draft, output_path)
            else:
                output_path = GENERATED_DIR / f"{stem}.docx"
                write_docx(draft, output_path)
            json_response(self, {"url": f"/generated/{output_path.name}", "filename": output_path.name})
            return

        json_response(self, {"error": "Not found"}, 404)

    def serve_file(self, path: Path, content_type: str) -> None:
        try:
            resolved = path.resolve()
            if not (str(resolved).startswith(str(STATIC_DIR.resolve())) or str(resolved).startswith(str(GENERATED_DIR.resolve()))):
                raise FileNotFoundError
            data = resolved.read_bytes()
        except FileNotFoundError:
            json_response(self, {"error": "File not found"}, 404)
            return
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def log_message(self, format: str, *args: Any) -> None:
        sys.stderr.write("[%s] %s\n" % (now_label(), format % args))


def main() -> None:
    server = ThreadingHTTPServer((HOST, PORT), NurseDocHandler)
    print(f"护士文书助手已启动：http://{HOST}:{PORT}")
    print("按 Ctrl+C 停止。")
    server.serve_forever()


if __name__ == "__main__":
    main()
