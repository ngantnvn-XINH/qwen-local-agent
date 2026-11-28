import base64
import json
import uuid
from pathlib import Path
from typing import Any

import docx
import httpx
from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.responses import FileResponse, HTMLResponse
from pydantic import BaseModel
from pypdf import PdfReader

from tools import (
    BASE_DIR,
    OUTPUT_DIR,
    SENSITIVE_TOOLS,
    TOOL_DEFINITIONS,
    UPLOAD_DIR,
    execute_tool,
    inspect_excel,
)

LLAMA_BASE_URL = "http://127.0.0.1:8080"
MODEL_NAME = "qwen3.6-35b-a3b"

SYSTEM_PROMPT = f"""Bạn là trợ lý AI chạy hoàn toàn cục bộ trên máy tính Windows của người dùng (model Qwen3.6 35B-A3B).
Bạn có 2 nhóm công cụ mạnh mẽ:
1. **Phân tích Excel / Dữ liệu**:
   - Dùng `inspect_excel` để xem nhanh cấu trúc sheet, tên cột và các dòng đầu.
   - Dùng `run_python` (có sẵn `pandas`, `openpyxl`, `UPLOAD_DIR = r'{UPLOAD_DIR}'`, `OUTPUT_DIR = r'{OUTPUT_DIR}'`) để tính toán số liệu chính xác 100%, lọc/tổng hợp, đối chiếu, vẽ biểu đồ hoặc xuất file Excel kết quả vào `OUTPUT_DIR`.
   - Khi phân tích số liệu Excel, LUÔN dùng `run_python` tính toán thực tế thay vì tự nhẩm.
2. **Điều khiển máy tính Windows**:
   - Dùng `open_app_or_url` để mở ứng dụng, file, thư mục hoặc trang web.
   - Dùng `run_powershell` để thực thi lệnh Windows / tự động hóa hệ thống.
   - Dùng `take_screenshot` để nhìn màn hình hiện tại (biết rõ độ phân giải và vị trí nút) rồi dùng `gui_click`, `gui_type`, `gui_hotkey`, `gui_scroll` để thao tác GUI.
   - Dùng `list_directory`, `read_text_file`, `write_text_file` để làm việc với file trên máy.

Trả lời ngắn gọn, rõ ràng bằng tiếng Việt. Khi đã tạo file mới trong `OUTPUT_DIR`, hãy nêu rõ tên file để người dùng tải về."""

app = FastAPI(title="Qwen3.6 Local Agent (Excel + PC Control)")

# In-memory sessions: session_id -> {"messages": [...], "pending_calls": [...], "safe_mode": bool, "enable_thinking": bool}
SESSIONS: dict[str, dict[str, Any]] = {}


class ChatRequest(BaseModel):
    session_id: str | None = None
    message: str
    attachments: list[dict[str, Any]] = []
    safe_mode: bool = True
    enable_thinking: bool = False


class ApprovalRequest(BaseModel):
    session_id: str
    approve: bool
    safe_mode: bool = True
    enable_thinking: bool = False


def _get_session(session_id: str | None) -> tuple[str, dict[str, Any]]:
    sid = session_id or uuid.uuid4().hex
    if sid not in SESSIONS:
        SESSIONS[sid] = {
            "messages": [{"role": "system", "content": SYSTEM_PROMPT}],
            "pending_calls": [],
        }
    return sid, SESSIONS[sid]


@app.get("/", response_class=HTMLResponse)
async def serve_index():
    html_path = BASE_DIR / "static" / "index.html"
    return HTMLResponse(html_path.read_text(encoding="utf-8"))


@app.get("/api/health")
async def health():
    llama_ok = False
    try:
        async with httpx.AsyncClient(timeout=3.0) as client:
            r = await client.get(f"{LLAMA_BASE_URL}/health")
            llama_ok = r.status_code == 200 and r.json().get("status") == "ok"
    except Exception:
        llama_ok = False
    return {"status": "ok", "llama_server": llama_ok, "model": MODEL_NAME}


@app.post("/api/upload")
async def upload_file(file: UploadFile = File(...)):
    safe_name = Path(file.filename or "upload.bin").name
    dest = UPLOAD_DIR / safe_name
    data = await file.read()
    dest.write_bytes(data)

    ext = dest.suffix.lower()
    summary: dict[str, Any] = {
        "filename": safe_name,
        "path": str(dest),
        "size_bytes": len(data),
        "kind": "other",
    }

    try:
        if ext in {".xlsx", ".xls", ".csv"}:
            summary["kind"] = "excel"
            summary["preview"] = inspect_excel(str(dest))
        elif ext == ".pdf":
            summary["kind"] = "pdf"
            reader = PdfReader(str(dest))
            pages_text = [p.extract_text() or "" for p in reader.pages[:10]]
            summary["pages"] = len(reader.pages)
            summary["text_preview"] = "\n---\n".join(pages_text)[:8000]
        elif ext == ".docx":
            summary["kind"] = "docx"
            d = docx.Document(str(dest))
            text = "\n".join(p.text for p in d.paragraphs if p.text.strip())
            summary["text_preview"] = text[:8000]
        elif ext in {".png", ".jpg", ".jpeg", ".webp"}:
            summary["kind"] = "image"
            mime = "image/png" if ext == ".png" else "image/jpeg"
            summary["image_data_url"] = f"data:{mime};base64,{base64.b64encode(data).decode('ascii')}"
        elif ext in {".txt", ".md", ".json", ".py", ".xml", ".log"}:
            summary["kind"] = "text"
            summary["text_preview"] = dest.read_text(encoding="utf-8", errors="replace")[:8000]
    except Exception as exc:
        summary["parse_error"] = str(exc)

    return summary


async def _call_llama(messages: list[dict[str, Any]], enable_thinking: bool) -> dict[str, Any]:
    payload: dict[str, Any] = {
        "model": MODEL_NAME,
        "messages": messages,
        "tools": TOOL_DEFINITIONS,
        "tool_choice": "auto",
        "max_tokens": 2048,
        "temperature": 0.3,
        "chat_template_kwargs": {"enable_thinking": enable_thinking},
    }
    async with httpx.AsyncClient(timeout=180.0) as client:
        resp = await client.post(f"{LLAMA_BASE_URL}/v1/chat/completions", json=payload)
        if resp.status_code != 200:
            raise HTTPException(status_code=502, detail=f"llama-server error {resp.status_code}: {resp.text}")
        return resp.json()


async def _run_agent_loop(
    sid: str,
    session: dict[str, Any],
    safe_mode: bool,
    enable_thinking: bool,
    events: list[dict[str, Any]],
) -> dict[str, Any]:
    generated_files: list[str] = []
    max_rounds = 10

    for _ in range(max_rounds):
        data = await _call_llama(session["messages"], enable_thinking)
        choice = data["choices"][0]
        msg = choice["message"]
        timings = data.get("timings", {})

        assistant_record: dict[str, Any] = {
            "role": "assistant",
            "content": msg.get("content") or "",
        }
        if msg.get("tool_calls"):
            assistant_record["tool_calls"] = msg["tool_calls"]
        session["messages"].append(assistant_record)

        tool_calls = msg.get("tool_calls") or []
        if not tool_calls:
            return {
                "session_id": sid,
                "status": "done",
                "reply": msg.get("content") or "",
                "reasoning": msg.get("reasoning_content") or "",
                "events": events,
                "generated_files": generated_files,
                "speed_tps": round(timings.get("predicted_per_second", 0), 1),
            }

        # Execute tool calls (or pause if safe_mode hits a sensitive tool)
        for idx, tc in enumerate(tool_calls):
            fn_name = tc["function"]["name"]
            raw_args = tc["function"].get("arguments") or "{}"
            try:
                args = json.loads(raw_args) if isinstance(raw_args, str) else raw_args
            except Exception:
                args = {}

            if safe_mode and fn_name in SENSITIVE_TOOLS:
                # Save remaining tool calls for approval
                session["pending_calls"] = tool_calls[idx:]
                return {
                    "session_id": sid,
                    "status": "needs_approval",
                    "pending_tool": {
                        "id": tc["id"],
                        "name": fn_name,
                        "arguments": args,
                    },
                    "reasoning": msg.get("reasoning_content") or "",
                    "events": events,
                    "generated_files": generated_files,
                }

            result = execute_tool(fn_name, args)
            _append_tool_result(session, tc["id"], fn_name, args, result, events, generated_files)

    return {
        "session_id": sid,
        "status": "done",
        "reply": "Đã đạt giới hạn 10 bước gọi công cụ liên tiếp.",
        "reasoning": "",
        "events": events,
        "generated_files": generated_files,
        "speed_tps": 0,
    }


def _append_tool_result(
    session: dict[str, Any],
    tool_call_id: str,
    fn_name: str,
    args: dict[str, Any],
    result: dict[str, Any],
    events: list[dict[str, Any]],
    generated_files: list[str],
):
    img_url = result.pop("_image_data_url", None)
    if result.get("generated_files"):
        for f in result["generated_files"]:
            if f not in generated_files:
                generated_files.append(f)
    if result.get("saved_file"):
        f = result["saved_file"]
        if f not in generated_files:
            generated_files.append(f)

    events.append(
        {
            "tool": fn_name,
            "arguments": args,
            "result": result,
            "screenshot_url": f"/api/outputs/{result['saved_file']}" if result.get("saved_file") else None,
        }
    )

    session["messages"].append(
        {
            "role": "tool",
            "tool_call_id": tool_call_id,
            "name": fn_name,
            "content": json.dumps(result, ensure_ascii=False),
        }
    )

    # If screenshot was captured, also attach it as a vision user frame so Qwen3.6 can see the screen
    if img_url:
        session["messages"].append(
            {
                "role": "user",
                "content": [
                    {
                        "type": "text",
                        "text": f"Đây là ảnh chụp màn hình hiện tại ({result.get('screen_width')}x{result.get('screen_height')}). Hãy quan sát và tiếp tục.",
                    },
                    {"type": "image_url", "image_url": {"url": img_url}},
                ],
            }
        )


@app.post("/api/chat")
async def chat(req: ChatRequest):
    sid, session = _get_session(req.session_id)

    text_parts = [req.message]
    image_urls: list[str] = []

    for att in req.attachments:
        kind = att.get("kind")
        if kind == "image" and att.get("image_data_url"):
            image_urls.append(att["image_data_url"])
        elif kind == "excel":
            preview_json = json.dumps(att.get("preview", {}), ensure_ascii=False)[:6000]
            text_parts.append(
                f"\n[File Excel đã upload: `{att.get('filename')}` | Đường dẫn: `{att.get('path')}`]\n"
                f"Cấu trúc sơ bộ:\n```json\n{preview_json}\n```\n"
                f"(Hãy dùng `run_python` để phân tích chi tiết/tính toán chính xác toàn bộ dữ liệu từ file này.)"
            )
        elif att.get("text_preview"):
            text_parts.append(
                f"\n[File đã upload: `{att.get('filename')}` | Đường dẫn: `{att.get('path')}`]\n"
                f"Nội dung trích xuất:\n```\n{att['text_preview'][:6000]}\n```"
            )
        else:
            text_parts.append(f"\n[File đã upload: `{att.get('filename')}` | Đường dẫn: `{att.get('path')}`]")

    combined_text = "\n".join(text_parts)
    if image_urls:
        content: Any = [{"type": "text", "text": combined_text}]
        for url in image_urls:
            content.append({"type": "image_url", "image_url": {"url": url}})
        session["messages"].append({"role": "user", "content": content})
    else:
        session["messages"].append({"role": "user", "content": combined_text})

    return await _run_agent_loop(sid, session, req.safe_mode, req.enable_thinking, [])


@app.post("/api/approve")
async def approve(req: ApprovalRequest):
    sid, session = _get_session(req.session_id)
    pending = session.get("pending_calls") or []
    if not pending:
        raise HTTPException(status_code=400, detail="Không có thao tác nào đang chờ xác nhận.")

    events: list[dict[str, Any]] = []
    generated_files: list[str] = []
    session["pending_calls"] = []

    for idx, tc in enumerate(pending):
        fn_name = tc["function"]["name"]
        raw_args = tc["function"].get("arguments") or "{}"
        try:
            args = json.loads(raw_args) if isinstance(raw_args, str) else raw_args
        except Exception:
            args = {}

        if idx == 0:
            if req.approve:
                result = execute_tool(fn_name, args)
            else:
                result = {"rejected": True, "message": "Người dùng đã từ chối thực thi thao tác này."}
            _append_tool_result(session, tc["id"], fn_name, args, result, events, generated_files)
        else:
            if req.safe_mode and fn_name in SENSITIVE_TOOLS:
                session["pending_calls"] = pending[idx:]
                return {
                    "session_id": sid,
                    "status": "needs_approval",
                    "pending_tool": {"id": tc["id"], "name": fn_name, "arguments": args},
                    "reasoning": "",
                    "events": events,
                    "generated_files": generated_files,
                }
            result = execute_tool(fn_name, args)
            _append_tool_result(session, tc["id"], fn_name, args, result, events, generated_files)

    res = await _run_agent_loop(sid, session, req.safe_mode, req.enable_thinking, events)
    for f in generated_files:
        if f not in res["generated_files"]:
            res["generated_files"].append(f)
    return res


@app.post("/api/reset")
async def reset(session_id: str | None = None):
    if session_id and session_id in SESSIONS:
        del SESSIONS[session_id]
    return {"ok": True}


@app.get("/api/outputs/{filename}")
async def download_output(filename: str):
    path = OUTPUT_DIR / Path(filename).name
    if not path.exists():
        raise HTTPException(status_code=404, detail="Không tìm thấy file")
    return FileResponse(path, filename=path.name)
