import base64
import io
import json
import os
import subprocess
import sys
import time
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd
import pyautogui
from PIL import ImageGrab

# Safety settings for pyautogui
pyautogui.FAILSAFE = True
pyautogui.PAUSE = 0.15

BASE_DIR = Path(__file__).resolve().parent
UPLOAD_DIR = BASE_DIR / "uploads"
OUTPUT_DIR = BASE_DIR / "outputs"
UPLOAD_DIR.mkdir(exist_ok=True)
OUTPUT_DIR.mkdir(exist_ok=True)

# Tools that modify system state / control the PC (require confirmation in Safe Mode)
SENSITIVE_TOOLS = {
    "run_powershell",
    "open_app_or_url",
    "gui_click",
    "gui_type",
    "gui_hotkey",
    "gui_scroll",
    "write_text_file",
}

TOOL_DEFINITIONS: list[dict[str, Any]] = [
    {
        "type": "function",
        "function": {
            "name": "inspect_excel",
            "description": "Đọc cấu trúc file Excel (.xlsx/.xls) hoặc CSV: liệt kê tất cả các sheet, số dòng/cột, tên cột và 15 dòng mẫu đầu tiên.",
            "parameters": {
                "type": "object",
                "properties": {
                    "file_path": {
                        "type": "string",
                        "description": "Đường dẫn đầy đủ hoặc tên file trong thư mục uploads",
                    },
                    "sheet_name": {
                        "type": "string",
                        "description": "Tùy chọn: tên sheet cụ thể cần đọc sâu hơn (tối đa 50 dòng)",
                    },
                },
                "required": ["file_path"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "run_python",
            "description": (
                "Chạy mã Python (có sẵn pandas, openpyxl, json, os) để phân tích dữ liệu Excel/CSV chính xác, "
                "tính tổng, đối chiếu, lọc dữ liệu hoặc xuất file kết quả (.xlsx, .csv) vào thư mục OUTPUT_DIR. "
                "Biến UPLOAD_DIR và OUTPUT_DIR đã được định nghĩa sẵn trong môi trường."
            ),
            "parameters": {
                "type": "object",
                "properties": {
                    "code": {
                        "type": "string",
                        "description": "Mã nguồn Python cần chạy. In kết quả bằng print() và lưu file xuất vào OUTPUT_DIR.",
                    }
                },
                "required": ["code"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "run_powershell",
            "description": "Chạy một lệnh PowerShell trên Windows để điều khiển máy tính, kiểm tra hệ thống, quản lý file/thư mục hoặc mở ứng dụng.",
            "parameters": {
                "type": "object",
                "properties": {
                    "command": {
                        "type": "string",
                        "description": "Lệnh PowerShell cần thực thi",
                    }
                },
                "required": ["command"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "open_app_or_url",
            "description": "Mở một ứng dụng Windows (vd: notepad, calc, excel, chrome), mở file, thư mục hoặc mở một đường dẫn URL trên trình duyệt.",
            "parameters": {
                "type": "object",
                "properties": {
                    "target": {
                        "type": "string",
                        "description": "Tên ứng dụng, đường dẫn file/thư mục, hoặc URL (vd: https://google.com)",
                    }
                },
                "required": ["target"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "take_screenshot",
            "description": "Chụp ảnh màn hình hiện tại của máy tính để quan sát giao diện và xác định tọa độ (x, y) trước khi click hoặc gõ phím.",
            "parameters": {
                "type": "object",
                "properties": {},
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "gui_click",
            "description": "Di chuyển chuột đến tọa độ (x, y) trên màn hình và bấm chuột.",
            "parameters": {
                "type": "object",
                "properties": {
                    "x": {"type": "integer", "description": "Tọa độ X (pixel)"},
                    "y": {"type": "integer", "description": "Tọa độ Y (pixel)"},
                    "button": {
                        "type": "string",
                        "enum": ["left", "right", "middle"],
                        "description": "Nút chuột (mặc định: left)",
                    },
                    "clicks": {
                        "type": "integer",
                        "description": "Số lần bấm (1 = click đơn, 2 = double-click)",
                    },
                },
                "required": ["x", "y"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "gui_type",
            "description": "Gõ văn bản (hỗ trợ đầy đủ tiếng Việt có dấu qua clipboard) vào ô đang được focus trên màn hình.",
            "parameters": {
                "type": "object",
                "properties": {
                    "text": {"type": "string", "description": "Nội dung văn bản cần gõ"},
                    "press_enter": {
                        "type": "boolean",
                        "description": "Có bấm Enter sau khi gõ xong không (mặc định: false)",
                    },
                },
                "required": ["text"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "gui_hotkey",
            "description": "Bấm tổ hợp phím tắt Windows, ví dụ ['ctrl', 'c'], ['ctrl', 's'], ['alt', 'tab'], ['win', 'd'].",
            "parameters": {
                "type": "object",
                "properties": {
                    "keys": {
                        "type": "array",
                        "items": {"type": "string"},
                        "description": "Danh sách phím cần bấm cùng lúc",
                    }
                },
                "required": ["keys"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "gui_scroll",
            "description": "Cuộn chuột lên (số dương) hoặc xuống (số âm).",
            "parameters": {
                "type": "object",
                "properties": {
                    "clicks": {
                        "type": "integer",
                        "description": "Số nấc cuộn (dương = lên, âm = xuống, vd: -500 hoặc 500)",
                    }
                },
                "required": ["clicks"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "list_directory",
            "description": "Liệt kê danh sách file và thư mục con trong một đường dẫn trên máy tính.",
            "parameters": {
                "type": "object",
                "properties": {
                    "path": {"type": "string", "description": "Đường dẫn thư mục"}
                },
                "required": ["path"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "read_text_file",
            "description": "Đọc nội dung file văn bản/code/JSON/CSV trên máy tính.",
            "parameters": {
                "type": "object",
                "properties": {
                    "path": {"type": "string", "description": "Đường dẫn file"},
                    "max_chars": {
                        "type": "integer",
                        "description": "Số ký tự tối đa cần đọc (mặc định 12000)",
                    },
                },
                "required": ["path"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "write_text_file",
            "description": "Tạo mới hoặc ghi đè nội dung một file văn bản/code trên máy tính.",
            "parameters": {
                "type": "object",
                "properties": {
                    "path": {"type": "string", "description": "Đường dẫn file cần ghi"},
                    "content": {"type": "string", "description": "Nội dung cần ghi"},
                },
                "required": ["path", "content"],
            },
        },
    },
]


def _resolve_file(file_path: str) -> Path:
    p = Path(file_path)
    if p.exists():
        return p
    cand = UPLOAD_DIR / file_path
    if cand.exists():
        return cand
    cand2 = OUTPUT_DIR / file_path
    if cand2.exists():
        return cand2
    return p


def inspect_excel(file_path: str, sheet_name: str | None = None) -> dict[str, Any]:
    path = _resolve_file(file_path)
    if not path.exists():
        return {"error": f"Không tìm thấy file: {file_path}"}

    ext = path.suffix.lower()
    if ext == ".csv":
        df = pd.read_csv(path, nrows=50)
        total_rows = sum(1 for _ in open(path, encoding="utf-8", errors="ignore")) - 1
        return {
            "file": str(path),
            "type": "csv",
            "total_rows": max(0, total_rows),
            "columns": list(df.columns),
            "preview": df.head(20).fillna("").to_dict(orient="records"),
        }

    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    sheets_info = []
    target_sheets = [sheet_name] if sheet_name and sheet_name in wb.sheetnames else wb.sheetnames
    max_preview = 40 if sheet_name else 15

    for name in target_sheets:
        ws = wb[name]
        rows = []
        row_count = 0
        col_count = 0
        for idx, row in enumerate(ws.iter_rows(values_only=True)):
            row_count += 1
            col_count = max(col_count, len(row))
            if idx < max_preview:
                cleaned = ["" if v is None else str(v) for v in row]
                if any(c != "" for c in cleaned):
                    rows.append({"row": idx + 1, "values": cleaned[:30]})
        sheets_info.append(
            {
                "sheet": name,
                "total_rows": row_count,
                "total_cols": col_count,
                "preview_rows": rows,
            }
        )
    wb.close()
    return {
        "file": str(path),
        "all_sheets": wb.sheetnames,
        "inspected": sheets_info,
    }


def run_python(code: str) -> dict[str, Any]:
    before_files = {p.name: p.stat().st_mtime for p in OUTPUT_DIR.glob("*") if p.is_file()}
    prelude = (
        "import os, json, math\n"
        "from pathlib import Path\n"
        "import pandas as pd\n"
        "import openpyxl\n"
        f"UPLOAD_DIR = Path(r'{UPLOAD_DIR}')\n"
        f"OUTPUT_DIR = Path(r'{OUTPUT_DIR}')\n"
    )
    full_code = prelude + "\n" + code
    try:
        proc = subprocess.run(
            [sys.executable, "-c", full_code],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=60,
            cwd=str(BASE_DIR),
        )
        after_files = {p.name: p.stat().st_mtime for p in OUTPUT_DIR.glob("*") if p.is_file()}
        new_or_updated = [
            name
            for name, mtime in after_files.items()
            if name not in before_files or mtime > before_files[name]
        ]
        return {
            "returncode": proc.returncode,
            "stdout": proc.stdout[:12000],
            "stderr": proc.stderr[:4000],
            "generated_files": new_or_updated,
        }
    except subprocess.TimeoutExpired:
        return {"error": "Mã Python chạy quá thời gian 60 giây."}
    except Exception as exc:
        return {"error": str(exc)}


def run_powershell(command: str) -> dict[str, Any]:
    try:
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-Command", command],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=45,
        )
        return {
            "returncode": proc.returncode,
            "stdout": proc.stdout[:10000],
            "stderr": proc.stderr[:4000],
        }
    except subprocess.TimeoutExpired:
        return {"error": "Lệnh PowerShell quá thời gian 45 giây."}
    except Exception as exc:
        return {"error": str(exc)}


def open_app_or_url(target: str) -> dict[str, Any]:
    try:
        os.startfile(target)  # type: ignore[attr-defined]
        return {"ok": True, "opened": target}
    except Exception:
        try:
            subprocess.Popen(["powershell", "-NoProfile", "-Command", f"Start-Process '{target}'"])
            return {"ok": True, "opened": target}
        except Exception as exc:
            return {"error": str(exc)}


def take_screenshot() -> dict[str, Any]:
    img = ImageGrab.grab()
    width, height = img.size
    fname = f"screenshot_{int(time.time())}.png"
    out_path = OUTPUT_DIR / fname
    img.save(out_path, format="PNG")

    # Resize slightly for vision token efficiency while keeping readability
    preview = img.copy()
    preview.thumbnail((1280, 720))
    buf = io.BytesIO()
    preview.save(buf, format="JPEG", quality=80)
    b64 = base64.b64encode(buf.getvalue()).decode("ascii")
    return {
        "ok": True,
        "screen_width": width,
        "screen_height": height,
        "saved_file": fname,
        "_image_data_url": f"data:image/jpeg;base64,{b64}",
    }


def gui_click(x: int, y: int, button: str = "left", clicks: int = 1) -> dict[str, Any]:
    pyautogui.click(x=x, y=y, clicks=clicks, button=button)
    return {"ok": True, "action": f"Clicked {button} x{clicks} at ({x}, {y})"}


def gui_type(text: str, press_enter: bool = False) -> dict[str, Any]:
    # Use Windows clipboard + Ctrl+V so Vietnamese Unicode characters work reliably
    subprocess.run(
        ["powershell", "-NoProfile", "-Command", "Set-Clipboard -Value $input"],
        input=text,
        text=True,
        encoding="utf-8",
        check=True,
    )
    time.sleep(0.08)
    pyautogui.hotkey("ctrl", "v")
    if press_enter:
        time.sleep(0.05)
        pyautogui.press("enter")
    return {"ok": True, "typed": text, "press_enter": press_enter}


def gui_hotkey(keys: list[str]) -> dict[str, Any]:
    pyautogui.hotkey(*keys)
    return {"ok": True, "hotkey": "+".join(keys)}


def gui_scroll(clicks: int) -> dict[str, Any]:
    pyautogui.scroll(clicks)
    return {"ok": True, "scrolled": clicks}


def list_directory(path: str) -> dict[str, Any]:
    p = Path(path)
    if not p.exists():
        return {"error": f"Không tồn tại đường dẫn: {path}"}
    items = []
    for entry in sorted(p.iterdir(), key=lambda x: (not x.is_dir(), x.name.lower()))[:100]:
        items.append(
            {
                "name": entry.name,
                "type": "dir" if entry.is_dir() else "file",
                "size_bytes": entry.stat().st_size if entry.is_file() else None,
            }
        )
    return {"path": str(p), "count": len(items), "items": items}


def read_text_file(path: str, max_chars: int = 12000) -> dict[str, Any]:
    p = _resolve_file(path)
    if not p.exists():
        return {"error": f"Không tìm thấy file: {path}"}
    content = p.read_text(encoding="utf-8", errors="replace")
    return {
        "path": str(p),
        "length": len(content),
        "truncated": len(content) > max_chars,
        "content": content[:max_chars],
    }


def write_text_file(path: str, content: str) -> dict[str, Any]:
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(content, encoding="utf-8")
    return {"ok": True, "path": str(p), "bytes": len(content.encode("utf-8"))}


def execute_tool(name: str, arguments: dict[str, Any]) -> dict[str, Any]:
    dispatch = {
        "inspect_excel": inspect_excel,
        "run_python": run_python,
        "run_powershell": run_powershell,
        "open_app_or_url": open_app_or_url,
        "take_screenshot": take_screenshot,
        "gui_click": gui_click,
        "gui_type": gui_type,
        "gui_hotkey": gui_hotkey,
        "gui_scroll": gui_scroll,
        "list_directory": list_directory,
        "read_text_file": read_text_file,
        "write_text_file": write_text_file,
    }
    fn = dispatch.get(name)
    if not fn:
        return {"error": f"Công cụ không tồn tại: {name}"}
    try:
        return fn(**arguments)
    except Exception as exc:
        return {"error": f"Lỗi khi chạy {name}: {exc}"}
