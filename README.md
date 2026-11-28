# Qwen3.6 Local Agent (Excel Analysis + Windows PC Control)

Giao diện Web Chat cục bộ kết nối tới `llama-server` (`Qwen3.6 35B-A3B` chạy trên Vulkan GPU), bổ sung 2 nhóm năng lực cốt lõi:

1. **Upload & Phân tích Excel / Tài liệu**:
   - Hỗ trợ upload `.xlsx`, `.xls`, `.csv`, `.docx`, `.pdf`, `.txt`, và ảnh (`.png`/`.jpg`).
   - Tự động đọc cấu trúc sheet/cột và cho phép model chạy **Python (`pandas`/`openpyxl`)** tính toán số liệu chính xác, xuất file Excel kết quả tải về trực tiếp trên giao diện.
2. **Điều khiển máy tính Windows**:
   - Chạy lệnh PowerShell, mở ứng dụng/URL, chụp màn hình để model Vision quan sát, click chuột, gõ văn bản tiếng Việt có dấu (qua clipboard), bấm tổ hợp phím tắt và quản lý file.
   - Tích hợp **Chế độ An toàn (Safe Mode)**: mặc định hỏi xác nhận trước khi thực thi mọi thao tác điều khiển máy tính (có nút bật/tắt trên thanh tiêu đề).

## Cài đặt & Chạy

```powershell
python -m venv .venv
.\.venv\Scripts\pip.exe install -r requirements.txt
.\.venv\Scripts\python.exe -m uvicorn app:app --host 127.0.0.1 --port 8090
```

Hoặc chạy nhanh cả `llama-server` + Web UI bằng:

```powershell
powershell -ExecutionPolicy Bypass -File .\start-all.ps1
```

Mở trình duyệt tại: `http://127.0.0.1:8090`
