# AutoPPTX MCP — cho AI agent xuất báo cáo PPTX

## 0. Nhanh nhất: MCP từ xa — Gemini, Claude web, ChatGPT… (không cài gì, không cần khoá)

Thêm máy chủ MCP / Connector với URL **`https://talent.goldenasia.vn/pptx/mcp`**:

- **Gemini**: Cài đặt → Ứng dụng đã kết nối → Thêm máy chủ MCP → dán URL → Tiếp theo → trang AutoPPTX
  hiện ra: nhập email + mật khẩu → **Cho phép**.
- **Claude.ai / Claude Desktop**: Settings → Connectors → Add custom connector → dán URL → Connect.
- **ChatGPT**: Settings → Connectors (Developer mode) → Create → URL trên, xác thực OAuth.

Rồi nhắn AI: *«Kiểm tra rồi xuất báo cáo CF W48 từ link https://drive.google.com/drive/folders/… mẫu SALESKIT,
đóng dấu ngày giờ»*. Thư mục ảnh Google Drive / OneDrive phải chia sẻ **«Bất kỳ ai có liên kết»**; AI trả
link tải PPTX (hết hạn sau 24 giờ). Thu hồi kết nối: web AutoPPTX → menu tài khoản → Khoá API cho AI agent
→ khoá «… (kết nối)» → Thu hồi.

Cách dưới đây (file `autopptx_mcp.py`) dành cho ảnh nằm **trên máy tính** của bạn.

`autopptx_mcp.py` là MCP server (stdio, chỉ cần Python 3.8+, không cài thêm gì) để Claude Desktop,
Claude Code hoặc agent hỗ trợ MCP xuất báo cáo trên AutoPPTX Web bằng **khoá API**.

## 1. Tạo khoá

Web AutoPPTX → menu tài khoản (góc phải) → **Khoá API cho AI agent** → đặt tên → **Tạo khoá** →
sao chép khoá `apk_…` (chỉ hiện một lần). Khoá xuất báo cáo bằng tài khoản của bạn; thu hồi ở cùng chỗ.

## 2. Cấu hình

**Claude Desktop** (`%APPDATA%\Claude\claude_desktop_config.json` / macOS
`~/Library/Application Support/Claude/claude_desktop_config.json`):

```json
{
  "mcpServers": {
    "autopptx": {
      "command": "python",
      "args": ["E:/A/PM FINNAL/GOLDEN TOOL/BD/mcp/autopptx_mcp.py"],
      "env": { "AUTOPPTX_API_KEY": "apk_…" }
    }
  }
}
```

**Claude Code**: `claude mcp add autopptx -e AUTOPPTX_API_KEY=apk_… -- python "<đường dẫn>/autopptx_mcp.py"`

`AUTOPPTX_URL` (tuỳ chọn) mặc định `https://talent.goldenasia.vn/pptx`.

## 3. Công cụ

| Công cụ | Việc |
|---|---|
| `autopptx_whoami` | tài khoản + FILE TỔNG đang dùng |
| `autopptx_list_presets`, `autopptx_list_backgrounds`, `autopptx_list_filters` | mẫu slide, ảnh nền, kênh/tỉnh/quận |
| `autopptx_check_photos` | kiểm tra thư mục ảnh: số slide, mã không có trong FILE TỔNG, mã thiếu avatar (chỉ gửi tên file) |
| `autopptx_export_report` | tải ảnh lên → máy chủ dựng PPTX → lưu file về máy |
| `autopptx_job_status`, `autopptx_list_jobs`, `autopptx_download_job`, `autopptx_cancel_job` | theo dõi / tải / huỷ |

Ví dụ nhờ agent: *«Kiểm tra rồi xuất báo cáo ảnh trong thư mục D:\Ảnh CF W45, mẫu SALESKIT, chỉ kênh
Coffee, đóng dấu ngày giờ và địa điểm»*.

## 4. Dòng lệnh (Muse, ChatGPT Agent, Manus, Codex… — agent có máy/terminal riêng)

Cùng file, có lệnh con thì chạy kiểu dòng lệnh, in JSON ra stdout:

```bash
curl -fsSLO https://raw.githubusercontent.com/Hatinh96/AutoPPTX_Studio_V2/master/mcp/autopptx_mcp.py
export AUTOPPTX_API_KEY=apk_…
python3 autopptx_mcp.py check  "Ảnh CF W45"
python3 autopptx_mcp.py export "Ảnh CF W45" --title "Báo cáo CF W45" --preset builtin:SALESKIT \
        --channel Coffee --stamp --location --out "Báo cáo"
python3 autopptx_mcp.py --help
```

Câu dán cho agent (vd Muse):

> Tải https://raw.githubusercontent.com/Hatinh96/AutoPPTX_Studio_V2/master/mcp/autopptx_mcp.py, đặt
> biến AUTOPPTX_API_KEY = <khoá>. Với thư mục ảnh tôi gửi: chạy `python3 autopptx_mcp.py check <thư mục>`
> và báo tôi mã không có trong FILE TỔNG / thiếu avatar; tôi đồng ý thì chạy
> `export <thư mục> --title "<tên>" --preset builtin:SALESKIT --stamp --location` và gửi tôi file PPTX
> trong `saved_files`. Không đưa khoá vào tin nhắn hay file.

Agent chỉ gọi HTTP: đọc `https://talent.goldenasia.vn/pptx/api/agent` (hướng dẫn) và
`/pptx/api/openapi.json`, gọi API với `Authorization: Bearer apk_…`.
