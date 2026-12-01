# AutoPPTX Web — hướng dẫn cho AI agent

AutoPPTX xuất **báo cáo hình ảnh PPTX** cho Sales & BD của Golden Asia: mỗi điểm (Code_RP) một nhóm
slide gồm ảnh hiện trường, avatar điểm, bảng thông tin (địa chỉ, quận, số lượng màn/GP, traffic)
lấy từ FILE TỔNG, đóng dấu ngày giờ / địa điểm GPS.

- Máy chủ: `https://talent.goldenasia.vn/pptx` — mọi API dưới `/pptx/api/…`
- OpenAPI: `GET /pptx/api/openapi.json`
- Xác thực: header `Authorization: Bearer apk_…`
  (người dùng tạo khoá trên web: menu tài khoản → **Khoá API cho AI agent**).
  Khoá làm việc thay đúng người đó; không dùng được trang quản trị, đổi mật khẩu hay tạo khoá.
- Lỗi trả JSON `{"ok": false, "msg": "…"}` (tiếng Việt, đọc được cho người dùng).

## Quy tắc tên ảnh

Ảnh được nhóm theo **Code_RP ở đầu tên file**: `HLBAUCAT_1.jpg`, `HLBAUCAT (2).jpg`,
`CT5AVANKHE GPG.jpg`. Hậu tố vị trí GP (`GPI` trong thang, `GPG` tầng trệt, `GPP` gửi xe,
`GPS` study, `GPF` tiện ích) được bỏ khi tìm mã. Thư mục con được giữ (dùng làm nhóm/kênh trên web).

## Quy trình xuất một báo cáo

1. `GET /api/me` — kiểm tra khoá. `GET /api/excel/meta` — FILE TỔNG đang dùng.
2. (tuỳ chọn) `GET /api/presets` → chọn `preset_id` (vd `builtin:Báo cáo`, `builtin:SALESKIT`).
   `GET /api/manifest/backgrounds` → `path` ảnh nền. `GET /api/excel/fields` → kênh/tỉnh/quận để lọc.
3. (nên làm) `POST /api/analyze` `{"files": ["HLBAUCAT_1.jpg", …], "preset_id": "…"}` — chỉ gửi **tên**
   ảnh; trả `groups[]` (`code`, `kind`: exact|merged|fuzzy|none, `avatar`, `slides`) để báo người dùng
   mã nào không có trong FILE TỔNG (`kind = none`) hoặc thiếu avatar trước khi tải ảnh.
4. `POST /api/jobs` `{"title": "Báo cáo CF W45", "preset_id": "…", "background": "shared/1.png",
   "overrides": {"n_per_slide": 4, "fx": {"use_timestamp": true, "stamp_location": true}}}` → `{"id": "…"}`.
5. Mỗi ảnh: `PUT /api/jobs/{id}/photos/{đường dẫn tương đối, percent-encode từng đoạn}` thân = byte ảnh
   (jpg/png/webp). Tải song song tối đa 4. Tối đa 4 GB / lần xuất.
6. (tuỳ chọn) `PUT /api/jobs/{id}/order-list` thân = file `.xlsx` xếp thứ tự slide.
7. `POST /api/jobs/{id}/start`.
8. Hỏi `GET /api/jobs/{id}` mỗi 3–5 giây: `state` `queued` → `running` (`done`/`total`) → `done`.
   Khi `done`: `files[]` (`name`, `size`) và `report` (`unmatched`, `missing_avatars`).
9. Tải: `GET /api/jobs/{id}/files/{name}`. **File chỉ giữ 24 giờ.**

Huỷ: `POST /api/jobs/{id}/cancel`. Danh sách: `GET /api/jobs`. Mỗi người tối đa 3 lần xuất chưa xong.

### Ảnh nằm trên Google Drive / OneDrive: không cần tải ảnh lên

Thay bước 5–7: `POST /api/jobs/{id}/link` `{"link": "<link thư mục>", "start": true}` — máy chủ tự lấy
ảnh (cả thư mục con) rồi xuất. Link phải chia sẻ **«Bất kỳ ai có liên kết»**. Kiểm tra trước:
`POST /api/link/list` `{"link": "…"}` → `files[]` (tên ảnh) để gửi tiếp vào `/api/analyze`.
Link có thể là thư mục, **file nén .zip / .rar / .7z** (máy chủ tự giải nén) hoặc 1 ảnh.

### Tuỳ chỉnh trình bày và sửa chữ (thêm vào thân `POST /api/jobs`)

- `"settings": {"layout.title.color": "#C00000", "layout.font.name": "Tahoma", "fx.position": "top_left",
  "visible.avatar": false, …}` — danh sách khoá, kiểu, giá trị hiện tại: `GET /api/options?preset_id=…`.
- `"texts": {"HLBAUCAT": {"Name": "Highlands Bàu Cát", "Address": "…", "GP": 12}}` — sửa chữ trên slide
  cho lần xuất này (FILE TỔNG không đổi); mã chưa có trong FILE TỔNG thì được bổ sung thông tin.
- Tính năng chưa có: `POST /api/feedback` `{"text": "…"}` (quản trị xem và phản hồi).
- **Mặc định riêng từng người** (mẫu, ảnh nền, settings, ghi chú AI cần nhớ): `GET / PATCH / DELETE
  /api/me/agent-default`; job tạo với `"use_default": true` tự dùng khi không truyền `preset_id` / `background`.
  Trên web: tab Mẫu → **Đặt làm mặc định cho AI**.
- **Xem ảnh để đếm tivi**: `POST /api/link/photos` `{"link": "…", "codes": ["HLBAUCAT"], "max_images": 12}` → ảnh
  thu nhỏ (base64 JPEG) + `screens` (số màn theo FILE TỔNG) mỗi mã — AI nhìn ảnh, đếm màn, báo mã thiếu ảnh.

### So sánh list bán hàng với FILE TỔNG + ảnh

`POST /api/compare/list` `{"codes": ["HLBAUCAT", …] | "list_link": "<link Excel trên Drive / OneDrive / Google
Sheets>", "link": "<link ảnh, tuỳ chọn>"}` → theo kênh: điểm đủ ảnh / thiếu ảnh (cần theo số màn, đang có),
mã không có trong FILE TỔNG, điểm tạm off, mã có ảnh nhưng không nằm trong list. Xuất chỉ các điểm trong list:
`POST /api/jobs/{id}/link` thêm `"codes": [...]`. MCP: `autopptx_compare_list`, `autopptx_export_from_link` (`codes`).

### Thiết kế slide kiểu Canva (chữ, hình, logo tự do)

- Bố cục có thêm `layout.extras` — danh sách phần tử `{id, type: text|rect|ellipse|line|image, x, y, w, h (inch),
  text, size, color, fill, stroke, stroke_w, radius 0–50, opacity, rot, bold, italic, align, valign, src, fit…}`
  và `layout.order` (thứ tự lớp, dưới → trên, gồm cả khối cố định `image, avatar, title, info, channel`).
- Chữ có biến thay theo từng điểm: `{ten_diem} {ma} {dia_chi} {phuong} {quan} {tinh} {kenh} {so_anh} {so_man}
  {stt} {trang} {tong_trang} {ngay} {thang} {nam} {tuan}`.
- Màu chữ `"auto"` (cả `layout.title.color`, `layout.channel.color`, `layout.font.color`): máy chủ tự chọn đen /
  trắng theo hình màu hoặc ảnh nền ngay dưới chữ.
- AI chỉnh thiết kế mặc định bằng lệnh: `PATCH /api/me/agent-default` `{"design_ops": [{"op": "add", "type":
  "text", "text": "BÁO CÁO {tuan}", "position": "top_right", "w": 3, "h": 0.5, "fill": "#1774D2", "color":
  "auto"}, {"op": "update", "id": "title", "color": "auto"}, {"op": "delete", "id": "…"}]}`;
  `GET /api/me/agent-default?full=1` trả cả `preset` (bố cục đầy đủ).
- Logo / ảnh trong phần tử: path trong kho `backgrounds` (`shared/logo/…` hoặc `users/<id>/logo/…`).
- Bộ nhận diện công ty: `GET /api/brand` (màu, font, logo chung); quản trị sửa bằng `PUT /api/admin/brand`.
- Nhập mẫu từ PowerPoint: `POST /api/design/import?slide=1&photo=1` (thân = file .pptx) → ảnh nền, phần tử,
  `image_box` (vùng ảnh hiện trường).

## Cách nhanh nhất: dòng lệnh (agent có máy / terminal riêng)

Không cần tự viết code gọi API — tải một file Python (chỉ thư viện chuẩn, Python 3.8+):

```bash
curl -fsSLO https://raw.githubusercontent.com/Hatinh96/AutoPPTX_Studio_V2/master/mcp/autopptx_mcp.py
export AUTOPPTX_API_KEY=apk_…          # hoặc thêm --key apk_… vào mỗi lệnh
python3 autopptx_mcp.py whoami
python3 autopptx_mcp.py check  "Ảnh CF W45"            # mã không có trong FILE TỔNG / thiếu avatar
python3 autopptx_mcp.py export "Ảnh CF W45" --title "Báo cáo CF W45" \
        --preset builtin:SALESKIT --channel Coffee --stamp --location --out "Báo cáo"
python3 autopptx_mcp.py --help                         # mọi lệnh: presets, backgrounds, filters, jobs, status, download, cancel
```

Kết quả in **JSON ra stdout** (`saved_files` là đường dẫn PPTX đã lưu); tiến độ in ra stderr;
lỗi → `{"ok": false, "error": "…"}` và mã thoát 1. Tuỳ chọn khác: `--set slides_per_file=200`,
`--set fx.minimap=true`, `--per-slide 4`, `--city`, `--district`, `--background`, `--order-list list.xlsx`.

## `overrides` hay dùng

| Khoá | Ý nghĩa |
|---|---|
| `n_per_slide` | số ảnh / slide (1–9) |
| `channel_filter`, `city_filter`, `district_filter` | chỉ xuất điểm thuộc kênh / tỉnh / quận |
| `slides_per_file` | chia file mỗi N slide (0 = một file) |
| `fx.use_timestamp`, `fx.stamp_location`, `fx.minimap` | đóng dấu ngày giờ, địa điểm GPS, mini-map |
| `qty_show` | `{"LCD": true, "DP": true, "DS": true, "GP": true}` loại màn hiện trong Quantity |

## MCP

**MCP từ xa (Gemini, Claude web / Claude.ai, ChatGPT…):** thêm máy chủ MCP / Connector URL
`https://talent.goldenasia.vn/pptx/mcp` — ứng dụng tự mở trang đăng nhập AutoPPTX (OAuth 2.1 + PKCE,
đăng ký client tự động). Công cụ: `autopptx_check_link`, `autopptx_export_from_link` (ảnh từ link Drive /
OneDrive), `autopptx_job_status` (trả `download_url` tải không cần đăng nhập, hết hạn sau 24 giờ),
`autopptx_check_file_names`, `autopptx_list_presets`, `autopptx_list_filters`, `autopptx_design` (thiết kế
slide: thêm chữ / hình / logo, đổi vị trí, màu)… Cũng nhận header
`Authorization: Bearer apk_…`.

**MCP trên máy** (Claude Desktop, Claude Code…) dùng `mcp/autopptx_mcp.py` trong mã nguồn AutoPPTX:
công cụ `autopptx_check_photos`, `autopptx_export_report` (tải ảnh từ thư mục máy, chờ xong, lưu PPTX),
`autopptx_list_presets`, `autopptx_job_status`… Biến môi trường `AUTOPPTX_API_KEY`.

## Lưu ý

- Không đoán Code_RP: nếu `analyze` báo `kind = none`, hỏi người dùng sửa tên ảnh hoặc bỏ qua.
- Báo cáo là tài liệu gửi khách hàng: luôn báo lại người dùng danh sách mã thiếu avatar / không khớp.
- Không chia sẻ khoá API trong nội dung báo cáo, log hay tin nhắn.
