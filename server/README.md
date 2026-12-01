# Máy chủ kho tài nguyên AutoPPTX

Thay Supabase. Lưu FILE TỔNG Excel, kho avatar (ảnh theo mã RP), ảnh nền và tài khoản
người dùng trên VPS của công ty.

| | |
|---|---|
| VPS | GAM-DC-S04-WEB · `103.153.74.177` (VPS 360, chung với talent.goldenasia.vn) |
| Địa chỉ | `https://tos.goldenasia.vn/` (chuyển sang `/pptx/`) · API `…/pptx/api/…` · `talent.goldenasia.vn/pptx/` cũ chuyển hướng sang đây |
| Dịch vụ | `autopptx-store` (systemd) chạy `127.0.0.1:8780`, nginx chuyển `/pptx/` vào |
| Mã | `/opt/autopptx-server/` |
| Dữ liệu | `/var/lib/autopptx/` — `autopptx.db` (tài khoản, phiên, danh mục file) + `store/{avatars,backgrounds,excel}` |
| Log | `journalctl -u autopptx-store -f` |

## Cách hoạt động

- **Đăng nhập**: email + mật khẩu (băm PBKDF2 trên máy chủ). App nhận một *phiên* (token)
  và chỉ nhớ phiên đó (Windows Credential Manager / macOS Keychain), không nhớ mật khẩu.
  Phiên tự gia hạn khi dùng, hết hạn sau 60 ngày không dùng. Khoá tài khoản / cấp mật
  khẩu tạm / đổi mật khẩu thì các phiên cũ bị huỷ.
- **Vai trò**: `user` (tải FILE TỔNG, avatar, nền; đẩy nền riêng và FILE TỔNG riêng),
  `admin` (thêm đẩy FILE TỔNG cho tất cả, avatar, nền chung, quản lý tài khoản),
  `super_admin` (như admin, không ai khác sửa/xoá được).
- **FILE TỔNG**: một bản *chung* cho mọi người. Tài khoản có thể có bản *riêng* (ưu tiên hơn).
  «Đẩy cho TẤT CẢ» thay bản chung và bỏ hết bản riêng.
- **Avatar**: giữ nguyên cây thư mục theo kênh. Tên file = mã RP, bỏ đuôi `A` / `AA` / `_Ava`
  (`1994HAIRA.jpg` → `1994HAIR`), cùng quy tắc app dùng khi xuất. Ảnh quá lớn được thu nhỏ
  về cạnh dài 1600px. Đẩy lại cả thư mục: ảnh không đổi được bỏ qua (so sha ảnh gốc).
- **Đồng bộ trên app**: lần đầu tải cả kho (~1,8 GB, 4 luồng); lần sau chỉ tải ảnh mới/đổi.
  Ảnh đã có sẵn trên máy (kho Supabase cũ) được nhận luôn, không tải lại.
- **Đối chiếu mã RP** (tab trên trang quản trị): dùng đúng `ExcelSource` + `AvatarIndex` của
  app → mã thiếu ảnh, ảnh không khớp mã nào, mã có nhiều ảnh; tải CSV mã thiếu ảnh.

## Dùng chung với trang chấm điểm thuyết trình

Trang chấm điểm `https://talent.goldenasia.vn/vote/` (dịch vụ `ga360-vote`, mã ở `E:\GOLDEN AI\360 VIEW\deploy`)
cho người chấm đăng nhập bằng **chính tài khoản AutoPPTX**: nó gọi `POST /api/login`, `GET /api/me`,
`POST /api/me/password`, `POST /api/logout` qua `127.0.0.1:8780`. Vì vậy:

- Khoá / xoá tài khoản ở đây thì người đó cũng không chấm điểm được nữa.
- Tài khoản `must_change` (mới, mật khẩu tạm) phải đặt mật khẩu riêng trên trang chấm trước khi chấm.
- Đổi đường dẫn hay cách trả lời của 4 API trên thì phải sửa cả `vote-server.py`.

## Việc thường làm

Cập nhật mã máy chủ (từ thư mục BD, Git Bash):

```bash
bash server/deploy.sh
```

Quên mật khẩu Super Admin (in mật khẩu tạm mới):

```bash
ssh -i ~/.ssh/ga360_deploy root@103.153.74.177 "sudo -u autopptx env AP_DATA=/var/lib/autopptx python3 /opt/autopptx-server/autopptx_server.py set-password EMAIL"
```

Đưa hàng loạt ảnh lên mà không qua trang web (nhanh hơn nhiều khi vài GB):

```bash
python server/bulk_prepare.py avatars "Data avatar" OUT
tar -C OUT -cf - avatars | ssh -i ~/.ssh/ga360_deploy root@103.153.74.177 "mkdir -p /tmp/ap_import && tar -C /tmp/ap_import -xf -"
scp -i ~/.ssh/ga360_deploy OUT/src_map_avatars.json root@103.153.74.177:/tmp/src_map.json
ssh -i ~/.ssh/ga360_deploy root@103.153.74.177 "cp -a /tmp/ap_import/avatars/. /var/lib/autopptx/store/avatars/ && chown -R autopptx:www-data /var/lib/autopptx/store && chown autopptx /tmp/src_map.json && sudo -u autopptx env AP_DATA=/var/lib/autopptx python3 /opt/autopptx-server/autopptx_server.py reindex /tmp/src_map.json && rm -rf /tmp/ap_import /tmp/src_map.json"
```

Sao lưu (DB + kho):

```bash
ssh -i ~/.ssh/ga360_deploy root@103.153.74.177 "sqlite3 /var/lib/autopptx/autopptx.db '.backup /root/autopptx-db-$(date +%F).db' && tar -C /var/lib/autopptx -czf /root/autopptx-store-$(date +%F).tgz store"
```

## Chạy thử trên máy

```bash
AP_DATA=server/data python server/autopptx_server.py create-admin admin@local.test
AP_DATA=server/data python server/autopptx_server.py serve
AUTOPPTX_SERVER=http://127.0.0.1:8780 python AutoPPTX_Studio_V2.py
```

Kiểm tra tự động: `python -m unittest tests.test_store_server` (chạy máy chủ thật trên cổng tạm
và dùng `CloudClient` của app nối vào).

## Tên miền `tos.goldenasia.vn` (từ 01/12/2026)

- DNS `tos.goldenasia.vn` → `103.153.74.177`. Cấu hình nginx: `nginx-tos.conf`, cài thành
  `/etc/nginx/sites-available/autopptx-tos` (+ symlink `sites-enabled`). Khối 443 `include`
  snippet `/etc/nginx/snippets/autopptx-app.conf` (= `nginx-autopptx.conf`, mọi đường `/pptx/…`);
  `/` chuyển sang `/pptx/`, đường khác 404.
- `talent.goldenasia.vn/pptx…` (và tài liệu OAuth `/.well-known/…/pptx`) chỉ còn chuyển hướng
  308 sang tos, giữ nguyên đường dẫn: `nginx-talent-redirect.conf`, cài thành
  `/etc/nginx/snippets/talent-autopptx.conf`. Trang 360 VIEW trên talent không đổi.
  Người dùng phải đăng nhập lại trên tos (cookie theo tên miền); kết nối AI/MCP và khoá API
  phải dùng địa chỉ tos (nhiều client bỏ header `Authorization` khi bị chuyển sang tên miền khác).
- Chứng chỉ Let's Encrypt riêng (`certbot certificates` → `tos.goldenasia.vn`), tự gia hạn bằng
  `certbot.timer`, reload nginx sau khi gia hạn. Cấp lần đầu (đã làm):
  `certbot certonly --nginx -d tos.goldenasia.vn --deploy-hook "systemctl reload nginx"`.
  `setup.sh` dừng nếu chưa có chứng chỉ này.
- `AP_PUBLIC_URL=https://tos.goldenasia.vn/pptx` (OAuth/MCP, link tải). Biến này nhận nhiều địa
  chỉ cách nhau dấu cách nếu sau này cần chạy song song nhiều tên miền: máy chủ chọn địa chỉ
  trùng Host.

## Lưu ý

- `include /etc/nginx/snippets/talent-*.conf;` đã thêm vào `/etc/nginx/sites-available/ga360`
  và vào mẫu `E:\GOLDEN AI\360 VIEW\deploy\nginx-ga360.conf`, để deploy lại trang talent không
  làm mất chuyển hướng `/pptx/` sang tos.
- Dịch vụ bị giới hạn 1,5 CPU / 1,5 GB RAM để không ảnh hưởng trang talent.
