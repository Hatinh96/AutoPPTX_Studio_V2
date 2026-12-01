#!/usr/bin/env bash
# Chạy trên VPS (root). Cài / cập nhật dịch vụ AutoPPTX: kho tài nguyên + xuất PPTX trên web.
# Gọi bởi server/deploy.sh sau khi chép bộ cài vào /tmp/autopptx-server.
set -euo pipefail
SRC=/tmp/autopptx-server
APP=/opt/autopptx-server
DATA=/var/lib/autopptx
SITE=/etc/nginx/sites-available/ga360
VENV=$APP/venv

echo "== 1/6 gói hệ thống + font (đóng dấu ngày giờ lên ảnh cần font có dấu Việt)"
need=()
dpkg -s python3-venv >/dev/null 2>&1 || need+=(python3-venv)
dpkg -s fonts-dejavu-core >/dev/null 2>&1 || need+=(fonts-dejavu-core)
dpkg -s fonts-liberation2 >/dev/null 2>&1 || need+=(fonts-liberation2)
# Giải nén link file .rar/.zip/.7z (AI agent gửi link Drive / OneDrive)
dpkg -s libarchive-tools >/dev/null 2>&1 || need+=(libarchive-tools)
if [ ${#need[@]} -gt 0 ]; then
  DEBIAN_FRONTEND=noninteractive apt-get install -y -qq "${need[@]}" >/dev/null
fi

echo "== 2/6 tài khoản hệ thống + thư mục"
id autopptx >/dev/null 2>&1 || useradd --system --home-dir "$DATA" --shell /usr/sbin/nologin autopptx
install -d -m 755 "$APP" "$APP/autopptx2"
# DB/khóa chỉ autopptx đọc; nginx (www-data) chỉ đọc được store/ và jobs/ để gửi file.
install -d -o autopptx -g www-data -m 0710 "$DATA"
install -d -o autopptx -g www-data -m 2750 "$DATA/store" "$DATA/jobs"
for d in avatars backgrounds excel downloads; do
  install -d -o autopptx -g www-data -m 2750 "$DATA/store/$d"
done

echo "== 3/6 môi trường Python"
[ -x "$VENV/bin/python" ] || python3 -m venv "$VENV"
if ! cmp -s "$SRC/requirements.txt" "$APP/requirements.txt" 2>/dev/null; then
  "$VENV/bin/pip" install -q --disable-pip-version-check -r "$SRC/requirements.txt"
  install -m 644 "$SRC/requirements.txt" "$APP/requirements.txt"
fi

echo "== 4/6 mã nguồn"
# Khởi động lại dịch vụ giết luôn lần xuất PPTX đang chạy (người dùng mất ảnh đã tải lên).
# Chờ hàng đợi trống rồi mới cài + restart; quá hạn thì dừng, không cắt ngang người dùng.
DRAIN_MIN=${AUTOPPTX_DRAIN_MIN:-40}
if [ -f "$DATA/autopptx.db" ]; then
  busy() {
    "$VENV/bin/python" - "$DATA/autopptx.db" <<'PY'
import sqlite3, sys
c = sqlite3.connect(sys.argv[1], timeout=10)
try:
    n = c.execute("SELECT COUNT(*) FROM jobs WHERE state IN ('queued','running')").fetchone()[0]
except sqlite3.OperationalError:
    n = 0
print(n)
PY
  }
  waited=0
  while [ "$(busy)" != "0" ]; do
    if [ "$waited" -ge $((DRAIN_MIN * 60)) ]; then
      echo "!! Vẫn còn lần xuất đang chạy sau ${DRAIN_MIN} phút — KHÔNG cài bản mới để khỏi cắt ngang. Chạy lại deploy sau."
      exit 3
    fi
    [ $((waited % 60)) -eq 0 ] && echo "   chờ $(busy) lần xuất đang chạy/chờ xong… (${waited}s)"
    sleep 10; waited=$((waited + 10))
  done
fi
install -m 644 "$SRC/autopptx_server.py" "$SRC/linkfetch.py" "$SRC/render_job.py" "$SRC/admin.html" "$SRC/report.html" "$SRC/editor.html" "$SRC/agent_api.md" "$APP/"
install -d -m 755 "$APP/static"
install -m 644 "$SRC"/static/* "$APP/static/"
rm -f "$APP"/autopptx2/*.py
install -m 644 "$SRC"/autopptx2/*.py "$APP/autopptx2/"
install -m 644 "$SRC/autopptx-store.service" /etc/systemd/system/autopptx-store.service
"$VENV/bin/python" -m py_compile "$APP/autopptx_server.py" "$APP/linkfetch.py" "$APP/render_job.py"
"$VENV/bin/python" -c "import sys; sys.path.insert(0, '$APP'); import autopptx2.pipeline"
systemctl daemon-reload
systemctl enable autopptx-store >/dev/null 2>&1
systemctl restart autopptx-store
sleep 1
systemctl is-active --quiet autopptx-store || { journalctl -u autopptx-store -n 30 --no-pager; exit 1; }
curl -fsS http://127.0.0.1:8780/api/health >/dev/null

echo "== 5/6 nginx"
# AutoPPTX chạy ở tos.goldenasia.vn; talent.goldenasia.vn/pptx chỉ chuyển hướng sang đó.
# Chứng chỉ tos cấp một lần (đã làm 01/12/2026):
#   certbot certonly --nginx -d tos.goldenasia.vn --deploy-hook "systemctl reload nginx"
TOS=/etc/letsencrypt/live/tos.goldenasia.vn/fullchain.pem
[ -f "$TOS" ] || { echo "!! Chưa có chứng chỉ tos.goldenasia.vn — cấp bằng certbot rồi chạy lại."; exit 4; }
install -m 644 "$SRC/nginx-autopptx.conf" /etc/nginx/snippets/autopptx-app.conf
install -m 644 "$SRC/nginx-talent-redirect.conf" /etc/nginx/snippets/talent-autopptx.conf
install -m 644 "$SRC/nginx-tos.conf" /etc/nginx/sites-available/autopptx-tos
ln -sf /etc/nginx/sites-available/autopptx-tos /etc/nginx/sites-enabled/autopptx-tos
cat > /etc/nginx/conf.d/autopptx-zones.conf <<'EOF'
# AutoPPTX: chậm việc dò mật khẩu (cả văn phòng chung 1 IP nên để rộng tay).
limit_req_zone $binary_remote_addr zone=pptxlogin:1m rate=30r/m;
EOF
if ! grep -q 'snippets/talent-\*.conf' "$SITE"; then
  cp -a "$SITE" "$SITE.bak-$(date +%Y%m%d-%H%M%S)"
  # Chèn vào server{} HTTPS, ngay trước "location / {" cuối cùng của khối đó.
  python3 - "$SITE" <<'PY'
import sys
p = sys.argv[1]
s = open(p, encoding='utf-8').read()
marker = '    location / {\n        try_files $uri $uri/ =404;\n    }\n'
assert s.count(marker) == 1, 'không tìm thấy khối location / trong ga360'
s = s.replace(marker, '    # Ứng dụng khác chạy chung tên miền (vd AutoPPTX /pptx/).\n'
                      '    include /etc/nginx/snippets/talent-*.conf;\n\n' + marker)
open(p, 'w', encoding='utf-8').write(s)
PY
fi
nginx -t
systemctl reload nginx
sleep 2   # reload chạy nền: chờ worker mới nhận cấu hình trước khi kiểm

echo "== 6/6 kiểm tra qua HTTPS"
code=$(curl -s -o /dev/null -w '%{http_code}' https://tos.goldenasia.vn/pptx/api/health)
echo "health: $code"
code=$(curl -s -o /dev/null -w '%{http_code}' https://tos.goldenasia.vn/pptx/)
echo "trang xuất báo cáo: $code"
code=$(curl -s -o /dev/null -w '%{http_code}' https://tos.goldenasia.vn/pptx/admin/)
echo "trang quản trị: $code"
iss=$(curl -s https://tos.goldenasia.vn/.well-known/oauth-authorization-server/pptx | python3 -c 'import json,sys; print(json.load(sys.stdin).get("issuer"))' || true)
echo "OAuth issuer: $iss"
code=$(curl -s -o /dev/null -w '%{http_code} -> %{redirect_url}' https://talent.goldenasia.vn/pptx/admin/)
echo "talent/pptx (phải 308 sang tos): $code"
code=$(curl -s -o /dev/null -w '%{http_code}' https://talent.goldenasia.vn/)
echo "talent home: $code"
code=$(curl -s -o /dev/null -w '%{http_code}' https://tos.goldenasia.vn/pptx-store/excel/shared.xlsx)
echo "store trực tiếp (phải 404): $code"
code=$(curl -s -o /dev/null -w '%{http_code}' https://tos.goldenasia.vn/pptx-jobs/x)
echo "jobs trực tiếp (phải 404): $code"
echo "XONG"
