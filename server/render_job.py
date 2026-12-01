#!/usr/bin/env python3
"""Chạy MỘT lần xuất PPTX trên máy chủ — tiến trình riêng do autopptx_server.py gọi.

    python3 render_job.py JOB_DIR

JOB_DIR chứa job.json (do máy chủ ghi), photos/, có thể có order.xlsx.
Ghi tiến độ vào status.json (atomic); dừng khi thấy file CANCEL.
Kết quả: JOB_DIR/out/*.pptx, *_list_cuahang.xlsx, *_checklist.xlsx
"""
import json
import os
import sys
import threading
import time
import traceback

HERE = os.path.dirname(os.path.abspath(__file__))
for d in (HERE, os.path.dirname(HERE)):
    if os.path.isdir(os.path.join(d, 'autopptx2')) and d not in sys.path:
        sys.path.insert(0, d)


def main(job_dir):
    with open(os.path.join(job_dir, 'job.json'), encoding='utf-8') as f:
        spec = json.load(f)
    status_path = os.path.join(job_dir, 'status.json')
    st = {'state': 'running', 'done': 0, 'total': 0, 'msg': 'Đang đọc FILE TỔNG và ảnh…',
          'log': [], 'started': time.time()}
    lock = threading.Lock()
    last_write = [0.0]

    def write(force=False):
        t = time.time()
        if not force and t - last_write[0] < 0.7:
            return
        last_write[0] = t
        with lock:
            tmp = status_path + '.tmp'
            with open(tmp, 'w', encoding='utf-8') as f:
                json.dump(st, f, ensure_ascii=False)
            # Windows: máy chủ đang đọc status.json thì không ghi đè được — thử lại.
            for i in range(40 if force else 3):
                try:
                    os.replace(tmp, status_path)
                    break
                except PermissionError:
                    time.sleep(0.05)

    def log(msg):
        with lock:
            st['log'] = (st['log'] + [str(msg)])[-40:]
        write()

    cancel = threading.Event()

    def watch_cancel():
        while not cancel.is_set():
            if os.path.exists(os.path.join(job_dir, 'CANCEL')):
                cancel.set()
                return
            time.sleep(0.5)

    threading.Thread(target=watch_cancel, daemon=True).start()
    write(True)
    try:
        from autopptx2 import pipeline as P
        out_dir = os.path.join(job_dir, 'out')
        os.makedirs(out_dir, exist_ok=True)
        name = spec.get('out_name') or 'Report.pptx'
        order = os.path.join(job_dir, 'order.xlsx')
        images = spec.get('output') == 'images'
        photos = os.path.join(job_dir, 'photos')
        parts = split_dirs(photos) if spec.get('split_by_folder') else []
        if len(parts) <= 1:
            parts = [('', photos)]

        def prepare(pdir, out_name):
            return P.prepare(
                excel_path=os.path.join(job_dir, 'excel.xlsx'), photo_dirs=[pdir],
                out_path=os.path.join(out_dir, out_name), preset=spec.get('preset'),
                avatar_dir=spec.get('avatar_dir'), order_list_path=order if os.path.isfile(order) else None,
                bg_image=spec.get('bg_image'), row_overrides=spec.get('row_overrides'))

        files, skipped = [], []
        tot = {'slides': 0, 'groups': 0, 'seconds': 0.0, 'unmatched': [], 'fuzzy': [], 'missing_avatars': []}
        cancelled = False
        stem, ext = os.path.splitext(name)
        for i, (label, pdir) in enumerate(parts, 1):
            if cancel.is_set():
                cancelled = True
                break
            head = f'Plan {i}/{len(parts)} «{label}»: ' if label else ''
            out_name = f'{stem} - {safe_name(label)}{ext}' if label else name
            try:
                prep = prepare(pdir, out_name)
            except ValueError as e:
                if not label:
                    raise
                skipped.append(f'{label}: {e}')
                log(f'Bỏ qua {label}: {e}')
                continue
            if i == 1 or not label:
                st['stats'] = prep.stats
            st['msg'] = head + f"{prep.stats['groups']} nhóm ảnh → khoảng {prep.stats['slides_est']} slide"
            write(True)

            def prog(done, total, head=head, images=images):
                st['done'], st['total'] = done, total
                st['msg'] = head + (f'Đang đóng dấu ảnh {done}/{total}' if images else f'Đang dựng slide {done}/{total}')
                write()

            if images:
                rep, got = stamped_zip(prep, job_dir, out_dir, os.path.splitext(out_name)[0], prog, log, cancel)
                files += got
            else:
                rep, checklist = P.run(prep, prog, log, cancel)
                files += [f for f in rep.files if f and os.path.isfile(f)]
                if checklist and os.path.isfile(checklist):
                    files.append(checklist)
            tot['slides'] += rep.slides
            tot['groups'] += rep.groups
            tot['seconds'] += rep.seconds
            for k in ('unmatched', 'missing_avatars'):
                tot[k] += list(getattr(rep, k))
            tot['fuzzy'] += [list(x) for x in rep.fuzzy]
            if rep.cancelled:
                cancelled = True
                break
        st['files'] = [{'name': os.path.basename(f), 'size': os.path.getsize(f)} for f in files]
        st['report'] = {'slides': tot['slides'], 'groups': tot['groups'], 'seconds': round(tot['seconds'], 1),
                        'unmatched': tot['unmatched'][:500], 'fuzzy': tot['fuzzy'][:500],
                        'missing_avatars': tot['missing_avatars'][:500]}
        if len(parts) > 1:
            st['report']['plans'] = len(parts) - len(skipped)
            st['report']['plans_skipped'] = skipped[:100]
        if cancelled:
            st['state'], st['msg'] = 'cancelled', 'Đã huỷ.'
        elif not files:
            st['state'] = 'failed'
            st['msg'] = 'Không xuất được file nào' + (': ' + '; '.join(skipped[:3]) if skipped else '.')
        else:
            st['state'] = 'done'
            what = f'{tot["slides"]} ảnh đã đóng dấu' if images else f'{tot["slides"]} slide'
            plans = f' · {len(parts) - len(skipped)} file theo plan' if len(parts) > 1 else ''
            st['msg'] = f'Xong: {what}{plans} trong {tot["seconds"]:.0f} giây.' + (
                f' Bỏ qua {len(skipped)} plan không có ảnh hợp lệ.' if skipped else '')
    except Exception as e:
        traceback.print_exc()
        st['state'] = 'failed'
        st['msg'] = str(e) if isinstance(e, ValueError) else f'Lỗi khi xuất: {type(e).__name__}: {e}'
    st['finished'] = time.time()
    write(True)
    return 0 if st['state'] == 'done' else 1


def safe_name(label):
    import re
    return re.sub(r'[<>:"/\\|?*\x00-\x1f]+', '_', str(label)).strip(' ._')[:80] or 'Plan'


def split_dirs(photos_root):
    """Mỗi plan = một thư mục con ở tầng PHÂN NHÁNH đầu tiên (bỏ qua các lớp chỉ có 1 thư mục).

    Ảnh nằm ngay tầng đó (không thuộc thư mục con nào) gom vào «Thư mục gốc».
    """
    base = photos_root
    if not os.path.isdir(base):
        return []
    while True:
        items = [n for n in os.listdir(base) if not n.startswith('.')]
        dirs = [n for n in items if os.path.isdir(os.path.join(base, n))]
        files = [n for n in items if os.path.isfile(os.path.join(base, n))]
        if len(dirs) == 1 and not files:
            base = os.path.join(base, dirs[0])
            continue
        break
    out = [(d, os.path.join(base, d)) for d in sorted(dirs, key=str.casefold)]
    if files and dirs:
        root = os.path.join(base, '_thu_muc_goc')
        os.makedirs(root, exist_ok=True)
        for f in files:
            os.replace(os.path.join(base, f), os.path.join(root, f))
        out.append(('Thư mục gốc', root))
    return out


def stamped_zip(prep, job_dir, out_dir, stem, prog, log, cancel):
    """Chỉ ảnh gốc đã đóng dấu ngày giờ / địa chỉ (như app máy tính) → 1 file ZIP, thư mục theo mã."""
    import shutil
    import zipfile
    from autopptx2 import exporter
    img_dir = os.path.join(job_dir, 'stamped')
    shutil.rmtree(img_dir, ignore_errors=True)
    rep = exporter.export_stamped_images(prep.job, img_dir, prog, log, cancel)
    files = []
    if rep.files:
        zpath = os.path.join(out_dir, stem + '_anh.zip')
        with zipfile.ZipFile(zpath, 'w', zipfile.ZIP_STORED, allowZip64=True) as z:
            for f in rep.files:
                z.write(f, os.path.relpath(f, img_dir).replace(os.sep, '/'))
        files.append(zpath)
    shutil.rmtree(img_dir, ignore_errors=True)
    return rep, files


if __name__ == '__main__':
    sys.exit(main(sys.argv[1]))
