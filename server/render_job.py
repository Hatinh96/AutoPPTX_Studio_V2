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
        mark = bool(spec.get('mark_missing')) and not images
        rel_of = {}
        if mark:                         # ô trống báo thiếu: mỗi thư mục chiến dịch một file
            camps = campaign_dirs(photos)
            parts = [(lab, d) for lab, d, _rel in camps]
            rel_of = {lab: rel for lab, _d, rel in camps}
        else:
            parts = split_dirs(photos) if spec.get('split_by_folder') else []
        if len(parts) <= 1 and not (mark and parts):
            parts = [('', photos)]
            if mark:
                rel_of = {'': ''}

        def prepare(pdir, out_name):
            return P.prepare(
                excel_path=os.path.join(job_dir, 'excel.xlsx'), photo_dirs=[pdir],
                out_path=os.path.join(out_dir, out_name), preset=spec.get('preset'),
                avatar_dir=spec.get('avatar_dir'), order_list_path=order if os.path.isfile(order) else None,
                bg_image=spec.get('bg_image'), row_overrides=spec.get('row_overrides'),
                order_entries=spec.get('list_order'), list_name=spec.get('list_name') or '',
                list_number=spec.get('list_number') or 'no', list_sheets=spec.get('list_sheets'),
                list_photo_number=spec.get('list_photo_number', True))

        files, skipped = [], []
        tot = {'slides': 0, 'groups': 0, 'seconds': 0.0, 'unmatched': [], 'fuzzy': [], 'missing_avatars': [],
               'blank_slides': []}
        add_codes = spec.get('mark_missing_add') or {}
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
            # Trên máy chủ giờ của file ảnh là giờ TẢI LÊN: ảnh không có ngày chụp (EXIF) thì để trống ngày giờ.
            prep.job.fx = {**(prep.job.fx or {}), 'no_exif_blank': True}
            if mark:
                from autopptx2.datasource import plan_rule
                rel = rel_of.get(label, '')
                pct, types, gpf = plan_rule(rel, spec.get('gp_full'))
                if pct is not None and pct >= 100:
                    prep.job.pad_blank_slides = True
                    prep.job.pad_exact = True
                    # tivi: mỗi màn 1 ô; GP: 1 ảnh / điểm (trừ «100% GP» / gp_full) — cùng quy tắc kiểm tra thiếu ảnh
                    prep.job.pad_required = {'types': types, 'gp_full': gpf}
                    for c in add_codes.get(rel) or []:          # điểm trong list chưa có ảnh nào ở chiến dịch này
                        prep.job.groups.setdefault(c, [])
                    log(f'{head}chiến dịch 100% — chèn ô «THIẾU ẢNH» theo số màn'
                        f'{" " + "/".join(types) if types else ""}'
                        f'{" (GP đủ từng khung)" if gpf else " (GP: 1 ảnh / điểm)"}.')
                else:
                    prep.job.pad_blank_slides = False
                    log(f'{head}' + ('chụp mẫu ' + f'{pct:g}%' if pct is not None else 'tên không ghi %') +
                        ' — không chèn ô trống.')
            if i == 1 or not label:
                st['stats'] = prep.stats
            ls = prep.stats.get('list')
            if ls:                      # nhiều plan: cộng dồn điểm trong / ngoài list
                t = tot.setdefault('list', {'list_points': ls['list_points'], 'in_list': 0, 'not_in_list': [],
                                            'numbering': ls['numbering']})
                t['in_list'] += ls['in_list']
                if ls.get('no_list'):   # không có list: đánh 1, 2, 3… theo thứ tự slide
                    t['no_list'] = True
                    t['numbered'] = t.get('numbered', 0) + int(ls.get('numbered') or 0)
                t['not_in_list'] = (t['not_in_list'] + [c for c in ls['not_in_list'] if c not in t['not_in_list']])[:300]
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
            tot['blank_slides'] += list(getattr(rep, 'blank_slides', None) or [])
            for kk, vv in (getattr(rep, 'text_overflow', None) or {}).items():
                t = tot.setdefault('text_overflow', {}).setdefault(kk, dict(vv, slides=0))
                t['slides'] += vv.get('slides', 0)
            ne = getattr(rep, 'no_exif_date', None) or {}
            if ne.get('photos'):
                t = tot.setdefault('no_exif_date', {'photos': 0, 'codes': []})
                t['photos'] += ne['photos']
                t['codes'] += [c for c in ne.get('codes') or [] if c not in t['codes']]
            if rep.cancelled:
                cancelled = True
                break
        st['files'] = [{'name': os.path.basename(f), 'size': os.path.getsize(f)} for f in files]
        st['report'] = {'slides': tot['slides'], 'groups': tot['groups'], 'seconds': round(tot['seconds'], 1),
                        'unmatched': tot['unmatched'][:500], 'fuzzy': tot['fuzzy'][:500],
                        'missing_avatars': tot['missing_avatars'][:500]}
        if tot.get('list'):
            st['report']['list'] = tot['list']
        if spec.get('fields_check'):
            st['report']['fields'] = spec['fields_check']
        if tot.get('text_overflow'):
            st['report']['text_overflow'] = list(tot['text_overflow'].values())[:50]
        if tot.get('no_exif_date'):
            st['report']['no_exif_date'] = {'photos': tot['no_exif_date']['photos'],
                                            'codes': tot['no_exif_date']['codes'][:300]}
        if mark:
            st['report']['missing_slides'] = tot['blank_slides'][:500]
            st['report']['missing_cells'] = sum(b['blanks'] for b in tot['blank_slides'])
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
            if mark:
                nb = len(tot['blank_slides'])
                plans += (f' · {nb} slide có ô «THIẾU ẢNH» ({st["report"]["missing_cells"]} ô)' if nb
                          else ' · không slide nào thiếu ảnh')
            st['msg'] = f'Xong: {what}{plans} trong {tot["seconds"]:.0f} giây.' + (
                f' Bỏ qua {len(skipped)} plan không có ảnh hợp lệ.' if skipped else '') + (
                f' {tot["no_exif_date"]["photos"]} ảnh không có ngày chụp (EXIF) — để trống ngày giờ.'
                if tot.get('no_exif_date') else '')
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


IMG_EXT = ('.jpg', '.jpeg', '.png', '.webp', '.bmp', '.heic')


def campaign_dirs(photos_root):
    """Thư mục CHIẾN DỊCH = thư mục chứa ảnh trực tiếp (vd «Coffee/Rohto - Ms. Mai - 100%»).
    [(nhãn file, đường dẫn, đường dẫn tương đối)] — nhãn bỏ phần thư mục chung phía trước."""
    out = []
    for dirpath, dirs, fs in os.walk(photos_root):
        dirs.sort(key=str.casefold)
        if any(f.lower().endswith(IMG_EXT) for f in fs):
            rel = os.path.relpath(dirpath, photos_root).replace(os.sep, '/')
            out.append(('' if rel == '.' else rel, dirpath))
    if not out:
        return []
    segs = [r.split('/') if r else [] for r, _ in out]
    k = 0
    while all(len(x) > k + 1 for x in segs) and len({x[k] for x in segs}) == 1:
        k += 1
    return [('/'.join(x[k:]) or 'Thư mục gốc', d, r) for (r, d), x in zip(out, segs)]


def plan_info(rel):
    """(tỉ lệ % trong tên thư mục chiến dịch | None, [loại màn trong thư mục cha: DP, LCD, GP…])."""
    import re
    parts = [x for x in str(rel or '').split('/') if x]
    if not parts:
        return None, []
    m = re.findall(r'(\d{1,3}(?:[.,]\d+)?)\s*%', parts[-1])
    pct = float(m[-1].replace(',', '.')) if m else None
    types = sorted({t for seg in parts[:-1] for t in re.findall(r'(?<![A-Z0-9])(DP|LCD|GP|DS|LED)(?![A-Z0-9])',
                                                                 seg.upper())})
    return pct, types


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
