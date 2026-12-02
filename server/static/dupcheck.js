/* AutoPPTX web — kiểm tra ảnh trùng / ảnh quá tối NGAY TRÊN MÁY người dùng (ảnh chưa tải lên).
 *
 * Dấu vân dHash 64 bit giống máy chủ (server/autopptx_server.py: dhash): ưu tiên ảnh thu nhỏ máy ảnh
 * nhúng sẵn trong EXIF (đọc ~200 KB đầu file — rất nhanh), không có thì giải mã ảnh.
 * Ảnh lệch ≤ 5 bit = trùng / gần giống (bắt cả ảnh bị nén lại qua Zalo, thu nhỏ, chỉnh sáng nhẹ).
 * Giống máy chủ (find_duplicates): CÙNG MỘT TẤM ẢNH (trùng giờ chụp / mất EXIF mà y hệt) thì báo; CÙNG KHUNG CẢNH
 * chụp lúc khác: cùng điểm là bình thường (1 màn hình chụp cho nhiều chiến dịch) — không báo; khác điểm → nghi đặt nhầm mã.
 * Dùng biến / hàm của trang chính: S, modal, esc, toast, renderSide, reanalyze, renderSlide, renderStrip.
 */
(function () {
  'use strict';
  const DUP_MAX_DIST = 5, DARK_MEAN = 40;

  // ── ảnh thu nhỏ trong EXIF (IFD1) + hướng xoay ảnh gốc ──
  async function exifThumb(file) {
    if (!/\.jpe?g$/i.test(file.name)) return {blob: null, orient: 1, dt: null};
    try {
      const buf = new DataView(await file.slice(0, 196608).arrayBuffer());
      if (buf.getUint16(0) !== 0xFFD8) return {blob: null, orient: 1, dt: null};
      let off = 2;
      while (off < buf.byteLength - 4) {
        const mk = buf.getUint16(off), len = buf.getUint16(off + 2);
        if (mk === 0xFFDA) break;
        if (mk === 0xFFE1 && buf.getUint32(off + 4) === 0x45786966) {
          const t = off + 10, le = buf.getUint16(t) === 0x4949;
          const u16 = o => buf.getUint16(t + o, le), u32 = o => buf.getUint32(t + o, le);
          const ifd0 = u32(4), n0 = u16(ifd0);
          const str = (o, n) => { let x = ''; for (let i = 0; i < n - 1 && t + o + i < buf.byteLength; i++) x += String.fromCharCode(buf.getUint8(t + o + i)); return x; };
          let orient = 1, dt = null, exifPtr = 0;
          for (let i = 0; i < n0; i++) {
            const e = ifd0 + 2 + i * 12, tag = u16(e);
            if (tag === 0x0112) orient = u16(e + 8);
            else if (tag === 0x0132) dt = dt || str(u32(e + 8), 20);
            else if (tag === 0x8769) exifPtr = u32(e + 8);
          }
          if (exifPtr && t + exifPtr + 2 < buf.byteLength) for (let i = 0, n = u16(exifPtr); i < n; i++) {
            const e = exifPtr + 2 + i * 12; if (u16(e) === 0x9003) { dt = str(u32(e + 8), 20); break; }
          }
          dt = /^\d{4}:\d\d:\d\d \d\d:\d\d:\d\d/.test(dt || '') ? dt.slice(0, 19) : null;
          const ifd1 = u32(ifd0 + 2 + n0 * 12);
          if (!ifd1 || t + ifd1 + 2 > buf.byteLength) return {blob: null, orient, dt};
          let tOff = 0, tLen = 0;
          for (let i = 0, n1 = u16(ifd1); i < n1; i++) {
            const e = ifd1 + 2 + i * 12, tag = u16(e);
            if (tag === 0x0201) tOff = u32(e + 8); else if (tag === 0x0202) tLen = u32(e + 8);
          }
          if (tOff && tLen && t + tOff + tLen <= buf.byteLength && buf.getUint16(t + tOff) === 0xFFD8)
            return {blob: file.slice(t + tOff, t + tOff + tLen, 'image/jpeg'), orient, dt};
          return {blob: null, orient, dt};
        }
        off += 2 + len;
      }
    } catch (e) {}
    return {blob: null, orient: 1, dt: null};
  }

  // vẽ ảnh (đã xoay đúng chiều) vào canvas w×h → mảng xám 0–255
  function grayOf(bmp, orient, w, h, crop) {
    const c = document.createElement('canvas'); c.width = w; c.height = h;
    const x = c.getContext('2d', {willReadFrequently: true});
    x.imageSmoothingEnabled = true; x.imageSmoothingQuality = 'high';
    const swap = orient >= 5 && orient <= 8;
    x.save();
    // ma trận EXIF orientation → vẽ ảnh thu nhỏ đúng chiều như ảnh gốc
    const T = {2: [-1, 0, 0, 1, w, 0], 3: [-1, 0, 0, -1, w, h], 4: [1, 0, 0, -1, 0, h], 5: [0, 1, 1, 0, 0, 0],
               6: [0, 1, -1, 0, w, 0], 7: [0, -1, -1, 0, w, h], 8: [0, -1, 1, 0, 0, h]}[orient];
    if (T) x.setTransform(...T);
    const dw = swap ? h : w, dh = swap ? w : h;
    if (crop) x.drawImage(bmp, crop[0], crop[1], crop[2], crop[3], 0, 0, dw, dh);
    else x.drawImage(bmp, 0, 0, dw, dh);
    x.restore();
    const d = x.getImageData(0, 0, w, h).data, g = new Uint8Array(w * h);
    for (let i = 0; i < g.length; i++) g[i] = Math.round(0.299 * d[i * 4] + 0.587 * d[i * 4 + 1] + 0.114 * d[i * 4 + 2]);
    return g;
  }

  // dHash 64 bit (hai số 32 bit) + độ sáng trung bình; null nếu ảnh gần như một màu
  function hashBitmap(bmp, orient) {
    const sw = 64, sh = 48, small = grayOf(bmp, orient, sw, sh);
    let mean = 0; for (const v of small) mean += v; mean /= small.length;
    // bỏ viền đen (ảnh thu nhỏ có letterbox) nếu phần còn lại ≥ 50% ảnh — như máy chủ
    let x0 = sw, y0 = sh, x1 = -1, y1 = -1;
    for (let y = 0; y < sh; y++) for (let x = 0; x < sw; x++) if (small[y * sw + x] > 18) {
      if (x < x0) x0 = x; if (x > x1) x1 = x; if (y < y0) y0 = y; if (y > y1) y1 = y;
    }
    let crop = null;
    const swap = orient >= 5 && orient <= 8, W = bmp.width, H = bmp.height;
    if (x1 >= 0 && (x1 - x0 + 1) * (y1 - y0 + 1) >= 0.5 * sw * sh && (x0 > 0 || y0 > 0 || x1 < sw - 1 || y1 < sh - 1)) {
      // toạ độ đã xoay → toạ độ ảnh nguồn (chỉ hỗ trợ cắt khi không xoay 90°; xoay 90° thì bỏ qua cắt)
      if (!swap && orient === 1) crop = [x0 / sw * W, y0 / sh * H, (x1 - x0 + 1) / sw * W, (y1 - y0 + 1) / sh * H];
    }
    // thu về 288×256 rồi TỰ lấy trung bình từng khối 32×32 → 9×8 (giống BOX của máy chủ; vẽ thẳng xuống 9×8 bị răng cưa)
    const big = grayOf(bmp, orient, 288, 256, crop), g = new Uint8Array(72);
    for (let r = 0; r < 8; r++) for (let c = 0; c < 9; c++) {
      let sum = 0;
      for (let y = r * 32; y < r * 32 + 32; y++) for (let x = c * 32; x < c * 32 + 32; x++) sum += big[y * 288 + x];
      g[r * 9 + c] = Math.round(sum / 1024);
    }
    let mx = 0, mn = 255; for (const v of g) { if (v > mx) mx = v; if (v < mn) mn = v; }
    if (mx - mn < 10) return {hash: null, mean};
    let hi = 0, lo = 0;
    for (let r = 0; r < 8; r++) for (let c = 0; c < 8; c++) {
      const bit = g[r * 9 + c] < g[r * 9 + c + 1] ? 1 : 0, k = r * 8 + c;
      if (k < 32) hi = ((hi << 1) | bit) >>> 0; else lo = ((lo << 1) | bit) >>> 0;
    }
    return {hash: [hi, lo], mean};
  }

  const pop = v => { v = v - ((v >>> 1) & 0x55555555); v = (v & 0x33333333) + ((v >>> 2) & 0x33333333); return (((v + (v >>> 4)) & 0x0F0F0F0F) * 0x01010101) >>> 24; };
  const dist = (a, b) => pop((a[0] ^ b[0]) >>> 0) + pop((a[1] ^ b[1]) >>> 0);

  async function hashFile(file) {
    const {blob, orient, dt} = await exifThumb(file);
    if (blob) {
      try { const bmp = await createImageBitmap(blob); const r = hashBitmap(bmp, orient); bmp.close && bmp.close(); if (r.hash) return {...r, dt}; } catch (e) {}
    }
    const bmp = await createImageBitmap(file, {imageOrientation: 'from-image'});
    const r = hashBitmap(bmp, 1); bmp.close && bmp.close();
    return {...r, dt};
  }
  // Ảnh chụp lệch ≥ 5 ngày so với ngày giữa của đợt chụp (mỗi thư mục tuần «W48» / «Tuần 48», không có thì cả bộ ảnh)
  // → có thể lẫn ảnh tuần trước. Không so hình — cùng điểm chụp mỗi tuần là bình thường. Giống máy chủ (date_outliers).
  const OFF_WEEK_DAYS = 5;
  const weekOf = seg => { const t = seg.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase().replace(/Đ/g, 'D'); const m = /(?:WEEK|TUAN|W)\s*-?\s*(\d{1,2})(?!\d)/.exec(t); return m && +m[1] >= 1 && +m[1] <= 53 ? +m[1] : null; };
  const fmtDay = d => new Date(d * 86400000).toLocaleDateString('vi-VN', {timeZone: 'UTC'});
  function offDates(res, rels) {
    const batches = new Map(), out = [];
    for (const r of rels) {
      const t = sec((res.get(r) || {}).dt); if (t == null) continue;
      const segs = r.split('/').slice(0, -1), k = segs.findIndex(weekOf), key = k >= 0 ? segs.slice(0, k + 1).join('/') : '';
      if (!batches.has(key)) batches.set(key, []);
      batches.get(key).push([r, Math.floor(t / 86400)]);
    }
    for (const items of batches.values()) {
      const ds = items.map(x => x[1]).sort((a, b) => a - b), mid = ds[Math.floor(ds.length / 2)];
      const main = ds.filter(d => Math.abs(d - mid) < OFF_WEEK_DAYS);
      for (const [rel, d] of items) if (Math.abs(d - mid) >= OFF_WEEK_DAYS)
        out.push({rel, days: d - mid, date: fmtDay(d), main: fmtDay(main[0]) + ' – ' + fmtDay(main[main.length - 1])});
    }
    return out.sort((a, b) => a.days - b.days || (a.rel < b.rel ? -1 : 1));
  }
  const sec = dt => { const m = /^(\d{4}):(\d\d):(\d\d) (\d\d):(\d\d):(\d\d)/.exec(dt || ''); return m ? Date.UTC(+m[1], m[2] - 1, +m[3], +m[4], +m[5], +m[6]) / 1000 : null; };

  async function scan(onProgress) {
    const codeOf = new Map();
    for (const g of S.groups || []) for (const r of g.files) codeOf.set(r, g.code);
    const rels = [...codeOf.keys()].filter(r => S.files.has(r));
    const res = new Map(); let i = 0, done = 0;
    async function worker() {
      while (i < rels.length) {
        const rel = rels[i++];
        try { res.set(rel, await hashFile(S.files.get(rel))); } catch (e) { res.set(rel, {hash: null, mean: null}); }
        if (++done % 10 === 0 || done === rels.length) onProgress(done, rels.length);
      }
    }
    await Promise.all([worker(), worker(), worker(), worker()]);
    // cặp giống nhau → cạnh: cùng một tấm ảnh (báo) / cùng khung cảnh khác điểm (báo) / cùng khung cảnh cùng điểm (bỏ)
    const keys = rels.filter(r => res.get(r).hash), parent = keys.map((_, k) => k), edges = [];
    const root = x => { while (parent[x] !== x) { parent[x] = parent[parent[x]]; x = parent[x]; } return x; };
    for (let a = 0; a < keys.length; a++) for (let b = a + 1; b < keys.length; b++) {
      const A = res.get(keys[a]), B = res.get(keys[b]), d = dist(A.hash, B.hash);
      if (d > DUP_MAX_DIST) continue;
      const ta = sec(A.dt), tb = sec(B.dt);
      const samePhoto = (ta != null && ta === tb) || ((ta == null || tb == null) && d <= 2);
      const cross = (codeOf.get(keys[a]) || '?') !== (codeOf.get(keys[b]) || '?');
      if (samePhoto || cross) { edges.push([a, b, samePhoto, ta != null && tb != null ? Math.abs(ta - tb) : null]); parent[root(a)] = root(b); }
    }
    const groups = new Map();
    for (const [a, b, samePhoto, gap] of edges) {
      const k = root(a); if (!groups.has(k)) groups.set(k, {ids: new Set(), samePhoto: false, gap: null});
      const g = groups.get(k); g.ids.add(a); g.ids.add(b); g.samePhoto = g.samePhoto || samePhoto;
      if (gap != null && !samePhoto) g.gap = g.gap == null ? gap : Math.min(g.gap, gap);
    }
    const cross = [], same = [];
    for (const g of groups.values()) {
      const photos = [...g.ids].map(i => keys[i]).sort(), codes = [...new Set(photos.map(r => codeOf.get(r) || '?'))].sort();
      const item = {codes, photos, samePhoto: g.samePhoto, gap: g.gap};
      if (codes.length > 1) cross.push(item); else if (g.samePhoto) same.push(item);
    }
    cross.sort((a, b) => (a.samePhoto === b.samePhoto ? 0 : a.samePhoto ? -1 : 1) || b.codes.length - a.codes.length);
    same.sort((a, b) => b.photos.length - a.photos.length);
    const dark = rels.filter(r => { const m = res.get(r).mean; return m != null && m < DARK_MEAN; });
    return {checked: rels.length, hashed: keys.length, cross, same, dark, off: offDates(res, rels), codeOf};
  }

  function removeFile(rel) {
    S.files.delete(rel);
    for (const f of S.folders) {
      const n = f.items.length; f.items = f.items.filter(x => x.rel !== rel);
      if (f.items.length !== n) f.bytes = f.items.reduce((a, x) => a + x.file.size, 0);
    }
    S.folders = S.folders.filter(f => f.items.length);
    renderSide(); reanalyze();
  }

  const urls = new Map();
  const thumbUrl = rel => S.thumbs.get(rel) || urls.get(rel) || (S.files.get(rel) ? (urls.set(rel, URL.createObjectURL(S.files.get(rel))), urls.get(rel)) : '');

  function tile(rel, code) {
    return `<div class="dup-t" data-rel="${esc(rel)}" style="width:150px;display:flex;flex-direction:column;gap:3px">
      <img src="${thumbUrl(rel)}" alt="" loading="lazy" style="width:150px;height:112px;object-fit:cover;border-radius:6px;border:1px solid var(--border);background:#222">
      <span class="tiny" style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap" title="${esc(rel)}"><b>${esc(code || '?')}</b> · ${esc(rel.split('/').pop())}</span>
      <span style="display:flex;gap:4px"><button class="btn sm" data-go="${esc(code || '')}">Xem điểm</button><button class="btn sm danger" data-drop="${esc(rel)}">Bỏ ảnh</button></span></div>`;
  }

  function resultHtml(r) {
    const why = g => g.codes.length > 1 ? (g.samePhoto ? '<b class="warn">Cùng một tấm ảnh</b> nhưng đặt tên ' + g.codes.length + ' điểm khác nhau'
      : '<b class="warn">Cùng khung cảnh</b>' + (g.gap != null ? ', chụp cách nhau ' + (g.gap < 120 ? g.gap + ' giây' : Math.round(g.gap / 60) + ' phút') : '') + ' — nghi ảnh của điểm này bị đặt nhầm mã điểm kia') : 'Cùng một tấm ảnh bị chép ' + g.photos.length + ' lần';
    const row = g => `<div style="display:flex;flex-direction:column;gap:6px;padding:8px;background:var(--input);border-radius:9px"><span class="small">${why(g)} (${g.codes.map(esc).join(' · ')})</span><div style="display:flex;gap:8px;flex-wrap:wrap">${g.photos.slice(0, 8).map(p => tile(p, r.codeOf.get(p))).join('')}${g.photos.length > 8 ? `<span class="small muted">+${g.photos.length - 8} ảnh</span>` : ''}</div></div>`;
    let h = `<div class="small muted">Đã so ${r.hashed}/${r.checked} ảnh${r.checked - r.hashed ? ` (${r.checked - r.hashed} ảnh gần như một màu / không đọc được — bỏ qua)` : ''}.</div>`;
    h += r.cross.length ? `<h3 style="margin:6px 0 0;font-size:13px" class="warn">⚠️ ${r.cross.length} nhóm ảnh ở các điểm KHÁC NHAU nhưng giống nhau — xem kỹ trước khi xuất</h3>${r.cross.map(row).join('')}`
      : '<div class="small ok">Không có ảnh nào giống nhau giữa 2 điểm khác nhau.</div>';
    if (r.same.length) h += `<h3 style="margin:8px 0 0;font-size:13px">Cùng một tấm ảnh bị chép nhiều lần trong một điểm (${r.same.length} nhóm)</h3>${r.same.map(row).join('')}`;
    h += '<div class="tiny muted">Ảnh cùng một màn hình chụp cách nhau vài giây cho nhiều chiến dịch là bình thường — không tính là trùng.</div>';
    if (r.dark.length) h += `<h3 style="margin:8px 0 0;font-size:13px">Ảnh quá tối (${r.dark.length})</h3><div style="display:flex;gap:8px;flex-wrap:wrap">${r.dark.slice(0, 24).map(p => tile(p, r.codeOf.get(p))).join('')}</div>`;
    if (r.off.length) h += `<h3 style="margin:8px 0 0;font-size:13px" class="warn">Ảnh chụp lệch ngày (${r.off.length}) — có thể lẫn ảnh tuần trước</h3>
      <div class="tiny muted">Đợt chụp chính ${esc(r.off[0].main)}; các ảnh dưới đây chụp cách đó từ ${OFF_WEEK_DAYS} ngày trở lên (theo ngày giờ trong ảnh).</div>
      <div style="display:flex;gap:8px;flex-wrap:wrap">${r.off.slice(0, 24).map(o => `<div style="display:flex;flex-direction:column;gap:2px">${tile(o.rel, r.codeOf.get(o.rel))}<span class="tiny warn">chụp ${esc(o.date)} (${o.days > 0 ? '+' : ''}${o.days} ngày)</span></div>`).join('')}${r.off.length > 24 ? `<span class="small muted">+${r.off.length - 24} ảnh</span>` : ''}</div>`;
    if (!r.cross.length && !r.same.length && !r.dark.length && !r.off.length) h += '<div class="small ok">Không thấy ảnh trùng, ảnh quá tối hay ảnh lệch ngày.</div>';
    return h;
  }

  // Ngày chụp EXIF của 1 ảnh (đọc phần đầu file) — tab «Kiểm tra thiếu ảnh» dùng để trừ ảnh lẫn tuần cũ.
  window.exifDateOf = async file => { try { return (await exifThumb(file)).dt || null; } catch (e) { return null; } };

  window.dupCheckDlg = async function () {
    if (!S.groups || !S.groups.length) return toast('Thêm thư mục ảnh trước (tab Nguồn).');
    let box = null;
    const p = modal('Kiểm tra ảnh trùng / ảnh tối / lệch ngày', '<div id="dupBox" class="small muted">Đang so ảnh…</div>', [['Đóng', 'btn', null]],
      {width: 760, onOpen: ov => { box = ov.querySelector('#dupBox'); }});
    const t0 = Date.now();
    let r;
    try {
      r = await scan((d, n) => { if (box) box.textContent = `Đang so ảnh ${d}/${n}…`; });
    } catch (e) { if (box) box.textContent = 'Lỗi khi so ảnh: ' + e.message; return; }
    if (!box || !document.body.contains(box)) return;
    box.classList.remove('muted');
    box.innerHTML = resultHtml(r) + `<div class="tiny muted" style="margin-top:6px">So trên máy bạn trong ${Math.round((Date.now() - t0) / 1000)} giây — ảnh chưa tải lên. «Bỏ ảnh» chỉ bỏ khỏi lần xuất này, không xoá file trên máy.</div>`;
    box.style.display = 'flex'; box.style.flexDirection = 'column'; box.style.gap = '6px';
    box.addEventListener('click', e => {
      const d = e.target.closest('[data-drop]'), g = e.target.closest('[data-go]');
      if (d) { removeFile(d.dataset.drop); box.querySelectorAll(`.dup-t[data-rel="${CSS.escape(d.dataset.drop)}"]`).forEach(t => { t.style.opacity = '.35'; t.querySelector('[data-drop]').disabled = true; t.querySelector('[data-drop]').textContent = 'Đã bỏ'; }); }
      if (g && g.dataset.go) { const i = S.groups.findIndex(x => x.code === g.dataset.go); if (i >= 0) { S.idx = i; renderSlide(); renderStrip(); toast('Đang xem điểm ' + g.dataset.go + ' trên slide.'); } }
    });
    S.dupResult = {cross: r.cross.length, same: r.same.length, dark: r.dark.length, off: r.off.length, at: Date.now()};
    await p;
  };
})();
