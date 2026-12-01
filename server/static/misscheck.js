/* Kiểm tra THIẾU ẢNH trên web (như «Kiểm tra thiếu ảnh · sửa mã» của app máy tính).
 *
 * So list điểm (FILE TỔNG theo bộ lọc đang chọn / file list bán hàng / mã dán vào) với ảnh đang có trên máy:
 * số ảnh cần = số màn theo FILE TỔNG (kênh cà phê, fastfood, beauty… lấy Quantity; kênh khác ít nhất 1 ảnh).
 * Chỉ gửi TÊN ảnh lên máy chủ (như lúc đối chiếu), ảnh vẫn ở máy. Đếm theo SỐ TẤM ẢNH — 1 ảnh có thể chụp
 * 2 tivi, nên điểm «thiếu» mà đã có ảnh thì hiện ảnh thu nhỏ để người dùng xem và bấm «Đủ rồi».
 * Dùng biến / hàm của trang chính: S, api, modal, esc, toast, renderSlide, renderStrip, ALL.
 */
(function () {
  'use strict';
  const LIST_MAX = 1400 * 1024;
  let last = null, okMarks = new Set(), srcMode = 'tong';

  const thumbs = new Map();
  const thumbUrl = rel => (S.thumbs && S.thumbs.get(rel)) || thumbs.get(rel) ||
    (S.files.get(rel) ? (thumbs.set(rel, URL.createObjectURL(S.files.get(rel))), thumbs.get(rel)) : '');
  const fileB64 = f => new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(String(r.result).split(',')[1] || ''); r.onerror = () => rej(new Error('Không đọc được file.')); r.readAsDataURL(f); });
  const filt = () => [S.opts.channel_filter, S.opts.city_filter, S.opts.district_filter].filter(v => v && !Object.values(ALL).includes(v));

  function formHtml() {
    const f = filt();
    return `<div style="display:flex;flex-direction:column;gap:10px">
      <div class="small">So với danh sách điểm nào?</div>
      <label class="c"><input type="radio" name="mSrc" value="tong" ${srcMode === 'tong' ? 'checked' : ''}> Mọi điểm trong FILE TỔNG ${f.length ? `theo bộ lọc đang chọn: <b>${f.map(esc).join(' · ')}</b>` : '<span class="warn">(chưa lọc kênh / tỉnh — sẽ so cả FILE TỔNG)</span>'}</label>
      <label class="c"><input type="radio" name="mSrc" value="file" ${srcMode === 'file' ? 'checked' : ''}> File list bán hàng (Excel có cột Code_RP)</label>
      <input type="file" id="mFile" accept=".xlsx,.xlsm,.xls,.csv" class="inp" style="${srcMode === 'file' ? '' : 'display:none'}">
      <label class="c"><input type="radio" name="mSrc" value="codes" ${srcMode === 'codes' ? 'checked' : ''}> Dán danh sách mã (Code_RP)</label>
      <textarea id="mCodes" class="inp" rows="4" placeholder="Mỗi mã một dòng, hoặc cách nhau bằng dấu phẩy" style="${srcMode === 'codes' ? '' : 'display:none'};resize:vertical"></textarea>
      <div class="tiny muted">Số ảnh cần mỗi điểm = số màn theo FILE TỔNG. Chỉ gửi tên ảnh lên máy chủ, ảnh vẫn ở máy bạn.</div>
      <div id="mOut" style="display:flex;flex-direction:column;gap:8px"></div></div>`;
  }

  function tile(rel) {
    return `<img src="${thumbUrl(rel)}" alt="" loading="lazy" title="${esc(rel)}" style="width:132px;height:99px;object-fit:cover;border-radius:6px;border:1px solid var(--border);background:#222">`;
  }

  function resultHtml(r) {
    const s = r.summary || {}, miss = (r.missing_photos || []).filter(x => !okMarks.has(x.code));
    const marked = (r.missing_photos || []).length - miss.length;
    let h = `<div class="small"><b>${esc(r.list_name || 'List')}</b> · ${s.n_list} điểm · <span class="ok">${(s.n_ok_sites || 0) + marked} đủ ảnh</span> · <span class="${miss.length ? 'warn' : 'ok'}">${miss.length} thiếu ảnh</span>${s.n_not_in_master ? ` · <span class="warn">${s.n_not_in_master} không có trong FILE TỔNG</span>` : ''}${s.n_off ? ` · ${s.n_off} tạm off` : ''} · cần ${s.n_required} ảnh, đang có ${s.n_photos}</div>`;
    if ((r.channels || []).length > 1) {
      h += `<table class="tbl small" style="width:100%;border-collapse:collapse"><tr style="text-align:left"><th>Kênh</th><th>Điểm</th><th>Đủ</th><th>Thiếu</th><th>Ảnh cần / có</th></tr>${r.channels.map(c => `<tr><td>${esc(c.channel)}</td><td>${c.sites}</td><td class="ok">${c.ok_sites}</td><td class="${c.missing_sites ? 'warn' : ''}">${c.missing_sites}</td><td>${c.required} / ${c.photos}</td></tr>`).join('')}</table>`;
    }
    if ((r.plans || []).length) h += plansHtml(r.plans);
    if ((r.plans || []).length && miss.length) h += '<div class="tiny muted" style="margin-top:4px">Bên dưới: cộng ảnh của mọi chiến dịch rồi so với tổng số màn — chỉ để tham khảo, đánh giá chính theo bảng chiến dịch ở trên.</div>';
    if (miss.length) {
      const zero = miss.filter(x => !x.photos), some = miss.filter(x => x.photos);
      if (some.length) h += `<h3 style="margin:6px 0 0;font-size:13px">Có ảnh nhưng chưa đủ số tấm (${some.length} điểm)</h3>
        <div class="tiny muted">Đếm theo số tấm ảnh — 1 ảnh có thể chụp 2 tivi. Xem ảnh: đủ màn rồi thì bấm «Đủ rồi».</div>
        ${some.map(x => `<div style="display:flex;flex-direction:column;gap:6px;padding:8px;background:var(--input, var(--surface-2));border-radius:9px">
          <div class="small" style="display:flex;gap:8px;align-items:center;flex-wrap:wrap"><b>${esc(x.code)}</b>${x.name ? ' · ' + esc(x.name) : ''}${x.district ? ' · ' + esc(x.district) : ''} · <span class="warn">cần ${x.required}, có ${x.photos} ảnh</span>
            <span style="margin-left:auto;display:flex;gap:4px">${(x.photo_codes || []).length ? `<button class="btn sm" data-go="${esc(x.photo_codes[0])}">Xem điểm</button>` : ''}<button class="btn sm" data-okm="${esc(x.code)}">Đủ rồi</button></span></div>
          <div style="display:flex;gap:6px;flex-wrap:wrap">${(x.photo_files || []).map(tile).join('')}</div></div>`).join('')}`;
      if (zero.length) h += `<h3 style="margin:6px 0 0;font-size:13px" class="warn">Chưa có ảnh nào (${zero.length} điểm)</h3>
        <div class="small" style="max-height:220px;overflow:auto;display:flex;flex-direction:column;gap:2px">${zero.map(x => `<div><b>${esc(x.code)}</b>${x.name ? ' · ' + esc(x.name) : ''}${x.district ? ' · ' + esc(x.district) : ''}${x.channel ? ' · ' + esc(x.channel) : ''} · cần ${x.required}</div>`).join('')}</div>`;
    } else h += `<div class="small ok">Mọi điểm ${(r.not_in_file_tong || []).length ? 'có trong FILE TỔNG' : 'trong list'} đều đủ ảnh.</div>`;
    if (marked) h += `<div class="tiny muted">${marked} điểm bạn đã đánh dấu «Đủ rồi» (1 ảnh chụp nhiều màn). <button class="btn sm link" data-unmark>Bỏ đánh dấu</button></div>`;
    if ((r.not_in_file_tong || []).length) h += `<h3 style="margin:6px 0 0;font-size:13px">Mã trong list không có trong FILE TỔNG (${r.not_in_file_tong.length}) — có thể sai mã</h3><div class="small">${r.not_in_file_tong.map(x => esc(x.code)).join(', ')}</div>`;
    if ((r.extra_photo_codes || []).length) h += `<h3 style="margin:6px 0 0;font-size:13px">Có ảnh nhưng không nằm trong list (${r.extra_photo_codes_count})</h3><div class="small">${r.extra_photo_codes.map(x => `${esc(x.code)} (${x.photos} ảnh${x.in_file_tong ? '' : ', không có trong FILE TỔNG'})`).join(', ')}</div>`;
    if (r.truncated) h += '<div class="tiny muted">Danh sách dài — chỉ hiện 300 dòng đầu mỗi mục; tải CSV để xem hết điểm thiếu.</div>';
    return h;
  }

  // Ảnh chia thư mục theo chiến dịch, tên có tỉ lệ chụp nghiệm thu («- 100%», «- 10%»): 100% mọi điểm phải có ảnh,
  // 10% / 30% chỉ cần chụp mẫu đủ số điểm.
  function plansHtml(plans) {
    const ST = {ok: ['ok', 'Đủ'], missing: ['warn', 'Thiếu'], unknown_percent: ['muted', 'Tên không ghi %'], no_list_points: ['muted', 'Điểm ngoài list']};
    const bad = plans.filter(p => p.status === 'missing').length;
    const short = p => esc(p.plan.length > 60 ? p.plan.slice(0, 58) + '…' : p.plan);
    return `<h3 style="margin:6px 0 0;font-size:13px">Theo chiến dịch (${plans.length} thư mục) — <span class="${bad ? 'warn' : 'ok'}">${bad ? bad + ' chiến dịch thiếu' : 'đủ hết'}</span></h3>
      <div class="tiny muted">Đọc tỉ lệ trong tên thư mục: 100% → mọi điểm trong list (cùng kênh, cùng chuỗi) phải có ảnh; 10%, 30%… → chỉ cần chụp mẫu khoảng đó số điểm.</div>
      <div style="max-height:300px;overflow:auto"><table class="tbl small" style="width:100%;border-collapse:collapse"><tr style="text-align:left"><th>Chiến dịch</th><th>Tỉ lệ</th><th>Màn</th><th>Điểm có ảnh / cần</th><th></th></tr>
      ${plans.map(p => { const [cls, lab] = ST[p.status] || ['', p.status];
        const extra = (p.missing_codes || []).length ? `<div class="tiny warn">Chưa có ảnh: ${p.missing_codes.map(esc).join(', ')}</div>` : '';
        const few = (p.fewer_photos_than_screens || []).length ? `<div class="tiny muted">Ít ảnh hơn số màn (xem 1 ảnh có chụp nhiều màn không): ${p.fewer_photos_than_screens.map(x => `${esc(x.code)} ${x.photos}/${x.screens}`).join(', ')}</div>` : '';
        const got = p.percent >= 100 ? p.list_points_with_photos : p.points_with_photos;
        return `<tr><td title="${esc(p.folder)}">${short(p)}${extra}${few}</td><td>${p.percent == null ? '?' : p.percent + '%'}</td><td>${esc(p.screen_type || '')}</td><td>${p.need_points ? `${got} / ${p.need_points}` : p.points_with_photos}</td><td class="${cls}">${lab}</td></tr>`; }).join('')}
      </table></div>`;
  }

  function csv(r) {
    const rows = [['Code_RP', 'Tên điểm', 'Quận', 'Kênh', 'Cần', 'Có', 'Thiếu']].concat(
      (r.missing_photos || []).filter(x => !okMarks.has(x.code)).map(x => [x.code, x.name || '', x.district || '', x.channel || '', x.required, x.photos, x.missing]));
    const txt = '﻿' + rows.map(a => a.map(v => /[",\n;]/.test(String(v)) ? '"' + String(v).replace(/"/g, '""') + '"' : String(v)).join(',')).join('\r\n');
    const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([txt], {type: 'text/csv;charset=utf-8'}));
    a.download = 'diem-thieu-anh.csv'; document.body.appendChild(a); a.click(); a.remove();
  }

  window.missCheckDlg = function () {
    if (!S.files || !S.files.size) return toast('Thêm thư mục ảnh trước (tab Nguồn).');
    let ov = null;
    const run = async () => {
      const out = ov.querySelector('#mOut'), mode = ov.querySelector('[name=mSrc]:checked').value;
      srcMode = mode;
      const body = {files: [...S.files.keys()]};
      if (mode === 'tong') Object.assign(body, {use_file_tong: true, channel: S.opts.channel_filter, city: S.opts.city_filter, district: S.opts.district_filter});
      else if (mode === 'file') {
        const f = ov.querySelector('#mFile').files[0];
        if (!f) { toast('Chọn file list Excel trước.'); return false; }
        if (f.size > LIST_MAX) { toast('File list quá lớn (tối đa 1,4 MB) — xoá bớt cột / sheet thừa hoặc dán mã.'); return false; }
        Object.assign(body, {list_b64: await fileB64(f), list_name: f.name});
      } else {
        const codes = ov.querySelector('#mCodes').value.split(/[\s,;|]+/).filter(Boolean);
        if (!codes.length) { toast('Dán ít nhất 1 mã.'); return false; }
        body.codes = codes;
      }
      out.innerHTML = '<div class="small muted">Đang so…</div>';
      try {
        last = await api('/compare/list', {method: 'POST', json: body});
        okMarks = new Set();
        out.innerHTML = resultHtml(last);
        S.missResult = {miss: (last.missing_photos || []).length, at: Date.now()};
      } catch (e) { out.innerHTML = `<div class="small warn">${esc(e.message)}</div>`; }
      return false;
    };
    modal('Kiểm tra thiếu ảnh', formHtml(), [['Tải CSV điểm thiếu', 'btn', () => { if (last) csv(last); else toast('Bấm «Kiểm tra» trước.'); return false; }], ['Đóng', 'btn', null], ['Kiểm tra', 'btn pri', () => { run(); return false; }]],
      {width: 820, onOpen: o => {
        ov = o;
        ov.querySelectorAll('[name=mSrc]').forEach(r => r.onchange = () => {
          const m = ov.querySelector('[name=mSrc]:checked').value;
          ov.querySelector('#mFile').style.display = m === 'file' ? '' : 'none';
          ov.querySelector('#mCodes').style.display = m === 'codes' ? '' : 'none';
        });
        ov.querySelector('#mOut').addEventListener('click', e => {
          const ok = e.target.closest('[data-okm]'), go = e.target.closest('[data-go]'), un = e.target.closest('[data-unmark]');
          if (ok) { okMarks.add(ok.dataset.okm); ov.querySelector('#mOut').innerHTML = resultHtml(last); }
          if (un) { okMarks = new Set(); ov.querySelector('#mOut').innerHTML = resultHtml(last); }
          if (go) {
            const i = (S.groups || []).findIndex(x => x.code === go.dataset.go);
            if (i >= 0) { S.idx = i; renderSlide(); renderStrip(); toast('Đang xem điểm ' + go.dataset.go + ' trên slide.'); }
            else toast('Điểm ' + go.dataset.go + ' đang bị lọc theo kênh / tỉnh / quận — bỏ lọc để xem trên slide.');
          }
        });
        if (last) ov.querySelector('#mOut').innerHTML = resultHtml(last);
      }});
  };
})();
