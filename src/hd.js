/* Trang Team Helpdesk #/helpdesk (bản chính từ v85, anh Tài duyệt 14/12/2026; beta v84) › Helpdesk: chuyển file hàng đổi sang FORM_5_HP.
   Đầu vào: file hàng đổi (mẫu "file nguồn.xlsx" 14/12/2026): ô "Ngày dự kiến" ở đầu file, bảng cột
   STT (tên sale) | Số HĐ | Mã CH | Tên CH | Barcode | Tên hàng | Số lượng | HSD yêu cầu | Diễn Giải | …
   Quy tắc (mẫu FORM_5_HP.xlsx, anh Tài 14/12/2026):
   - Mỗi Số HĐ 1 file FORM_5_HP (cửa hàng có thêm đơn "-VAT10" thì ra 2 file, vì form chỉ có 1 số đơn).
   - C9 Số đơn = Số HĐ · C10 Mã KH = Mã CH · C11 Tên KH = Tên CH · C13 Ngày giao = Ngày dự kiến trên file (hoặc ngày team chọn)
     · C14 Diễn giải = Diễn Giải của file (bỏ được).
   - Dòng hàng từ dòng 20: D Product code = cột Barcode của file (mã có đuôi N… là product code), E tên hàng, F số lượng,
     J Loại đơn hàng (mặc định "Đơn hàng đổi hàng"). Cột C Barcode, G giá, H tiền, I hạn sử dụng để trống như mẫu.
   File chỉ xử lý trong trình duyệt. Mẫu form = HD_TPL (base64 của FORM_5_HP.xlsx). */
(function () {
  const $ = id => document.getElementById(id);
  if (!$('hdDrop')) return;
  const fold = s => String(s == null ? '' : s).normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/đ/g, 'd').replace(/Đ/g, 'D').toLowerCase().replace(/\s+/g, ' ').trim();
  const str = v => v == null ? '' : String(v).replace(/ /g, ' ').replace(/\s+/g, ' ').trim();
  const p2 = n => String(n).padStart(2, '0');
  const el = (t, c, x) => { const e = document.createElement(t); if (c) e.className = c; if (x != null) e.textContent = x; return e; };
  const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const LOAI = ['Đơn hàng đổi hàng', 'Đơn hàng bán', 'Đơn hàng khuyến mãi', 'Đơn hàng mẫu', 'Đơn hàng hủy', 'Đơn hàng trả hàng NCC', 'Đơn hàng khác', 'Đơn hàng nháp', 'Đơn hàng combo hàng quấn kèm', 'Đơn hàng block hàng'];
  let files = [], R = null;

  // ngày: số serial Excel, Date, hoặc chữ dd/mm/yyyy -> {y,m,d}
  function toDate(v) {
    if (v instanceof Date && !isNaN(v)) return { y: v.getFullYear(), m: v.getMonth() + 1, d: v.getDate() };
    if (typeof v === 'number' && v > 20000 && v < 80000) { const d = XLSX.SSF.parse_date_code(v); return { y: d.y, m: d.m, d: d.d }; }
    const m = str(v).match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})/);
    if (m) return { y: +m[3], m: +m[2], d: +m[1] };
    const i = str(v).match(/^(\d{4})-(\d{2})-(\d{2})/);
    return i ? { y: +i[1], m: +i[2], d: +i[3] } : null;
  }
  const dTxt = d => d ? `${p2(d.d)}/${p2(d.m)}/${d.y}` : '';
  const serial = d => Date.UTC(d.y, d.m - 1, d.d) / 864e5 + 25569;

  // ---- đọc 1 file hàng đổi ----
  function read(buf, name) {
    const wb = XLSX.read(buf, { type: 'array' });
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, raw: true, defval: '' });
    const h = rows.findIndex(r => { const f = r.map(fold); return f.includes('so hd') && f.includes('ma ch') && f.some(x => /^(barcode|ma hang|product code)/.test(x)); });
    if (h < 0) throw new Error(`${name}: không thấy dòng tiêu đề có cột "Số HĐ", "Mã CH", "Barcode". File này có đúng là file hàng đổi không?`);
    const H = rows[h].map(fold), col = re => H.findIndex(x => re.test(x));
    const C = { nv: col(/^stt$/), so: col(/^so hd$/), ma: col(/^ma ch$/), ten: col(/^ten ch$/), bc: col(/^(barcode|ma hang|product code)/), sp: col(/^ten hang/), sl: col(/^so luong/), hsd: col(/^hsd/), dg: col(/^dien giai/) };
    if (C.sl < 0) throw new Error(`${name}: không thấy cột "Số lượng".`);
    let ngay = null;
    for (const r of rows.slice(0, h)) {
      const i = r.findIndex(x => /^ngay (du kien|giao)/.test(fold(x)));
      if (i >= 0) { const v = r.slice(i + 1).find(x => x !== '' && x != null); ngay = toDate(v); if (ngay) break; }
    }
    const lines = [];
    rows.slice(h + 1).forEach((r, k) => {
      const so = str(r[C.so]), bc = str(r[C.bc]);
      if (!so && !bc) return;
      const g = c => c >= 0 ? str(r[c]) : '';
      lines.push({ file: name, row: h + 2 + k, nv: g(C.nv), so, ma: g(C.ma), ten: g(C.ten), bc, sp: g(C.sp), sl: r[C.sl], hsd: g(C.hsd), dg: g(C.dg), ngay });
    });
    return { name, ngay, lines };
  }

  // ---- gom theo Số HĐ, kiểm tra ----
  function convert(F) {
    const O = new Map(), warn = [];
    F.forEach(f => f.lines.forEach(l => {
      const key = l.so || `(thiếu số HĐ · ${l.file} dòng ${l.row})`;
      let o = O.get(key);
      if (!o) O.set(key, o = { so: l.so, ma: l.ma, ten: l.ten, nv: l.nv, dg: l.dg, ngay: l.ngay, file: l.file, lines: [], errs: [], warns: [] });
      const q = typeof l.sl === 'number' ? l.sl : Number(str(l.sl).replace(/\./g, '').replace(/,/g, '.'));
      const x = { row: l.row, code: l.bc, name: l.sp, qty: q, hsd: l.hsd };
      if (!l.so) o.errs.push(`Dòng ${l.row}: thiếu Số HĐ.`);
      if (!l.bc) o.errs.push(`Dòng ${l.row}: thiếu Barcode/mã hàng.`);
      if (!(q > 0)) o.errs.push(`Dòng ${l.row}: số lượng "${str(l.sl)}" không hợp lệ.`);
      else if (!Number.isInteger(q)) o.errs.push(`Dòng ${l.row}: số lượng lẻ thập phân (${q}).`);
      if (l.ma && o.ma && l.ma !== o.ma) o.errs.push(`Dòng ${l.row}: cùng số HĐ nhưng khác Mã CH (${o.ma} / ${l.ma}).`);
      if (!o.ma && l.ma) { o.ma = l.ma; o.ten = l.ten; }
      if (!o.dg && l.dg) o.dg = l.dg;
      if (o.lines.some(y => y.code === x.code && x.code)) o.warns.push(`Mã ${x.code} có 2 dòng trong cùng đơn (dòng ${o.lines.find(y => y.code === x.code).row} và ${l.row}). Kiểm tra có bị nhập trùng không.`);
      o.lines.push(x);
    }));
    const orders = [...O.values()];
    orders.forEach(o => {
      if (!o.ma) o.errs.push('Thiếu Mã CH (mã khách hàng).');
      if (!o.ngay) o.warns.push('File không có "Ngày dự kiến": chọn Ngày giao hàng yêu cầu ở trên.');
      o.errs.forEach(t => warn.push({ lv: 'err', t: `${o.so || '(thiếu số HĐ)'} · ${o.ten}: ${t}` }));
      o.warns.forEach(t => warn.push({ lv: 'warn', t: `${o.so} · ${o.ten}: ${t}` }));
    });
    // cửa hàng có nhiều số HĐ (vd đơn thường + đơn -VAT10): vẫn tách file theo số HĐ
    const byMa = {};
    orders.forEach(o => { if (o.ma) (byMa[o.ma] = byMa[o.ma] || []).push(o.so); });
    Object.entries(byMa).filter(([, s]) => s.length > 1).forEach(([ma, s]) => warn.push({ lv: 'info', t: `Cửa hàng ${ma} có ${s.length} số HĐ (${s.join(', ')}), ra ${s.length} file vì mỗi file FORM_5_HP chỉ có 1 số đơn.` }));
    const dates = [...new Set(F.map(f => dTxt(f.ngay)).filter(Boolean))];
    return { orders, warn, dates };
  }

  // ---- ghi FORM_5_HP: giữ định dạng của form mẫu, chỉ thay giá trị ô ----
  let tplBytes = null;
  const tpl = () => tplBytes || (tplBytes = Uint8Array.from(atob(HD_TPL), c => c.charCodeAt(0)));
  async function build(o, opt) {
    const zip = await JSZip.loadAsync(tpl());
    const SP = 'xl/worksheets/sheet1.xml', SST = 'xl/sharedStrings.xml';
    let sheet = await zip.file(SP).async('string'), sst = await zip.file(SST).async('string');
    let n = (sst.match(/<si>/g) || []).length;
    const S = t => { sst = sst.replace('</sst>', `<si><t xml:space="preserve">${esc(t)}</t></si></sst>`); return n++; };
    const put = (ref, val, num) => {
      const re = new RegExp(`<c r="${ref}"((?: [^>]*?)?)(?:/>|>[\\s\\S]*?</c>)`);
      const m = sheet.match(re); if (!m) throw new Error('Form mẫu thiếu ô ' + ref);
      const st = (m[1].match(/ s="\d+"/) || [''])[0];
      sheet = sheet.replace(re, val == null || val === '' ? `<c r="${ref}"${st}/>` : num ? `<c r="${ref}"${st}><v>${val}</v></c>` : `<c r="${ref}"${st} t="s"><v>${S(val)}</v></c>`);
    };
    put('C9', o.so); put('C10', o.ma); put('C11', o.ten); put('C12', '');
    const d = opt.date || o.ngay;
    put('C13', d ? serial(d) : '', true);
    put('C14', opt.dg ? o.dg : '');
    // dòng hàng từ 20 (kiểu ô như dòng 20 của mẫu), sau đó 6 dòng kẻ trống như mẫu
    const a = sheet.indexOf('<row r="20"'), b = sheet.indexOf('</sheetData>');
    const tail = 'KLMNOPQRSTUVWXYZ'.split('').concat(['AA', 'AB']);
    const loai = S(opt.loai);
    let out = '';
    o.lines.forEach((l, i) => {
      const r = 20 + i;
      out += `<row r="${r}" spans="1:28" ht="15" customHeight="1" x14ac:dyDescent="0.35"><c r="A${r}" s="13"/><c r="B${r}" s="30"/><c r="C${r}" s="31"/>` +
        `<c r="D${r}" s="9" t="s"><v>${S(l.code)}</v></c><c r="E${r}" s="10" t="s"><v>${S(l.name)}</v></c><c r="F${r}" s="11"><v>${l.qty}</v></c>` +
        `<c r="G${r}" s="32"/><c r="H${r}" s="33"/><c r="I${r}" s="12"/><c r="J${r}" s="34" t="s"><v>${loai}</v></c>` +
        tail.map(c => `<c r="${c}${r}" s="16"/>`).join('') + '</row>';
    });
    const last = 20 + o.lines.length + 5;
    for (let r = 20 + o.lines.length; r <= last; r++) out += `<row r="${r}" spans="1:28" ht="15" customHeight="1" x14ac:dyDescent="0.35">` + 'BCDEFGHIJ'.split('').map(c => `<c r="${c}${r}" s="35"/>`).join('') + '</row>';
    sheet = sheet.slice(0, a) + out + sheet.slice(b);
    sheet = sheet.replace(/<dimension ref="[^"]*"\/>/, `<dimension ref="A1:AB${last}"/>`);
    sst = sst.replace(/count="\d+"/, `count="${n}"`).replace(/uniqueCount="\d+"/, `uniqueCount="${n}"`);
    zip.file(SP, sheet); zip.file(SST, sst);
    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  }
  const clean = s => str(s).replace(/[\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').trim();
  const fileName = o => `${clean(o.so)}_${clean(o.ma)}_${clean(o.ten)}`.slice(0, 120) + '.xlsx';

  // ---- giao diện ----
  const sel = $('hdLoai');
  LOAI.forEach(t => { const x = el('option', '', t); x.value = t; sel.append(x); });
  const opt = () => { const v = $('hdDate').value; return { loai: sel.value, dg: $('hdDg').checked, date: v ? toDate(v) : null }; };
  const ok = o => !o.errs.length && (opt().date || o.ngay);
  const drop = $('hdDrop'), pick = $('hdFile');
  const setFiles = fl => { fl = [...(fl || [])].filter(f => /\.xlsx?$/i.test(f.name)); if (!fl.length) return; files = fl; $('hdName').textContent = fl.length === 1 ? fl[0].name : `${fl.length} file: ` + fl.map(f => f.name).join(', '); $('hdGo').disabled = false; $('hdMsg').textContent = ''; };
  drop.onclick = () => pick.click();
  drop.onkeydown = e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); pick.click(); } };
  pick.onchange = () => { setFiles(pick.files); pick.value = ''; };
  drop.addEventListener('dragover', e => { e.preventDefault(); drop.classList.add('over'); });
  drop.addEventListener('dragleave', () => drop.classList.remove('over'));
  drop.addEventListener('drop', e => { e.preventDefault(); drop.classList.remove('over'); setFiles(e.dataTransfer.files); });
  const save = (blob, name) => { const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.append(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 2000); };
  function logHd(d) {
    const API = window.FFM_API; if (!/^https:/.test(API || '')) return;
    try { fetch(API, { method: 'POST', mode: 'no-cors', keepalive: true, headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify(Object.assign({ team: 'khac', user: (($('who') || {}).value || '').trim(), acct: 'HELPDESK', files: files.length, ver: (($('ver') || {}).textContent || '').replace('Phiên bản ', '') }, d)) }).catch(() => {}); } catch (e) {}
  }

  function show() {
    const O = R.orders, good = O.filter(ok), o2 = opt();
    const wl = $('hdWarn'); wl.innerHTML = '';
    const ws = R.warn.filter(w => !(o2.date && /Ngày dự kiến/.test(w.t)));
    ws.filter(w => w.lv === 'err').concat(ws.filter(w => w.lv === 'warn'), ws.filter(w => w.lv === 'info')).slice(0, 40)
      .forEach(w => wl.append(el('li', w.lv === 'info' ? 'warn' : w.lv, (w.lv === 'err' ? '❌ ' : w.lv === 'warn' ? '⚠️ ' : 'ⓘ ') + w.t)));
    if (ws.length > 40) wl.append(el('li', 'warn', `… và ${ws.length - 40} ghi chú khác.`));
    wl.hidden = !ws.length;
    const kpi = $('hdKpi'); kpi.innerHTML = '';
    const k = (lab, v, sub) => { const d = el('div', 'tile'); d.append(el('small', '', lab), el('b', '', v)); if (sub) d.append(el('small', 'note', sub)); kpi.append(d); };
    k('Số file FORM_5_HP', String(O.length), good.length < O.length ? `${O.length - good.length} file còn lỗi` : 'tất cả sẵn sàng');
    k('Số cửa hàng', String(new Set(O.map(o => o.ma)).size));
    k('Số dòng hàng', O.reduce((s, o) => s + o.lines.length, 0).toLocaleString('vi-VN'));
    k('Tổng SL', O.reduce((s, o) => s + o.lines.reduce((a, l) => a + (+l.qty || 0), 0), 0).toLocaleString('vi-VN'));
    k('Ngày giao', o2.date ? dTxt(o2.date) : (R.dates.join(', ') || '(chưa có)'), o2.date && !R.dates.includes(dTxt(o2.date)) ? 'team chọn' : 'theo Ngày dự kiến trên file');
    const list = $('hdList'); list.innerHTML = '';
    O.forEach((o, i) => {
      const d = el('details', 'gh-acc'); d.open = O.length === 1;
      const s = el('summary');
      s.append(el('b', '', `${o.so} · ${o.ma} · ${o.ten}`), el('span', 'note', ` · ${o.lines.length} dòng · SL ${o.lines.reduce((a, l) => a + (+l.qty || 0), 0).toLocaleString('vi-VN')}` + (o.nv ? ` · sale ${o.nv}` : '')));
      if (!ok(o)) s.append(el('span', 'gh-v', ' · ❌ lỗi, chưa tải được'));
      d.append(s);
      const act = el('div', 'rp-act');
      const b1 = el('button', 'primary small', '⬇ Tải ' + fileName(o)); b1.type = 'button'; b1.disabled = !ok(o);
      b1.onclick = async () => { save(new Blob([await build(o, opt())]), fileName(o)); logHd({ event: 'Tải file FORM_5_HP', orders: 1, ok: 1, names: fileName(o) }); };
      act.append(b1); d.append(act);
      const tb = el('table'), th = el('tr');
      ['#', 'Product code → cột D', 'Tên hàng → cột E', 'SL → cột F', 'HSD yêu cầu (không đưa vào form)', 'Dòng gốc'].forEach(x => th.append(el('th', '', x)));
      tb.append(th);
      o.lines.forEach((l, j) => { const tr = el('tr', !(l.qty > 0) || !l.code ? 'err' : ''); [j + 1, l.code, l.name, l.qty, l.hsd, l.row].forEach((v, c) => tr.append(el('td', c === 3 || c === 5 ? 'n' : '', typeof v === 'number' ? v.toLocaleString('vi-VN') : str(v)))); tb.append(tr); });
      const sc = el('div', 'tbl-scroll rp-tbl'); sc.append(tb);
      if (o.dg) sc.append(el('p', 'note', 'Diễn giải: ' + o.dg + (o2.dg ? '' : ' (không ghi vào form)')));
      d.append(sc);
      list.append(d);
    });
    $('hdAll').hidden = !good.length;
    $('hdAll').textContent = `⬇ Tải tất cả ${good.length} file (.zip)`;
  }
  ['hdDate', 'hdLoai', 'hdDg'].forEach(id => $(id).addEventListener('change', () => R && show()));

  $('hdGo').onclick = async () => {
    if (!files.length) return;
    if (!(($('who') || {}).value || '').trim()) { $('hdMsg').textContent = 'Nhập tên của bạn (góc trên bên phải) trước khi chuyển đổi.'; window.FFM_askName && window.FFM_askName(); return; }
    const btn = $('hdGo'); btn.disabled = true; $('hdMsg').textContent = 'Đang đọc file…';
    try {
      const F = [];
      for (const f of files) F.push(read(new Uint8Array(await f.arrayBuffer()), f.name));
      if (!F.some(f => f.lines.length)) throw new Error('Không có dòng hàng nào trong file.');
      R = convert(F);
      if (!$('hdDate').value && R.dates.length === 1) { const d = toDate(R.dates[0]); $('hdDate').value = `${d.y}-${p2(d.m)}-${p2(d.d)}`; }
      $('hdOut').hidden = false; show();
      const nErr = R.orders.filter(o => !ok(o)).length;
      $('hdMsg').textContent = `Xong: ${R.orders.length} file FORM_5_HP.` + (nErr ? ` Có ${nErr} file còn lỗi (xem dòng đỏ ở trên).` : '');
      logHd({ event: 'Chuyển đổi Helpdesk FORM_5_HP', orders: R.orders.length, ok: nErr ? 0 : 1, err: nErr, names: files.map(f => f.name).join(', ').slice(0, 200) });
    } catch (e) { $('hdMsg').textContent = '❌ ' + (e.message || e); $('hdOut').hidden = true; $('hdAll').hidden = true; R = null; logHd({ event: 'Chuyển đổi Helpdesk FORM_5_HP', ok: 0, err: 1, names: String(e.message || e).slice(0, 150) }); }
    finally { btn.disabled = false; }
  };
  $('hdAll').onclick = async () => {
    if (!R) return;
    const btn = $('hdAll'), o2 = opt(), good = R.orders.filter(ok);
    btn.disabled = true; $('hdMsg').textContent = 'Đang tạo file zip…';
    try {
      const zip = new JSZip(), used = {};
      for (const o of good) { let nm = fileName(o); if (used[nm]) nm = nm.replace(/\.xlsx$/, ` (${++used[nm]}).xlsx`); else used[nm] = 1; zip.file(nm, await build(o, o2)); }
      const t = new Date(), name = `Helpdesk_FORM_5_HP_${p2(t.getDate())}.${p2(t.getMonth() + 1)}.${t.getFullYear()}.zip`;
      save(await zip.generateAsync({ type: 'blob' }), name);
      $('hdMsg').textContent = `Đã tải ${name} (${good.length} file).` + (good.length < R.orders.length ? ` ${R.orders.length - good.length} file lỗi không có trong zip.` : '');
      logHd({ event: 'Tải tất cả FORM_5_HP (zip)', orders: good.length, ok: good.length, names: name });
    } catch (e) { $('hdMsg').textContent = '❌ ' + (e.message || e); }
    finally { btn.disabled = false; }
  };
  window.FFM_hd = { read, convert, build, fileName }; // để kiểm tra
})();
