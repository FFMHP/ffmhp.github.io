/* BẢN THỬ (beta) · Team báo cáo › Báo cáo tracking tình trạng đơn hàng.
   Đầu vào: file "Daily PO Tracking" (sheet Report, tiêu đề ở dòng có "Số PO" + "Tình trạng Xử lý đơn hàng", dòng "Report Date:" ở trên).
   Đầu ra: Bao_cao_Tracking_don_hang_dd.mm.yyyy_HHmm.xlsx (đối chiếu file mẫu 04.12.2026 của anh Tài):
   - Loại hàng: "Hàng Tết" khi Mã vật tư có trong cột Product Code của data/Ma hang Tet.csv, còn lại "Hàng thường"
   - Miền theo Kho xuất hàng: Hateco Long Biên = Bắc, Đà Nẵng = Trung, DC Đồng An + Hyperion = Nam, kho khác = "Khác" (vẫn tính vào TỔNG)
   - Bảng tình trạng (5 trạng thái, bỏ PO hủy/trống): Số đơn = số PO khác nhau; GT đặt = SL đặt × PO Price; GT giao = SL xuất × PO Price
   - Top 10 account: chỉ đơn chưa giao xong (Đang xử lý, Đang nhặt, Đã nhặt, Đang giao), cộng GT giao theo Ngày dự kiến giao
     so với N = Report Date: Trễ (< N), N..N+9, > N+9; xếp theo tổng giảm dần, còn lại gộp "Các account khác"
   - Sheet Total (tình trạng + Top 10), Hàng Tết và Hàng thường (Top 10), Data (dòng gốc + Loại hàng, Miền, GT đặt, GT giao)
   File chỉ xử lý trong trình duyệt. */
(function () {
  const $ = id => document.getElementById(id);
  if (!$('tkDrop')) return;
  const fold = s => String(s == null ? '' : s).normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/đ/g, 'd').replace(/Đ/g, 'D').toLowerCase().replace(/\s+/g, ' ').trim();
  const num = v => typeof v === 'number' ? v : (Number(String(v == null ? '' : v).replace(/[^\d.-]/g, '')) || 0);
  const vnd = v => Math.round(v).toLocaleString('vi-VN');
  const fmtTr = v => { const tr = v / 1e6; return tr >= 1000 ? (Math.round(tr / 100) / 10).toString().replace('.', ',') + ' tỷ' : Math.round(tr) + ' tr'; };
  const el = (t, c, x) => { const e = document.createElement(t); if (c) e.className = c; if (x != null) e.textContent = x; return e; };
  const ST = ['Đang xử lý', 'Đang nhặt hàng', 'Đã nhặt hàng', 'Đang giao hàng', 'Đã giao hàng'];
  const OPEN = new Set(ST.slice(0, 4).map(fold));
  const STF = ST.map(fold);
  const REGS = ['Miền Bắc', 'Miền Trung', 'Miền Nam'];
  const KHO = { 'kho hateco long bien': 'Miền Bắc', 'kho da nang': 'Miền Trung', 'kho dc dong an': 'Miền Nam', 'kho hyperion': 'Miền Nam' };
  const KHO_DEF = { 'Miền Bắc': 'Kho Hateco Long Biên', 'Miền Trung': 'Kho Đà Nẵng', 'Miền Nam': 'Kho DC Đồng An, Kho Hyperion' };
  const TET_FILE = 'Ma hang Tet.csv';
  let files = [], out = null;

  // ---- chọn file ----
  const drop = $('tkDrop'), pick = $('tkFile');
  const setFiles = fl => { fl = [...(fl || [])].filter(f => /\.xlsx?$/i.test(f.name)); if (!fl.length) return; files = fl; $('tkName').textContent = fl.map(f => f.name).join(', '); $('tkGo').disabled = false; $('tkMsg').textContent = ''; };
  drop.onclick = () => pick.click();
  drop.onkeydown = e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); pick.click(); } };
  pick.onchange = () => { setFiles(pick.files); pick.value = ''; };
  drop.addEventListener('dragover', e => { e.preventDefault(); drop.classList.add('over'); });
  drop.addEventListener('dragleave', () => drop.classList.remove('over'));
  drop.addEventListener('drop', e => { e.preventDefault(); drop.classList.remove('over'); setFiles(e.dataTransfer.files); });

  // ---- danh sách mã Tết (data/Ma hang Tet.csv, cột Product Code) ----
  let tetP = null;
  function parseCsv(t) {
    const rows = []; let row = [], cur = '', q = false;
    t = t.replace(/^﻿/, '');
    for (let i = 0; i < t.length; i++) {
      const ch = t[i];
      if (q) { if (ch === '"') { if (t[i + 1] === '"') { cur += '"'; i++; } else q = false; } else cur += ch; }
      else if (ch === '"') q = true;
      else if (ch === ',') { row.push(cur); cur = ''; }
      else if (ch === '\n' || ch === '\r') { if (ch === '\r' && t[i + 1] === '\n') i++; row.push(cur); rows.push(row); row = []; cur = ''; }
      else cur += ch;
    }
    if (cur || row.length) { row.push(cur); rows.push(row); }
    return rows;
  }
  const loadTet = () => tetP = tetP || fetch((window.FFM_DATA_BASE || 'data/') + encodeURIComponent(TET_FILE), { cache: 'no-store' }).then(r => { if (!r.ok) throw new Error(); return r.text(); }).then(t => {
    const rows = parseCsv(t), H = (rows[0] || []).map(fold);
    let c = H.findIndex(x => x === 'product code'); if (c < 0) c = H.findIndex(x => /ma vat tu|product/.test(x));
    if (c < 0) throw new Error();
    const set = new Set(); rows.slice(1).forEach(r => { const k = String(r[c] || '').trim().toUpperCase(); if (k) set.add(k); });
    return set;
  }).catch(() => { tetP = null; throw new Error(`Không tải được danh sách mã Tết (data/${TET_FILE}). Kiểm tra mạng rồi thử lại.`); });

  // ---- đọc file Daily PO Tracking ----
  const DAY0 = Date.UTC(1899, 11, 30);
  const toDate = v => typeof v === 'number' && v > 1000 ? new Date(DAY0 + Math.round(v * 864e5)) : v;
  function parseDmy(s) { const m = String(s || '').match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/); return m ? Math.round((Date.UTC(+m[3], +m[2] - 1, +m[1]) - DAY0) / 864e5) : null; }
  function readFile(buf, name) {
    const wb = XLSX.read(buf, { type: 'array', dense: true });
    const ws = wb.Sheets.Report || wb.Sheets[wb.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: false });
    const h = rows.findIndex(r => r.some(x => fold(x) === 'so po') && r.some(x => /^tinh trang xu ly don hang/.test(fold(x))));
    if (h < 0) throw new Error(`${name}: không thấy dòng tiêu đề (Số PO, Tình trạng Xử lý đơn hàng…). File này có đúng là Daily PO Tracking không?`);
    const head = rows[h].map(x => x == null ? '' : String(x));
    let rep = null;
    rows.slice(0, h).forEach(r => { if (/^report date/.test(fold(r[0]))) rep = typeof r[1] === 'number' ? Math.floor(r[1]) : parseDmy(r[1]); });
    if (rep == null) { const m = name.match(/_(\d{2})\.(\d{2})_\d{4}/), y = name.match(/(\d{2})-(\d{4})/); if (m && y) rep = parseDmy(`${m[1]}/${m[2]}/${y[2]}`); }
    const data = rows.slice(h + 1).filter(r => r && r.some(x => x != null && x !== ''));
    return { head, data, rep };
  }

  function build(parts, tet) {
    const head = parts[0].head, H = head.map(fold);
    const col = re => H.findIndex(x => re.test(x));
    const C = { po: col(/^so po$/), acc: col(/^account$/), mvt: col(/^ma vat tu$/), dat: col(/^so luong tren don hang$/), xuat: col(/^so luong xuat$/), price: col(/^po price$/), kho: col(/^kho xuat hang$/), st: col(/^tinh trang xu ly don hang/), eta: col(/^ngay du kien giao hang/) };
    const miss = Object.entries(C).filter(([, v]) => v < 0).map(([k]) => ({ po: 'Số PO', acc: 'Account', mvt: 'Mã vật tư', dat: 'Số lượng trên đơn hàng', xuat: 'Số lượng xuất', price: 'PO Price', kho: 'Kho xuất hàng', st: 'Tình trạng Xử lý đơn hàng', eta: 'Ngày dự kiến giao hàng' })[k]);
    if (miss.length) throw new Error('File thiếu cột: ' + miss.join(', '));
    parts.slice(1).forEach(p => { if (p.head.map(fold).join('|') !== H.join('|')) throw new Error('Các file chọn không cùng mẫu cột Daily PO Tracking.'); });
    const N = Math.max(...parts.map(p => p.rep).filter(x => x != null));
    if (!isFinite(N)) throw new Error('Không đọc được "Report Date" trong file.');
    const rows = [], khoOf = {}, noEta = { n: 0, v: 0 }, other = {};
    parts.forEach(p => p.data.forEach(r => {
      const kho = String(r[C.kho] == null ? '' : r[C.kho]).trim(), reg = KHO[fold(kho)] || 'Khác';
      const loai = tet.has(String(r[C.mvt] == null ? '' : r[C.mvt]).trim().toUpperCase()) ? 'Hàng Tết' : 'Hàng thường';
      const price = num(r[C.price]), dat = num(r[C.dat]) * price, giao = num(r[C.xuat]) * price;
      const stf = fold(r[C.st]), si = STF.indexOf(stf);
      const eta = typeof r[C.eta] === 'number' ? Math.floor(r[C.eta]) : parseDmy(r[C.eta]);
      const o = { r, loai, reg, po: String(r[C.po] == null ? '' : r[C.po]).trim(), acc: String(r[C.acc] == null ? '' : r[C.acc]).trim() || '(trống)', si, open: OPEN.has(stf), dat, giao, eta };
      if (reg !== 'Khác') { khoOf[reg] = khoOf[reg] || {}; khoOf[reg][kho] = (khoOf[reg][kho] || 0) + 1; } else if (si >= 0) { other[kho || '(trống)'] = (other[kho || '(trống)'] || 0) + 1; }
      if (o.open && eta == null) { noEta.n++; noEta.v += giao; }
      rows.push(o);
    }));
    const khoTxt = reg => { const k = khoOf[reg]; return 'Kho: ' + (k ? Object.entries(k).sort((a, b) => b[1] - a[1]).map(x => x[0]).join(', ') : KHO_DEF[reg]); };
    const status = list => {
      const S = ST.map(() => ({ po: new Set(), dat: 0, giao: 0 })), all = new Set();
      list.forEach(o => { if (o.si < 0) return; const s = S[o.si]; s.po.add(o.po); s.dat += o.dat; s.giao += o.giao; all.add(o.po); });
      return { rows: S.map((s, i) => ({ label: ST[i], n: s.po.size, dat: s.dat, giao: s.giao })), n: all.size };
    };
    const top = list => {
      const A = new Map();
      list.forEach(o => {
        if (!o.open || o.eta == null) return;
        const k = o.eta - N, b = k < 0 ? 0 : (k > 9 ? 11 : k + 1);
        let a = A.get(o.acc); if (!a) A.set(o.acc, a = { acc: o.acc, v: new Array(12).fill(0), t: 0 });
        a.v[b] += o.giao; a.t += o.giao;
      });
      const all = [...A.values()].sort((x, y) => y.t - x.t), rest = { acc: 'Các account khác', v: new Array(12).fill(0), t: 0 };
      all.slice(10).forEach(a => { a.v.forEach((x, i) => { rest.v[i] += x; }); rest.t += a.t; });
      return all.slice(0, 10).concat([rest]);
    };
    const sub = f => { const L = rows.filter(f); return { all: status(L), reg: REGS.map(g => ({ reg: g, kho: khoTxt(g), st: status(L.filter(o => o.reg === g)), top: top(L.filter(o => o.reg === g)) })) }; };
    return { head, C, N, rows, noEta, other, T: sub(() => true), tet: sub(o => o.loai === 'Hàng Tết'), thg: sub(o => o.loai === 'Hàng thường'), nTet: rows.filter(o => o.loai === 'Hàng Tết').length };
  }

  // ---- ghi Excel (định dạng theo file mẫu) ----
  const TEAL = 'FF1F6E78', TEAL2 = 'FF2E8B96', SOFT = 'FFDDEBEE', GOLD = 'FFF2C14E';
  const thin = { style: 'thin', color: { argb: 'FFBFBFBF' } }, BOX = { top: thin, bottom: thin, left: thin, right: thin };
  const fill = c => ({ type: 'pattern', pattern: 'solid', fgColor: { argb: c } });
  const L = i => String.fromCharCode(65 + i);
  const ddmm = s => { const d = new Date(DAY0 + s * 864e5); return String(d.getUTCDate()).padStart(2, '0') + '/' + String(d.getUTCMonth() + 1).padStart(2, '0'); };
  function summarySheet(wb, name, title, S, R, withStatus) {
    const ws = wb.addWorksheet(name, { views: [{ state: 'frozen', xSplit: 1, ySplit: 0 }] });
    [34, 14, 16, 20, 14, 18, 12.6, 16, 14, 13, 14, 13, 13, 16].forEach((w, i) => { ws.getColumn(i + 1).width = w; });
    let r = 1;
    const put = (a, v, st) => { const c = ws.getCell(a); c.value = v; if (st) Object.assign(c, st); return c; };
    const h1 = (row, text, sz) => { put('A' + row, text, { font: { bold: true, size: sz, color: { argb: TEAL } } }); ws.getRow(row).height = sz >= 14 ? 18.5 : 15.5; };
    const regHead = (row, reg, kho) => { put('A' + row, reg, { font: { bold: true, size: 12 }, fill: fill(GOLD) }); put('B' + row, kho, { font: { size: 9, color: { argb: 'FF595959' } } }); ws.getRow(row).height = 15.5; };
    if (title) { h1(1, title, 14); r = 5; }
    const stTable = (row, st) => {
      ['Tình trạng xử lý đơn hàng', 'Số đơn (PO)', 'Giá trị đặt hàng (SL đặt × PO Price)', 'Giá trị giao hàng (SL xuất × PO Price)', '% Số đơn', 'Tỷ lệ đáp ứng (GT giao / GT đặt)'].forEach((t, i) => put(L(i) + row, t, { font: { bold: true, color: { argb: 'FFFFFFFF' } }, fill: fill(TEAL), alignment: { horizontal: 'center', vertical: 'middle', wrapText: true }, border: BOX }));
      ws.getRow(row).height = 45;
      const a = row + 1, z = row + 5, sumN = st.rows.reduce((s, x) => s + x.n, 0);
      st.rows.forEach((x, i) => {
        const y = a + i;
        put('A' + y, x.label, { numFmt: '@', border: BOX });
        put('B' + y, x.n, { numFmt: '#,##0', border: BOX });
        put('C' + y, x.dat, { numFmt: '#,##0', border: BOX });
        put('D' + y, x.giao, { numFmt: '#,##0', border: BOX });
        put('E' + y, { formula: `IFERROR(B${y}/SUM(B$${a}:B$${z}),0)`, result: sumN ? x.n / sumN : 0 }, { numFmt: '0.0%', border: BOX });
        put('F' + y, { formula: `IFERROR(D${y}/C${y},0)`, result: x.dat ? x.giao / x.dat : 0 }, { numFmt: '0.0%', border: BOX });
      });
      const t = z + 1, td = st.rows.reduce((s, x) => s + x.dat, 0), tg = st.rows.reduce((s, x) => s + x.giao, 0);
      const ts = { font: { bold: true }, fill: fill(SOFT), border: BOX };
      put('A' + t, 'TỔNG', Object.assign({ numFmt: '@' }, ts));
      put('B' + t, st.n, Object.assign({ numFmt: '#,##0' }, ts));
      put('C' + t, { formula: `SUM(C${a}:C${z})`, result: td }, Object.assign({ numFmt: '#,##0' }, ts));
      put('D' + t, { formula: `SUM(D${a}:D${z})`, result: tg }, Object.assign({ numFmt: '#,##0' }, ts));
      put('E' + t, { formula: `SUM(E${a}:E${z})`, result: sumN ? 1 : 0 }, Object.assign({ numFmt: '0.0%' }, ts));
      put('F' + t, { formula: `IFERROR(D${t}/C${t},0)`, result: td ? tg / td : 0 }, Object.assign({ numFmt: '0.0%' }, ts));
      return t;
    };
    const topTable = (row, reg, list) => {
      const heads = ['Account (Top 10 theo giá trị giao hàng)', 'Trễ (< N)'].concat([...Array(10)].map((_, k) => `${k ? 'N+' + k : 'N'}\n${ddmm(R.N + k)}`), ['> N+9', 'Tổng']);
      heads.forEach((t, i) => put(L(i) + row, t, { font: { bold: true, color: { argb: 'FFFFFFFF' } }, fill: fill(i === 0 || i === 13 ? TEAL : TEAL2), alignment: { horizontal: 'center', vertical: 'middle', wrapText: true }, border: BOX }));
      ws.getRow(row).height = 32;
      const a = row + 1;
      list.forEach((x, i) => {
        const y = a + i;
        put('A' + y, x.acc, { numFmt: '@', border: BOX });
        x.v.forEach((v, j) => put(L(j + 1) + y, v ? Math.round(v * 1e4) / 1e4 : null, { numFmt: '#,##0', border: BOX }));
        put('N' + y, { formula: `SUM(B${y}:M${y})`, result: x.t }, { numFmt: '#,##0', font: { bold: true }, border: BOX });
      });
      const z = a + list.length - 1, t = z + 1, ts = { font: { bold: true }, fill: fill(SOFT), border: BOX, numFmt: '#,##0' };
      put('A' + t, 'Tổng ' + reg, Object.assign({}, ts, { numFmt: '@' }));
      for (let j = 1; j <= 13; j++) { const c = L(j); put(c + t, { formula: `SUM(${c}${a}:${c}${z})`, result: j === 13 ? list.reduce((s, x) => s + x.t, 0) : list.reduce((s, x) => s + x.v[j - 1], 0) }, ts); }
      return t;
    };
    if (withStatus) {
      r = stTable(r, S.all) + 3;
      h1(r, 'TÌNH TRẠNG ĐƠN HÀNG THEO MIỀN', 12); r += 2;
      S.reg.forEach(g => { regHead(r, g.reg, g.kho); r = stTable(r + 1, g.st) + 2; });
      r += 1;
    }
    h1(r, 'TOP 10 ACCOUNT CÓ GIÁ TRỊ GIAO HÀNG CAO NHẤT THEO NGÀY DỰ KIẾN GIAO HÀNG', 12); r += 2;
    S.reg.forEach(g => { regHead(r, g.reg, g.kho); r = topTable(r + 1, g.reg, g.top) + 2; });
    return ws;
  }
  async function toXlsx(R) {
    await window.FFM_loadExcelJS();
    const wb = new ExcelJS.Workbook();
    summarySheet(wb, 'Total', 'BÁO CÁO TRACKING TÌNH TRẠNG ĐƠN HÀNG - TOTAL', R.T, R, true);
    summarySheet(wb, 'Hàng Tết', 'BÁO CÁO TRACKING TÌNH TRẠNG ĐƠN HÀNG - HÀNG TẾT', R.tet, R, false);
    summarySheet(wb, 'Hàng thường', 'BÁO CÁO TRACKING TÌNH TRẠNG ĐƠN HÀNG - HÀNG THƯỜNG', R.thg, R, false);
    // Data: Loại hàng, Miền, các cột gốc, Giá trị đặt hàng, Giá trị giao hàng
    const ds = wb.addWorksheet('Data', { views: [{ state: 'frozen', ySplit: 1 }] });
    const head = ['Loại hàng', 'Miền'].concat(R.head, ['Giá trị đặt hàng', 'Giá trị giao hàng']);
    const dateCols = R.head.map((h, i) => /^ngay/.test(fold(h)) ? i : -1).filter(i => i >= 0);
    ds.addRow(head);
    ds.getRow(1).eachCell(c => { c.font = { bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = fill(TEAL); c.alignment = { vertical: 'middle', wrapText: true }; });
    ds.getRow(1).height = 30;
    R.rows.forEach(o => {
      const v = [o.loai, o.reg];
      for (let i = 0; i < R.head.length; i++) { const x = o.r[i]; v.push(x == null || x === '' ? null : x); }
      dateCols.forEach(i => { v[i + 2] = toDate(v[i + 2]); });
      v.push(o.dat, o.giao);
      ds.addRow(v);
    });
    dateCols.forEach(i => { ds.getColumn(i + 3).numFmt = 'dd/mm/yyyy'; ds.getColumn(i + 3).width = 12; });
    ds.getColumn(1).width = 12; ds.getColumn(2).width = 11;
    [head.length - 1, head.length].forEach(c => { ds.getColumn(c).numFmt = '#,##0'; ds.getColumn(c).width = 16; });
    ds.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1 + R.rows.length, column: head.length } };
    wb.calcProperties = Object.assign({}, wb.calcProperties, { fullCalcOnLoad: true });
    const buf = await wb.xlsx.writeBuffer();
    const d = new Date(DAY0 + R.N * 864e5), now = new Date(), p2 = x => String(x).padStart(2, '0');
    const name = `Bao_cao_Tracking_don_hang_${p2(d.getUTCDate())}.${p2(d.getUTCMonth() + 1)}.${d.getUTCFullYear()}_${p2(now.getHours())}${p2(now.getMinutes())}.xlsx`;
    return { blob: new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), name };
  }

  // ---- hiển thị ----
  function show(R) {
    const box = $('tkOut'); box.innerHTML = ''; box.hidden = false;
    const warn = [];
    if (R.noEta.n) warn.push(`${R.noEta.n} dòng chưa giao xong nhưng không có "Ngày dự kiến giao hàng" (${fmtTr(R.noEta.v)}): không vào bảng Top 10.`);
    if (!R.nTet) warn.push('Không có dòng nào là Hàng Tết: kiểm tra danh sách mã Tết trong dữ liệu web còn đúng mùa không.');
    if (warn.length) { const w = el('div', 'rp-warn'); warn.forEach(t => w.append(el('p', 'rp-w-h', '⚠ ' + t))); box.append(w); }
    const T = R.T.all, sumD = T.rows.reduce((s, x) => s + x.dat, 0), sumG = T.rows.reduce((s, x) => s + x.giao, 0);
    const open = T.rows.slice(0, 4).reduce((s, x) => s + x.n, 0), late = R.T.reg.reduce((s, g) => s + g.top.reduce((t, a) => t + a.v[0], 0), 0);
    const kpi = el('div', 'rp-kpi');
    const k = (lab, v, sub) => { const d = el('div', 'tile'); d.append(el('small', '', lab), el('b', '', v)); if (sub) d.append(el('small', 'note', sub)); kpi.append(d); };
    k('Tổng số đơn (PO)', T.n.toLocaleString('vi-VN'), `${R.rows.length.toLocaleString('vi-VN')} dòng · ngày N = ${ddmm(R.N)}`);
    k('Tỷ lệ đáp ứng', (sumD ? Math.round(sumG / sumD * 1000) / 10 : 0).toString().replace('.', ',') + '%', `giao ${fmtTr(sumG)} / đặt ${fmtTr(sumD)}`);
    k('Đơn chưa giao xong', open.toLocaleString('vi-VN') + ' PO', 'đang xử lý, đang nhặt, đã nhặt, đang giao');
    k('Giao trễ (< N)', fmtTr(late), 'giá trị giao của đơn chưa giao xong');
    box.append(kpi);
    [['Toàn quốc', T]].concat(R.T.reg.map(g => [g.reg, g.st])).forEach(([name, st]) => {
      const wrap = el('div', 'rp-tbl'); wrap.append(el('h3', '', name));
      const tb = el('table'), th = el('tr');
      ['Tình trạng', 'Số PO', 'GT đặt', 'GT giao', 'Đáp ứng'].forEach(x => th.append(el('th', '', x))); tb.append(th);
      const td = st.rows.reduce((s, x) => s + x.dat, 0), tg = st.rows.reduce((s, x) => s + x.giao, 0);
      st.rows.concat([{ label: 'TỔNG', n: st.n, dat: td, giao: tg, tot: 1 }]).forEach(x => {
        const tr = el('tr', x.tot ? 'tot' : '');
        tr.append(el('td', '', x.label), el('td', 'n', x.n.toLocaleString('vi-VN')), el('td', 'n', vnd(x.dat)), el('td', 'n', vnd(x.giao)), el('td', 'n', x.dat ? (Math.round(x.giao / x.dat * 1000) / 10).toString().replace('.', ',') + '%' : ''));
        tb.append(tr);
      });
      const sc = el('div', 'tbl-scroll'); sc.append(tb); wrap.append(sc); box.append(wrap);
    });
  }

  function logTk(d) {
    const API = window.FFM_API; if (!/^https:/.test(API || '')) return;
    try { fetch(API, { method: 'POST', mode: 'no-cors', keepalive: true, headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify(Object.assign({ team: 'khac', user: ($('who').value || '').trim(), acct: 'TRACKING DON HANG', files: files.length, ver: ($('ver').textContent || '').replace('Phiên bản ', '') }, d)) }).catch(() => {}); } catch (e) {}
  }
  async function run(list) {
    const tet = await loadTet();
    const parts = [];
    for (const f of list) { $('tkMsg').textContent = `Đang đọc ${f.name}…`; await new Promise(ok => setTimeout(ok, 30)); parts.push(readFile(new Uint8Array(await f.arrayBuffer()), f.name)); }
    const R = build(parts, tet);
    $('tkMsg').textContent = `Đang tạo file Excel (${R.rows.length.toLocaleString('vi-VN')} dòng, có thể mất khoảng nửa phút)…`;
    await new Promise(ok => setTimeout(ok, 30));
    const o = await toXlsx(R);
    return { R, out: o };
  }
  window.FFM_TRK = { run, build, readFile, loadTet };
  $('tkGo').onclick = async () => {
    if (!files.length) return;
    if (!($('who').value || '').trim()) { $('tkMsg').textContent = 'Nhập tên của bạn (góc trên bên phải) trước khi chạy báo cáo.'; window.FFM_askName && window.FFM_askName(); return; }
    const btn = $('tkGo'); btn.disabled = true; $('tkDl').hidden = true; $('tkOut').hidden = true;
    const names = files.map(f => f.name).join(', ');
    try {
      const x = await run(files); out = x.out;
      show(x.R);
      $('tkMsg').textContent = `Đọc ${x.R.rows.length.toLocaleString('vi-VN')} dòng, ${x.R.T.all.n.toLocaleString('vi-VN')} PO. Bấm "Tải" để lấy file.`;
      $('tkDl').hidden = false; $('tkDl').textContent = '⬇ Tải ' + out.name;
      logTk({ event: 'Báo cáo tracking đơn hàng', orders: x.R.T.all.n, ok: 1, names: `${names} | N=${ddmm(x.R.N)} | ${x.R.rows.length} dòng` });
    } catch (e) {
      $('tkMsg').textContent = '❌ ' + (e.message || e);
      logTk({ event: 'Báo cáo tracking đơn hàng', ok: 0, err: 1, names: `${names} | lỗi: ${String(e.message || e).slice(0, 150)}` });
    } finally { btn.disabled = false; }
  };
  $('tkDl').onclick = () => { if (!out) return; logTk({ event: 'Tải báo cáo tracking đơn hàng', names: out.name }); const a = document.createElement('a'); a.href = URL.createObjectURL(out.blob); a.download = out.name; document.body.append(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 2000); };
})();
