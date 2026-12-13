/**
 * KQBH – Phần mềm theo dõi kết quả bán hàng KV Bắc Giang
 * - doGet : mở app cho mọi người (không cần đăng nhập)
 * - doPost: nhận số liệu do kqbh.py trên máy gửi lên, ghi vào Google Sheet
 * Sheet chỉ chứa MÃ CNKD/NVQL và số liệu chỉ tiêu – không có họ tên, SĐT khách hàng.
 */
const SHEET_ID = '1sGKMbXkPW0fTOz5GJShnRfpdBNWaPknofL-sDoVyBnA';
const TOKEN    = 'kqbh-4742f58105ecd6cc';          // phải giống TOKEN trong cau_hinh.json
const GIU_LICH_SU_NGAY = 100;          // giữ lịch sử khoảng 3 tháng

function doGet(e) {
  const tvv = e && e.parameter && e.parameter.p === 'tvv';
  return HtmlService.createHtmlOutputFromFile(tvv ? 'Tvv' : 'Index')
    .setTitle(tvv ? 'TVV Bắc Giang' : 'KQ Bán hàng')
    .setFaviconUrl('https://lh3.googleusercontent.com/d/1eNLAbYFxQoyqsGJqpk_WjCxHc_UamRem#.png')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .addMetaTag('mobile-web-app-capable', 'yes')
    .addMetaTag('apple-mobile-web-app-capable', 'yes')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ================= NHẬN SỐ LIỆU TỪ MÁY ================= */
function doPost(e) {
  const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return out({ok: false, loi: 'Dữ liệu gửi lên không hợp lệ'}); }
  if (b.token !== TOKEN) return out({ok: false, loi: 'Sai TOKEN'});
  if (b.loai) { try { return out(quanTri_(b)); } catch (err) { return out({ok: false, loi: String(err)}); } }
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const m = b.meta || {};
    m.CAP_NHAT = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'HH:mm dd/MM/yyyy');
    write_(ss, 'META', [['KHOA', 'GIA_TRI']].concat(Object.keys(m).map(k => [k, m[k]])));
    write_(ss, 'KQ', b.kq);
    write_(ss, 'TONG', b.tong);
    write_(ss, 'DM', b.dm);
    write_(ss, 'NGUON', b.nguon);
    if (b.dgr) writeJson_(ss, 'DGR', b.dgr);
    if (b.kpi) writeJson_(ss, 'KPI_BO', b.kpi);
    if ('kpi_vtt' in b) {                       // KPI chính thức (công khai) + phí khuyến khích (chỉ trả về cho đúng TVV / NVQL đã đăng nhập)
      const kv = b.kpi_vtt || {};
      writeJson_(ss, 'KPI_VTT', kv.cnkd ? {ngay: kv.ngay || {}, cnkd: kv.cnkd || {}, nvql: kv.nvql || {}} : {});
      writeJson_(ss, 'KPI_TIEN', kv.pkk ? {ngay: (kv.ngay || {}).PKK || '', ds: kv.pkk} : {});
    }
    // Lịch sử: thay số của đúng ngày báo cáo, giữ các ngày khác
    const sh = ss.getSheetByName('LICH_SU') || ss.insertSheet('LICH_SU');
    let old = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 4).getDisplayValues() : [];
    const han = new Date(); han.setDate(han.getDate() - GIU_LICH_SU_NGAY);
    old = old.filter(r => r[0] && r[0] !== m.NGAY && toDate_(r[0]) >= han);
    write_(ss, 'LICH_SU', [['NGAY', 'MA_DV', 'MA_CT', 'TH']].concat(old, (b.lich_su || []).map(r => r.map(String))));
    clearCache_();
    return out({ok: true, dong: (b.kq || []).length - 1});
  } catch (err) {
    return out({ok: false, loi: String(err)});
  } finally { lock.releaseLock(); }
}

function write_(ss, name, rows) {
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.clearContents();
  if (!rows || !rows.length) return;
  const w = Math.max.apply(null, rows.map(r => r.length));
  const data = rows.map(r => { const x = r.map(v => v === null || v === undefined ? '' : String(v)); while (x.length < w) x.push(''); return x; });
  sh.getRange(1, 1, data.length, w).setNumberFormat('@STRING@').setValues(data);
}

function toDate_(s) { const p = String(s).split('/'); return new Date(+p[2], +p[1] - 1, +p[0]); }

/* ================= CACHE (chia nhỏ vì giới hạn 100KB/khóa) ================= */
function putBig_(key, str) {
  const c = CacheService.getScriptCache(), n = Math.ceil(str.length / 90000), o = {};
  for (let i = 0; i < n; i++) o[key + '_' + i] = str.substr(i * 90000, 90000);
  o[key + '_n'] = String(n);
  try { c.putAll(o, 600); } catch (e) {}
}
function getBig_(key) {
  const c = CacheService.getScriptCache(), n = +c.get(key + '_n');
  if (!n) return null;
  const keys = []; for (let i = 0; i < n; i++) keys.push(key + '_' + i);
  const got = c.getAll(keys); let s = '';
  for (const k of keys) { if (got[k] == null) return null; s += got[k]; }
  return s;
}
function clearCache_() {
  const c = CacheService.getScriptCache(); c.remove('data_n');
  PropertiesService.getScriptProperties().setProperty('ver', String(Date.now()));
}

/* ================= APP ĐỌC SỐ LIỆU ================= */
function read_(ss, name) {
  const sh = ss.getSheetByName(name);
  return (!sh || sh.getLastRow() < 1) ? [] : sh.getDataRange().getDisplayValues();
}

function getData() {
  const hit = getBig_('data');
  if (hit) return hit;
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const meta = {};
  read_(ss, 'META').slice(1).forEach(r => { if (r[0]) meta[r[0]] = r[1]; });
  const s = JSON.stringify({meta: meta, kq: read_(ss, 'KQ'), tong: read_(ss, 'TONG'), dm: read_(ss, 'DM'), nguon: read_(ss, 'NGUON'), dgr: readJson_(ss, 'DGR', []), kpi: readJson_(ss, 'KPI_BO', null), kv: readJson_(ss, 'KPI_VTT', null)});
  putBig_('data', s);
  return s;
}

function writeJson_(ss, name, obj) {
  const js = JSON.stringify(obj), ch = [[name]];
  for (let i = 0; i < js.length; i += 45000) ch.push(['~' + js.substr(i, 45000)]);
  write_(ss, name, ch);
}
function readJson_(ss, name, def) {
  const r = read_(ss, name).slice(1).map(x => String(x[0]).slice(1)).join('');
  try { return r ? JSON.parse(r) : def; } catch (e) { return def; }
}

/** Diễn biến TH theo ngày của 1 đơn vị trong tháng đang báo cáo */
function getTrend(ma) {
  const ver = PropertiesService.getScriptProperties().getProperty('ver') || '0';
  const key = 'tr_' + ver + '_' + ma;
  const c = CacheService.getScriptCache(), hit = c.get(key);
  if (hit) return hit;
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const meta = {}; read_(ss, 'META').slice(1).forEach(r => { if (r[0]) meta[r[0]] = r[1]; });
  const thang = meta.THANG || '';
  const rows = read_(ss, 'LICH_SU').slice(1).filter(r => r[1] === ma && r[0].slice(3) === thang).map(r => [r[0], r[2], r[3]]);
  const s = JSON.stringify(rows);
  try { c.put(key, s, 600); } catch (e) {}
  return s;
}

/* =====================================================================
 *  PHẦN 2: NGHIỆP VỤ MỚI · GIAO VIỆC · APP TVV (đăng nhập mã TVV + PIN)
 *  Sheet NV, NV_DOC, VIEC, TVV_PIN – chỉ có MÃ TVV, không có họ tên/SĐT.
 * ===================================================================== */
const COT = {
  NV:      ['ID', 'NGAY', 'TIEU_DE', 'LOAI', 'TOM_TAT', 'NOI_DUNG', 'CAU_HOI', 'HAN', 'DOI_TUONG', 'TRANG_THAI', 'TEP', 'TAO'],
  NV_DOC:  ['ID_NV', 'MA', 'DOC_LUC', 'DIEM', 'SO_CAU', 'TRA_LOI_LUC'],
  VIEC:    ['ID', 'NGAY', 'MA', 'NOI_DUNG', 'HAN', 'NGUOI_GIAO', 'TRANG_THAI', 'GHI_CHU', 'CAP_NHAT'],
  TVV_PIN: ['MA', 'HASH', 'NGAY', 'NGUOI'],
  TEP:     ['ID', 'TEN', 'MIME', 'PHAN', 'DU_LIEU']
};
const bayGio_ = () => Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'HH:mm dd/MM/yyyy');

function bang_(ss, ten) {
  let sh = ss.getSheetByName(ten);
  if (!sh) { sh = ss.insertSheet(ten); sh.getRange(1, 1, 1, COT[ten].length).setValues([COT[ten]]); }
  return sh;
}
function docBang_(ss, ten) {
  const sh = bang_(ss, ten), n = sh.getLastRow();
  if (n < 2) return [];
  const h = COT[ten];
  return sh.getRange(2, 1, n - 1, h.length).getDisplayValues().map((r, i) => { const o = {_row: i + 2}; h.forEach((k, j) => o[k] = r[j]); return o; });
}
function ghiDong_(sh, ten, row, o) {
  const v = COT[ten].map(k => o[k] === undefined || o[k] === null ? '' : String(o[k]));
  const rg = sh.getRange(row, 1, 1, v.length); rg.setNumberFormat('@STRING@'); rg.setValues([v]);
}
function themDong_(ss, ten, o) { const sh = bang_(ss, ten); ghiDong_(sh, ten, sh.getLastRow() + 1, o); }
function boCacheNV_() { CacheService.getScriptCache().remove('nv_cong_khai'); }

function biMat_() {
  const p = PropertiesService.getScriptProperties();
  let k = p.getProperty('TVV_SECRET');
  if (!k) { k = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('TVV_SECRET', k); }
  return k;
}
function bam_(s) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(s, biMat_())).replace(/=+$/, '');
}

/* ---------- Quản trị (phần mềm máy tính gửi lên, có TOKEN) ---------- */
function quanTri_(b) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try { return quanTriKhongKhoa_(SpreadsheetApp.openById(SHEET_ID), b); } finally { lock.releaseLock(); }
}
function quanTriKhongKhoa_(ss, b) {
  {
    switch (b.loai) {
      case 'nv_luu': {                         // thêm / sửa / ẩn nghiệp vụ
        const n = b.nv; if (!n) return {ok: false, loi: 'Thiếu dữ liệu'};
        const sh = bang_(ss, 'NV'), ds = docBang_(ss, 'NV');
        if (n.CAU_HOI !== undefined && typeof n.CAU_HOI !== 'string') n.CAU_HOI = JSON.stringify(n.CAU_HOI || []);
        if (n.TEP !== undefined && typeof n.TEP !== 'string') n.TEP = JSON.stringify(n.TEP || []);
        const cu = n.ID && ds.find(x => x.ID === n.ID);
        if (!cu && !n.TIEU_DE) return {ok: false, loi: 'Thiếu tiêu đề'};
        if (cu) { ghiDong_(sh, 'NV', cu._row, Object.assign({}, cu, n)); }
        else { n.ID = 'NV' + Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyMMddHHmmss'); n.NGAY = n.NGAY || bayGio_(); n.TRANG_THAI = n.TRANG_THAI || 'PH'; ghiDong_(sh, 'NV', sh.getLastRow() + 1, n); }
        boCacheNV_();
        return {ok: true, id: n.ID};
      }
      case 'viec_giao': {                      // giao việc cho nhiều TVV
        const sh = bang_(ss, 'VIEC'), goc = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyMMddHHmmss');
        const rows = (b.viec || []).map((v, i) => { const o = Object.assign({}, v, {ID: 'V' + goc + '_' + i, NGAY: bayGio_(), TRANG_THAI: 'Mới', GHI_CHU: '', CAP_NHAT: ''}); return COT.VIEC.map(k => String(o[k] || '')); });
        if (rows.length) { const rg = sh.getRange(sh.getLastRow() + 1, 1, rows.length, COT.VIEC.length); rg.setNumberFormat('@STRING@'); rg.setValues(rows); }
        return {ok: true, so: rows.length};
      }
      case 'viec_sua': {                       // NVQL đổi trạng thái / xóa việc
        const sh = bang_(ss, 'VIEC'), ds = docBang_(ss, 'VIEC'), v = ds.find(x => x.ID === b.id);
        if (!v) return {ok: false, loi: 'Không thấy việc ' + b.id};
        if (b.xoa) sh.deleteRow(v._row);
        else ghiDong_(sh, 'VIEC', v._row, Object.assign(v, b.sua || {}, {CAP_NHAT: bayGio_()}));
        return {ok: true};
      }
      case 'pin_dat': {                        // đặt PIN cho TVV: [{ma, pin}]
        const sh = bang_(ss, 'TVV_PIN'), ds = docBang_(ss, 'TVV_PIN');
        (b.ds || []).forEach(p => {
          const ma = String(p.ma).toUpperCase().trim(), o = {MA: ma, HASH: bam_('pin|' + ma + '|' + String(p.pin).trim()), NGAY: bayGio_(), NGUOI: 'PC'};
          const cu = ds.find(x => x.MA === ma);
          if (cu) ghiDong_(sh, 'TVV_PIN', cu._row, o); else { ghiDong_(sh, 'TVV_PIN', sh.getLastRow() + 1, o); ds.push(Object.assign(o, {_row: sh.getLastRow()})); }
        });
        return {ok: true, so: (b.ds || []).length};
      }
      case 'tep_luu': {                        // tệp đính kèm nghiệp vụ (ảnh, PDF, Excel, bảng) – cắt nhỏ 45.000 ký tự/ô
        const sh = bang_(ss, 'TEP'), id = 'T' + Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyMMddHHmmss') + Math.floor(Math.random() * 1e4);
        const d = String(b.data || ''), rows = [];
        for (let i = 0; i * 45000 < d.length || i === 0; i++) rows.push([id, String(b.ten || ''), String(b.mime || ''), String(i), d.substr(i * 45000, 45000)]);
        const rg = sh.getRange(sh.getLastRow() + 1, 1, rows.length, 5); rg.setNumberFormat('@STRING@'); rg.setValues(rows);
        return {ok: true, id: id, phan: rows.length};
      }
      case 'tong_hop':                          // phần mềm máy tính lấy về để theo dõi
        return {ok: true, nv: docBang_(ss, 'NV'), doc: docBang_(ss, 'NV_DOC'), viec: docBang_(ss, 'VIEC'),
                pin: docBang_(ss, 'TVV_PIN').map(x => ({MA: x.MA, NGAY: x.NGAY, NGUOI: x.NGUOI}))};
      default: return {ok: false, loi: 'Không rõ loại ' + b.loai};
    }
  }
}

/* ---------- App TVV (gọi qua google.script.run) ---------- */
function tvvDangNhap(ma, pin) {
  ma = String(ma || '').toUpperCase().trim(); pin = String(pin || '').trim();
  const c = CacheService.getScriptCache(), kSai = 'sai_' + ma, sai = +(c.get(kSai) || 0);
  if (sai >= 5) return {ok: false, loi: 'Nhập sai quá 5 lần. Thử lại sau 15 phút hoặc nhờ NVQL cấp lại PIN.'};
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const p = docBang_(ss, 'TVV_PIN').find(x => x.MA === ma);
  if (!p) return {ok: false, loi: 'Mã ' + ma + ' chưa được cấp PIN. Liên hệ NVQL.'};
  if (p.HASH !== bam_('pin|' + ma + '|' + pin)) { c.put(kSai, String(sai + 1), 900); return {ok: false, loi: 'Sai mã PIN'}; }
  c.remove(kSai);
  const het = Date.now() + 90 * 864e5, goc = ma + '.' + het;
  return {ok: true, ma: ma, tk: goc + '.' + bam_('tk|' + goc + '|' + p.HASH.slice(0, 8))};
}
function xacThuc_(ss, tk) {
  const a = String(tk || '').split('.');
  if (a.length !== 3 || +a[1] < Date.now()) throw 'HET_PHIEN';
  const p = docBang_(ss, 'TVV_PIN').find(x => x.MA === a[0]);
  if (!p || bam_('tk|' + a[0] + '.' + a[1] + '|' + p.HASH.slice(0, 8)) !== a[2]) throw 'HET_PHIEN';
  return a[0];
}
function goi_(tk, fn) {
  try { const ss = SpreadsheetApp.openById(SHEET_ID); return JSON.stringify(fn(ss, xacThuc_(ss, tk))); }
  catch (e) { return JSON.stringify({ok: false, loi: String(e), het: String(e) === 'HET_PHIEN'}); }
}
function nvCongKhai_(ss) {
  const c = CacheService.getScriptCache(), hit = c.get('nv_cong_khai');
  if (hit) return JSON.parse(hit);
  const ds = docBang_(ss, 'NV').filter(x => x.TRANG_THAI !== 'AN').map(x => {
    let ch = []; try { ch = JSON.parse(x.CAU_HOI || '[]'); } catch (e) {}
    return {ID: x.ID, NGAY: x.NGAY, TIEU_DE: x.TIEU_DE, LOAI: x.LOAI, TOM_TAT: x.TOM_TAT, NOI_DUNG: x.NOI_DUNG, HAN: x.HAN, DOI_TUONG: x.DOI_TUONG, TAO: x.TAO,
            CAU_HOI: ch.map(q => ({h: q.h, a: q.a})), TEP: (() => { try { return JSON.parse(x.TEP || '[]'); } catch (e) { return []; } })()};         // không gửi đáp án đúng xuống máy TVV
  }).reverse();
  try { c.put('nv_cong_khai', JSON.stringify(ds), 600); } catch (e) {}
  return ds;
}
function vaiTro_(so, ma) {
  const kq = so.kq || [], h = kq[0] || [], iMa = h.indexOf('MA_DV'), iLoai = h.indexOf('LOAI'), iNv = h.indexOf('NVQL');
  const laNhom = kq.some(r => r[iMa] === ma && r[iLoai] === 'NHOM');
  const doi = laNhom ? [...new Set(kq.filter(r => r[iLoai] === 'CNKD' && r[iNv] === ma).map(r => r[iMa]))] : [];
  return {vai: laNhom ? 'NVQL' : 'TVV', doi: doi};
}
function tvvDuLieu(tk) {
  return goi_(tk, (ss, ma) => {
    const so = JSON.parse(getData()), vt = vaiTro_(so, ma), ai = new Set(vt.doi.concat([ma]));
    const docAll = docBang_(ss, 'NV_DOC'), doc = docAll.filter(x => x.MA === ma);
    const viec = docBang_(ss, 'VIEC').filter(x => ai.has(x.MA)).map(x => { delete x._row; return x; }).reverse();
    const nv = nvCongKhai_(ss).map(n => { const d = doc.find(x => x.ID_NV === n.ID); return Object.assign({}, n, {DOC: d ? d.DOC_LUC : '', DIEM: d ? d.DIEM : '', SO_CAU: d ? d.SO_CAU : ''}); });
    const docDoi = vt.vai === 'NVQL' ? docAll.filter(x => vt.doi.includes(x.MA)).map(x => ({ID_NV: x.ID_NV, MA: x.MA, DOC_LUC: x.DOC_LUC, DIEM: x.DIEM, SO_CAU: x.SO_CAU})) : [];
    const tien = readJson_(ss, 'KPI_TIEN', {}), kk = {};
    if (tien && tien.ds) ai.forEach(u => { if (tien.ds[u]) kk[u] = tien.ds[u]; });
    return {ok: true, ma: ma, vai: vt.vai, doi: vt.doi, so_lieu: so, nv: nv, viec: viec, doc_doi: docDoi, kk: kk, kk_ngay: (tien && tien.ngay) || ''};
  });
}
function tvvTep(tk, id) {
  return goi_(tk, (ss, ma) => {
    const sh = bang_(ss, 'TEP');
    const o = sh.getRange('A:A').createTextFinder(String(id)).matchEntireCell(true).findAll();
    if (!o.length) return {ok: false, loi: 'Không thấy tệp'};
    const rows = o.map(c => sh.getRange(c.getRow(), 1, 1, 5).getValues()[0]).sort((a, b) => +a[3] - +b[3]);
    return {ok: true, ten: rows[0][1], mime: rows[0][2], data: rows.map(r => r[4]).join('')};
  });
}
function tvvDaDoc(tk, id) {
  return goi_(tk, (ss, ma) => {
    const lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      const d = docBang_(ss, 'NV_DOC').find(x => x.MA === ma && x.ID_NV === id);
      if (!d) themDong_(ss, 'NV_DOC', {ID_NV: id, MA: ma, DOC_LUC: bayGio_()});
      return {ok: true};
    } finally { lock.releaseLock(); }
  });
}
function tvvTraLoi(tk, id, chon) {
  return goi_(tk, (ss, ma) => {
    const n = docBang_(ss, 'NV').find(x => x.ID === id); if (!n) return {ok: false, loi: 'Không thấy nghiệp vụ'};
    const ch = JSON.parse(n.CAU_HOI || '[]'), dung = ch.map((q, i) => +chon[i] === +q.d), diem = dung.filter(Boolean).length;
    const lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      const sh = bang_(ss, 'NV_DOC'), d = docBang_(ss, 'NV_DOC').find(x => x.MA === ma && x.ID_NV === id);
      const o = {ID_NV: id, MA: ma, DOC_LUC: d ? d.DOC_LUC : bayGio_(), DIEM: diem, SO_CAU: ch.length, TRA_LOI_LUC: bayGio_()};
      if (d) { if (d.DIEM === '' || +diem >= +d.DIEM) ghiDong_(sh, 'NV_DOC', d._row, o); } else ghiDong_(sh, 'NV_DOC', sh.getLastRow() + 1, o);
    } finally { lock.releaseLock(); }
    return {ok: true, diem: diem, so: ch.length, dung: dung, dap_an: ch.map(q => +q.d)};
  });
}
function tvvViec(tk, id, trang_thai, ghi_chu) {
  return goi_(tk, (ss, ma) => {
    const lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      const vt = vaiTro_(JSON.parse(getData()), ma);
      const sh = bang_(ss, 'VIEC'), v = docBang_(ss, 'VIEC').find(x => x.ID === id && (x.MA === ma || vt.doi.includes(x.MA)));
      if (!v) return {ok: false, loi: 'Không thấy việc'};
      ghiDong_(sh, 'VIEC', v._row, Object.assign(v, {TRANG_THAI: trang_thai, GHI_CHU: ghi_chu == null ? v.GHI_CHU : String(ghi_chu).slice(0, 500), CAP_NHAT: bayGio_()}));
      return {ok: true};
    } finally { lock.releaseLock(); }
  });
}

/* ---------- NVQL quản lý trên điện thoại (3 NVQL quyền như nhau, mỗi người quản lý TVV nhóm mình) ---------- */
function ql_(tk, fn) {
  return goi_(tk, (ss, ma) => {
    const vt = vaiTro_(JSON.parse(getData()), ma);
    if (vt.vai !== 'NVQL') return {ok: false, loi: 'Chỉ NVQL được dùng chức năng này'};
    const lock = LockService.getScriptLock(); lock.waitLock(30000);
    try { return fn(ss, ma, vt.doi); } finally { lock.releaseLock(); }
  });
}
function qlGiaoViec(tk, ds, noiDung, han) {
  return ql_(tk, (ss, ma, doi) => {
    ds = (ds || []).filter(u => doi.includes(u));
    if (!ds.length || !String(noiDung || '').trim()) return {ok: false, loi: 'Chọn TVV trong nhóm và nhập nội dung'};
    const sh = bang_(ss, 'VIEC'), goc = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyMMddHHmmss');
    const rows = ds.map((u, i) => COT.VIEC.map(k => String({ID: 'V' + goc + '_' + i, NGAY: bayGio_(), MA: u, NOI_DUNG: String(noiDung).slice(0, 2000), HAN: han || '', NGUOI_GIAO: ma, TRANG_THAI: 'Mới', GHI_CHU: '', CAP_NHAT: ''}[k])));
    const rg = sh.getRange(sh.getLastRow() + 1, 1, rows.length, COT.VIEC.length); rg.setNumberFormat('@STRING@'); rg.setValues(rows);
    return {ok: true, so: rows.length};
  });
}
function qlXoaViec(tk, id) {
  return ql_(tk, (ss, ma, doi) => {
    const v = docBang_(ss, 'VIEC').find(x => x.ID === id && doi.includes(x.MA));
    if (!v) return {ok: false, loi: 'Không thấy việc của nhóm'};
    bang_(ss, 'VIEC').deleteRow(v._row); return {ok: true};
  });
}
function qlTepLuu(tk, ten, mime, data) {
  return ql_(tk, (ss) => {
    const d = String(data || '');
    if (d.length > 12e6) return {ok: false, loi: 'Tệp quá lớn (tối đa khoảng 8 MB)'};
    const r = quanTriKhongKhoa_(ss, {loai: 'tep_luu', ten: ten, mime: mime, data: d});
    return r;
  });
}
function qlNvLuu(tk, nv) {
  return ql_(tk, (ss, ma) => {
    nv = nv || {};
    const ds = docBang_(ss, 'NV'), cu = nv.ID && ds.find(x => x.ID === nv.ID);
    if (cu && cu.TAO !== ma) return {ok: false, loi: 'Chỉ sửa/gỡ được nghiệp vụ do mình phát hành'};
    if (nv.DOI_TUONG && nv.DOI_TUONG !== 'KV' && nv.DOI_TUONG !== ma) nv.DOI_TUONG = ma;
    if (!cu) nv.TAO = ma; else delete nv.TAO;
    return quanTriKhongKhoa_(ss, {loai: 'nv_luu', nv: nv});
  });
}
function qlCapPin(tk, u) {
  return ql_(tk, (ss, ma, doi) => {
    if (!doi.includes(u)) return {ok: false, loi: 'Chỉ cấp PIN cho TVV trong nhóm mình'};
    const pin = String(1000 + Math.floor(Math.random() * 9000));
    const sh = bang_(ss, 'TVV_PIN'), cu = docBang_(ss, 'TVV_PIN').find(x => x.MA === u);
    const o = {MA: u, HASH: bam_('pin|' + u + '|' + pin), NGAY: bayGio_(), NGUOI: ma};
    ghiDong_(sh, 'TVV_PIN', cu ? cu._row : sh.getLastRow() + 1, o);
    CacheService.getScriptCache().remove('sai_' + u);
    return {ok: true, ma: u, pin: pin};
  });
}
function qlPinDs(tk) {
  return ql_(tk, (ss, ma, doi) => ({ok: true, ds: docBang_(ss, 'TVV_PIN').filter(x => doi.includes(x.MA)).map(x => ({MA: x.MA, NGAY: x.NGAY, NGUOI: x.NGUOI}))}));
}
