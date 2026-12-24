/**
 * KHO BÁO GIÁ & HỢP ĐỒNG CHUNG – Góc Nhà
 * Dán toàn bộ file này vào Google Apps Script (script.google.com) bằng tài khoản Google Workspace của công ty.
 *
 * Cài đặt trong: Cài đặt dự án (biểu tượng bánh răng) → Thuộc tính tập lệnh (Script properties):
 *   PIN        = mã PIN chung cho nhân viên (bắt buộc). Có người nghỉ → sửa PIN → Lưu. Không cần triển khai lại.
 *   FOLDER_ID  = ID thư mục Drive chung (không bắt buộc). Bỏ trống thì script tự tạo thư mục "Báo giá Góc Nhà (app)".
 *
 * Trong thư mục chung:
 *   - mỗi báo giá = 1 file .json (để app mở lại & sửa tiếp)
 *   - mỗi báo giá có 1 thư mục con "<Khách hàng> – <Số BG>" chứa: Báo giá.pdf, Hợp đồng.docx,
 *     Đề nghị tạm ứng.docx, Đề nghị thanh toán - Đợt N.docx, Biên bản giao nhận.docx
 *     → mỗi lần CSKH lưu lại báo giá, các file này được thay bằng bản mới nhất.
 */
function pin_() { return PropertiesService.getScriptProperties().getProperty('PIN') || ''; }

const FOLDER_NAME = 'Báo giá Góc Nhà (app)';

function folder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FOLDER_ID');
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {} }
  const f = DriveApp.createFolder(FOLDER_NAME);
  props.setProperty('FOLDER_ID', f.getId());
  return f;
}
function out_(o) { o.v = SCRIPT_VERSION; return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function inFolder_(file, folder) { const ps = file.getParents(); while (ps.hasNext()) { if (ps.next().getId() === folder.getId()) return true; } return false; }
function meta_(file) { try { return JSON.parse(file.getDescription() || '{}'); } catch (e) { return {}; } }
function subName_(kh, sobg) { return String((kh || 'Khách hàng') + (sobg ? ' – ' + sobg : '')).replace(/[\\\/:*?"<>|]/g, '-').slice(0, 120); }

// Thư mục con của 1 báo giá: luôn dùng lại đúng 1 thư mục.
// Thứ tự tìm: id app gửi lên → id lưu trong Script Properties (đọc tức thì, không bị trễ như mô tả file)
//             → id trong mô tả file → thư mục cùng tên → mới tạo.
function sub_(file, folder, kh, sobg, hint) {
  const props = PropertiesService.getScriptProperties(), key = 'SUB_' + file.getId();
  const tryId = function (id) { if (!id) return null; try { const f = DriveApp.getFolderById(id); return (!f.isTrashed() && inFolder_(f, folder)) ? f : null; } catch (e) { return null; } };
  let sub = tryId(hint) || tryId(props.getProperty(key)) || tryId(meta_(file).sub);
  if (!sub && kh !== undefined) { const it = folder.getFoldersByName(subName_(kh, sobg)); while (it.hasNext()) { const f = it.next(); if (!f.isTrashed()) { sub = f; break; } } }
  if (!sub) {
    if (kh === undefined) { const m = meta_(file); kh = m.kh || ''; sobg = m.sobg || ''; }
    const it = folder.getFoldersByName(subName_(kh, sobg));
    sub = it.hasNext() ? it.next() : folder.createFolder(subName_(kh, sobg));
  }
  if (kh !== undefined && sub.getName() !== subName_(kh, sobg)) sub.setName(subName_(kh, sobg));
  props.setProperty(key, sub.getId());
  return sub;
}

const SCRIPT_VERSION = '2026-12-24a';
// ===== Thư mục MẪU (app đọc mẫu Word từ đây; sửa mẫu ngay trên Drive) =====
const TPL_FOLDER_NAME = '_MẪU HỢP ĐỒNG & CHỨNG TỪ (app dùng)';
const TPL_README = 'ĐỌC TRƯỚC KHI SỬA MẪU.txt';
const TPL_README_TEXT = [
  'Các file "Mẫu ….docx" trong thư mục này là mẫu app báo giá dùng để tạo Hợp đồng, Đề nghị tạm ứng, Đề nghị thanh toán, Biên bản giao nhận.',
  'Sửa mẫu: mở file trên Drive (Google Tài liệu mở được file .docx) hoặc tải về sửa bằng Word rồi tải lên thay đúng TÊN FILE cũ. Lần xuất sau app tự dùng mẫu mới.',
  'KHÔNG đổi tên file. KHÔNG bấm "Lưu dưới dạng Google Tài liệu" (app chỉ đọc file .docx).',
  'GIỮ NGUYÊN các chữ trong ngoặc nhọn { } – đó là chỗ app tự điền:',
  '  {kh} tên khách · {kh_upper} tên khách IN HOA · {dc} địa chỉ · {mst} MST · {sdt} điện thoại · {em} email',
  '  {dd} người đại diện · {cv} chức vụ · {uq} số giấy uỷ quyền · {uqd} ngày uỷ quyền · {stk} số TK · {nh} ngân hàng',
  '  {dcg} địa chỉ giao hàng · {nguoinhan} người nhận · {sdtnhan} SĐT người nhận',
  '  {giao}: các dòng thời gian giao hàng theo từng đợt (nhân viên điền số ngày trên app) – đặt {giao} một mình trên 1 dòng',
  '  {tong} tổng tiền · {tong_chu} tổng bằng chữ · {sau} tiền trước thuế · {vat} tiền thuế · {vat_pct} % VAT · {ky_a} tên người ký bên A',
  '  {#dot} … {/dot}: lặp từng đợt thanh toán, bên trong dùng {n} (số lần) và {mota} (nội dung đợt)',
  '  {#items} … {/items}: lặp từng sản phẩm trong bảng, dùng {stt} {ten} {kt} {mau} {dvt} {sl} {dg} {tt} {gc}',
  '  Đề nghị tạm ứng / thanh toán: {pct} %, {tien} số tiền, {chu} bằng chữ, {mota} nội dung đợt, {noidung} nội dung chuyển khoản',
  'Nếu mẫu bị lỗi (thiếu/sai ngoặc), app sẽ báo và tạm dùng mẫu dự phòng. Xoá file mẫu → lần xuất sau app tự cài lại mẫu gốc.'
].join('\n');
function tplFolder_() {
  const props = PropertiesService.getScriptProperties(), root = folder_();
  let f = null; const id = props.getProperty('TPL_FOLDER_ID');
  if (id) { try { f = DriveApp.getFolderById(id); if (f.isTrashed()) f = null; } catch (e) { f = null; } }
  if (!f) { const it = root.getFoldersByName(TPL_FOLDER_NAME); f = it.hasNext() ? it.next() : root.createFolder(TPL_FOLDER_NAME); props.setProperty('TPL_FOLDER_ID', f.getId()); }
  if (!f.getFilesByName(TPL_README).hasNext()) f.createFile(TPL_README, TPL_README_TEXT, MimeType.PLAIN_TEXT);
  return f;
}
function tplFile_(name) { const it = tplFolder_().getFilesByName(name); while (it.hasNext()) { const x = it.next(); if (!x.isTrashed()) return x; } return null; }
// Nguồn mẫu: nếu đã dán link file mẫu riêng (Script Property TPLSRC_<tên mẫu>) thì dùng file đó, không thì dùng file trong thư mục MẪU
function tplKey_(name) { return 'TPLSRC_' + Utilities.base64EncodeWebSafe(Utilities.newBlob(name).getBytes()); }
function tplResolve_(name) {
  const id = PropertiesService.getScriptProperties().getProperty(tplKey_(name));
  if (id) { try { const f = DriveApp.getFileById(id); if (!f.isTrashed()) return { file: f, src: 'link' }; } catch (e) { return { file: null, src: 'link', err: 'Không mở được file mẫu đã dán link (kiểm tra quyền chia sẻ cho tài khoản công ty)' }; } }
  const f = tplFile_(name); return { file: f, src: 'folder' };
}
function idFromLink_(s) { s = String(s || '').trim(); const m = s.match(/\/d\/([A-Za-z0-9_-]{20,})/) || s.match(/[?&]id=([A-Za-z0-9_-]{20,})/) || s.match(/^([A-Za-z0-9_-]{20,})$/); return m ? m[1] : ''; }
// Google Tài liệu → xuất ra .docx; file .docx → lấy nguyên bản
function tplBytes_(f) {
  if (f.getMimeType() === MimeType.GOOGLE_DOCS) {
    const r = UrlFetchApp.fetch('https://docs.google.com/document/d/' + f.getId() + '/export?format=docx', { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) throw new Error('Không xuất được Google Tài liệu sang Word (' + r.getResponseCode() + ')');
    return r.getContent();
  }
  return f.getBlob().getBytes();
}

// ===== File JSON phụ trong thư mục chung (trạng thái báo giá, danh bạ khách, bộ đệm database) =====
function rootJsonFile_(name) { const it = folder_().getFilesByName(name); while (it.hasNext()) { const f = it.next(); if (!f.isTrashed()) return f; } return null; }
function readJson_(name, def) { const f = rootJsonFile_(name); if (!f) return def; try { return JSON.parse(f.getBlob().getDataAsString('UTF-8')); } catch (e) { return def; } }
function writeJson_(name, obj) { const s = JSON.stringify(obj), f = rootJsonFile_(name); if (f) f.setContent(s); else folder_().createFile(name, s, 'application/json'); }
const ST_FILE = '_trang_thai_bao_gia.json', KH_FILE = '_danh_ba_khach_hang.json', DB_FILE = '_database_sapo_cache.json';
// Danh sách báo giá ('list') chỉ lấy file .json không bắt đầu bằng "_" (bỏ qua các file phụ trên)
function isQuote_(f) { return f.getName().charAt(0) !== '_'; }

// ===== Mục 2: số báo giá tự cấp BG-<năm>-<4 số>, tăng dần theo năm =====
function nextNo_(year) {
  const props = PropertiesService.getScriptProperties(), key = 'BGNO_' + year;
  let n = +(props.getProperty(key) || 0);
  if (!n) {   // lần đầu trong năm: bắt đầu sau số lớn nhất đã có trong kho (tránh trùng)
    const it = folder_().getFilesByType('application/json'), re = new RegExp('^BG-' + year + '-(\\d{3,})$');
    while (it.hasNext()) { const m = String(meta_(it.next()).sobg || '').trim().match(re); if (m) n = Math.max(n, +m[1]); }
  }
  n += 1; props.setProperty(key, String(n));
  return 'BG-' + year + '-' + ('000' + n).slice(-4);
}

// ===== Mục 4: danh bạ khách hàng (dựng từ các báo giá đã lưu) =====
function khKey_(kh) {
  const mst = String(kh.mst || '').replace(/[^0-9]/g, '');
  if (mst.length >= 10) return 'M' + mst;
  return 'N' + String(kh.ten || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[đĐ]/g, 'd').toLowerCase().replace(/[^a-z0-9]/g, '');
}
const KH_FIELDS = ['ten', 'dc', 'mst', 'em', 'sdt'], KH_HD = ['dd', 'cv', 'stk', 'nh'];
function khUpsert_(book, d, when) {
  const kh = d.kh || {}, hd = d.hd || {};
  if (!kh.ten || kh.ten === 'Chưa đặt tên') return;
  const k = khKey_(kh), old = book[k] || { n: 0 }, o = {};
  if (old.at && when < old.at) { old.n = (old.n || 0) + 1; book[k] = old; return; }   // bản cũ hơn: chỉ đếm
  KH_FIELDS.forEach(function (f) { o[f] = String(kh[f] || '').trim() || old[f] || ''; });
  KH_HD.forEach(function (f) { o[f] = String(hd[f] || '').trim() || old[f] || ''; });
  o.nv = kh.nv || old.nv || ''; o.at = when; o.n = (old.n || 0) + 1;
  book[k] = o;
}
function khBook_() {
  let book = readJson_(KH_FILE, null);
  if (book) return book;
  book = {};   // lần đầu: quét toàn bộ báo giá đã lưu
  const it = folder_().getFilesByType('application/json'), files = [];
  while (it.hasNext()) { const f = it.next(); if (isQuote_(f) && !f.isTrashed()) files.push(f); }
  files.sort(function (a, b) { return a.getLastUpdated() - b.getLastUpdated(); });
  files.forEach(function (f) { try { khUpsert_(book, JSON.parse(f.getBlob().getDataAsString('UTF-8')), f.getLastUpdated().getTime()); } catch (e) {} });
  writeJson_(KH_FILE, book);
  return book;
}

// ===== Mục 1: database giá & tồn kho đọc thẳng từ file Excel Sapo mới nhất trên Drive =====
// Thư mục mặc định: "Sapo - Dữ liệu hằng ngày / 02 Ton kho". Đổi bằng Script Property SAPO_FOLDER_ID.
// Không bao giờ trả giá vốn ra app.
const SAPO_FOLDER_DEFAULT = '1_p5r4FsxJzujCgknqh6PfCOsH74IwX7r';
function xmlUnesc_(s) { return String(s).replace(/&#x([0-9a-f]+);/gi, function (a, h) { return String.fromCharCode(parseInt(h, 16)); }).replace(/&#(\d+);/g, function (a, d) { return String.fromCharCode(+d); }).replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&'); }
function xmlText_(x) { let t = ''; String(x).replace(/<rPh\b[\s\S]*?<\/rPh>/g, '').replace(/<t\b[^>]*>([\s\S]*?)<\/t>/g, function (a, v) { t += v; return a; }); return xmlUnesc_(t); }
function colIdx_(ref) { let n = 0; for (let i = 0; i < ref.length; i++) n = n * 26 + (ref.charCodeAt(i) - 64); return n - 1; }
// get(path) → nội dung XML (chuỗi) của 1 phần trong file .xlsx
function xlsxTable_(get) {
  const wb = get('xl/workbook.xml'), rels = get('xl/_rels/workbook.xml.rels');
  let target = 'worksheets/sheet1.xml';
  const rid = (wb.match(/<sheet\b[^>]*\br:id="([^"]+)"/) || [])[1];
  if (rid) { const m = rels.match(new RegExp('<Relationship\\b[^>]*\\bId="' + rid + '"[^>]*>')); const t = m && (m[0].match(/Target="([^"]+)"/) || [])[1]; if (t) target = t.replace(/^\/?xl\//, ''); }
  const sst = []; get('xl/sharedStrings.xml').replace(/<si\b[^>]*>([\s\S]*?)<\/si>/g, function (a, si) { sst.push(xmlText_(si)); return a; });
  const table = [];
  get('xl/' + target).replace(/<row\b[^>]*>([\s\S]*?)<\/row>/g, function (a, body) {
    const r = [];
    body.replace(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g, function (c, at, inner) {
      const ref = (at.match(/\br="([A-Z]+)\d+"/) || [])[1]; if (!ref) return c;
      const t = (at.match(/\bt="(\w+)"/) || [])[1]; let v = '';
      if (inner) { if (t === 'inlineStr') v = xmlText_(inner); else { const m = inner.match(/<v>([\s\S]*?)<\/v>/); v = m ? m[1] : ''; v = t === 's' ? (sst[+v] || '') : xmlUnesc_(v); } }
      r[colIdx_(ref)] = v; return c;
    });
    table.push(r); return a;
  });
  return table;
}
function nh_(s) { return String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[đĐ]/g, 'd').toLowerCase().trim(); }
// Bảng Sapo "Danh sách sản phẩm" → {SKU:{t,g,i,s}}; null nếu không phải file danh sách sản phẩm (thiếu cột SKU / giá bán lẻ)
function sapoItems_(table) {
  const h = (table[0] || []).map(nh_), find = function (f) { for (let i = 0; i < h.length; i++) if (h[i] !== undefined && f(h[i])) return i; return -1; };
  const iS = find(function (x) { return x.indexOf('ma sku') === 0 || x === 'sku'; });
  const iT = find(function (x) { return x.indexOf('ten san pham') === 0; });
  const iG = find(function (x) { return x.indexOf('gia ban le') >= 0; });
  const iI = find(function (x) { return x.indexOf('anh') === 0; });
  const iK = []; h.forEach(function (x, i) { if (x && /^lc_(hn|q2)_ton kho/.test(x)) iK.push(i); });
  if (iS < 0 || iG < 0) return null;
  const num = function (v) { const n = parseFloat(String(v == null ? '' : v).replace(/[^0-9.\-]/g, '')); return isNaN(n) ? 0 : Math.round(n); };
  const items = {}; let last = '';
  for (let r = 1; r < table.length; r++) {
    const c = table[r] || [], sku = String(c[iS] == null ? '' : c[iS]).trim().toUpperCase(); if (!sku) continue;
    let t = iT >= 0 ? String(c[iT] == null ? '' : c[iT]).trim() : ''; if (t) last = t; else t = last;
    let s = 0; iK.forEach(function (k) { const v = parseFloat(String(c[k] == null ? '' : c[k])); if (!isNaN(v)) s += Math.trunc(v); });   // tồn lẻ (11,9) → làm tròn xuống
    items[sku] = { t: t, g: num(c[iG]), i: iI >= 0 ? String(c[iI] || '').trim() : '', s: iK.length ? s : null };
  }
  return Object.keys(items).length ? items : null;
}
function fileBytes_(f) {
  if (f.getMimeType() === MimeType.GOOGLE_SHEETS) {
    const r = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + f.getId() + '/export?format=xlsx', { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) throw new Error('Không xuất được Google Trang tính (' + r.getResponseCode() + ')');
    return r.getContent();
  }
  return f.getBlob().getBytes();
}
function xlsxFromBytes_(bytes) {
  const parts = Utilities.unzip(Utilities.newBlob(bytes, 'application/zip')), map = {};
  parts.forEach(function (b) { map[b.getName()] = b; });
  return xlsxTable_(function (n) { return map[n] ? map[n].getDataAsString('UTF-8') : ''; });
}
function dateOfFile_(f) {
  const n = f.getName(); let m = n.match(/(\d{4})[-_.](\d{2})[-_.](\d{2})/);
  if (m) return m[3] + '/' + m[2] + '/' + m[1];
  m = n.match(/(\d{2})[-_.](\d{2})[-_.](\d{4})/); if (m) return m[1] + '/' + m[2] + '/' + m[3];
  return Utilities.formatDate(f.getLastUpdated(), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy');
}
function sapoDb_(have) {
  const id = PropertiesService.getScriptProperties().getProperty('SAPO_FOLDER_ID') || SAPO_FOLDER_DEFAULT;
  let fol; try { fol = DriveApp.getFolderById(id); fol.getName(); } catch (e) { return { ok: false, err: 'Tài khoản công ty chưa mở được thư mục Sapo trên Drive – cần chia sẻ thư mục cho tài khoản này' }; }
  const files = [], it = fol.getFiles();
  while (it.hasNext()) { const f = it.next(); const mt = f.getMimeType(); if (!f.isTrashed() && (mt === MimeType.GOOGLE_SHEETS || /spreadsheetml|ms-excel/.test(mt) || /\.xlsx$/i.test(f.getName()))) files.push(f); }
  if (!files.length) return { ok: false, err: 'Thư mục Sapo chưa có file Excel nào' };
  files.sort(function (a, b) { return b.getLastUpdated() - a.getLastUpdated(); });
  const cache = readJson_(DB_FILE, null);
  for (let i = 0; i < Math.min(files.length, 5); i++) {   // file mới nhất là "Danh sách sản phẩm"; file khác (đơn hàng…) thì xét file kế tiếp
    const f = files[i], tag = f.getId() + '|' + f.getLastUpdated().getTime();
    if (cache && cache.tag === tag) return have === tag ? { ok: true, same: true, tag: tag } : { ok: true, tag: tag, date: cache.date, src: cache.src, items: cache.items };
    if (cache && cache.skip && cache.skip.indexOf(tag) >= 0) continue;
    let items = null; try { items = sapoItems_(xlsxFromBytes_(fileBytes_(f))); } catch (e) {}
    if (!items) { const c = cache || {}; c.skip = (c.skip || []).concat([tag]).slice(-20); writeJson_(DB_FILE, c); continue; }
    const out = { tag: tag, date: dateOfFile_(f), src: f.getName(), items: items };
    writeJson_(DB_FILE, out);
    return have === tag ? { ok: true, same: true, tag: tag } : { ok: true, tag: tag, date: out.date, src: out.src, items: items };
  }
  return { ok: false, err: 'Không có file "Danh sách sản phẩm" Sapo trong 5 file mới nhất' };
}

// Mở link /exec trên trình duyệt để kiểm tra nhanh cấu hình
function doGet() {
  const r = { ok: true, app: 'kho-bao-gia-goc-nha', version: SCRIPT_VERSION, pin_da_dat: !!pin_() };
  try { const f = folder_(); r.thu_muc = f.getName(); } catch (e) { r.thu_muc = 'LỖI: ' + e.message; }
  return out_(r);
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (x) { return out_({ ok: false, err: 'bad_request' }); }
  const PIN = pin_();
  if (!PIN || String(req.pin || '') !== PIN) return out_({ ok: false, err: 'pin' });
  const folder = folder_();
  const lock = LockService.getScriptLock();
  try {
    if (req.action === 'list') {
      const stMap = readJson_(ST_FILE, {});
      const it = folder.getFilesByType('application/json'), list = [];
      while (it.hasNext()) {
        const f = it.next(); if (!isQuote_(f)) continue;
        list.push({ id: f.getId(), name: f.getName(), updated: f.getLastUpdated().getTime(), meta: meta_(f), st: stMap[f.getId()] || null });
      }
      list.sort(function (a, b) { return b.updated - a.updated; });
      return out_({ ok: true, list: list });
    }
    if (req.action === 'get') {
      const f = DriveApp.getFileById(req.id);
      if (!inFolder_(f, folder) || f.isTrashed()) return out_({ ok: false, err: 'not_found' });
      return out_({ ok: true, id: f.getId(), updated: f.getLastUpdated().getTime(), sub: meta_(f).sub || '', data: JSON.parse(f.getBlob().getDataAsString('UTF-8')) });
    }
    if (req.action === 'save') {
      lock.waitLock(20000);
      const d = req.data || {}, kh = d.kh || {};
      const content = JSON.stringify(d);
      let f;
      if (req.id) {
        f = DriveApp.getFileById(req.id);
        if (!inFolder_(f, folder) || f.isTrashed()) return out_({ ok: false, err: 'not_found' });
        const cur = f.getLastUpdated().getTime();
        if (!req.force && req.base && cur > req.base + 1500) {
          return out_({ ok: false, err: 'conflict', updated: cur, by: meta_(f).by || '' });
        }
        f.setContent(content);
        f.setName((d.name || 'Bao gia') + '.json');
      } else {
        f = folder.createFile((d.name || 'Bao gia') + '.json', content, 'application/json');
      }
      const sub = sub_(f, folder, kh.ten || '', kh.sobg || '', req.sub);
      f.setDescription(JSON.stringify({ kh: kh.ten || '', sobg: kh.sobg || '', nv: kh.nv || '', ngay: kh.ngay || '', tong: req.tong || 0, by: req.by || '', sub: sub.getId() }));
      try { const book = khBook_(); khUpsert_(book, d, Date.now()); writeJson_(KH_FILE, book); } catch (e) {}
      try { const st = readJson_(ST_FILE, {}); if (!st[f.getId()]) { st[f.getId()] = { st: 'gui', at: Date.now(), by: req.by || '' }; writeJson_(ST_FILE, st); } } catch (e) {}
      return out_({ ok: true, id: f.getId(), sub: sub.getId(), updated: DriveApp.getFileById(f.getId()).getLastUpdated().getTime() });
    }
    if (req.action === 'nextno') {
      lock.waitLock(20000);
      const y = /^\d{4}$/.test(String(req.year || '')) ? String(req.year) : Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy');
      return out_({ ok: true, no: nextNo_(y) });
    }
    if (req.action === 'setstatus') {   // trạng thái: gui | tl | chot | mat (+ lý do khi mất)
      lock.waitLock(20000);
      if (['gui', 'tl', 'chot', 'mat'].indexOf(req.st) < 0) return out_({ ok: false, err: 'Trạng thái không hợp lệ' });
      const st = readJson_(ST_FILE, {});
      st[req.id] = { st: req.st, ly: req.st === 'mat' ? String(req.ly || '') : '', gc: String(req.gc || '').slice(0, 300), at: Date.now(), by: req.by || '' };
      writeJson_(ST_FILE, st);
      return out_({ ok: true, st: st[req.id] });
    }
    if (req.action === 'customers') {
      if (!rootJsonFile_(KH_FILE)) lock.waitLock(30000);
      return out_({ ok: true, list: khBook_() });
    }
    if (req.action === 'db') {
      return out_(sapoDb_(String(req.have || '')));
    }
    if (req.action === 'putfile') {   // lưu/thay 1 file (PDF, Word) vào thư mục con của báo giá
      lock.waitLock(20000);
      const f = DriveApp.getFileById(req.id);
      if (!inFolder_(f, folder) || f.isTrashed()) return out_({ ok: false, err: 'not_found' });
      const sub = sub_(f, folder, undefined, undefined, req.sub);
      const name = String(req.name || 'file').replace(/[\\\/:*?"<>|]/g, '-');
      const old = sub.getFilesByName(name);
      while (old.hasNext()) old.next().setTrashed(true);   // bản cũ vào Thùng rác (khôi phục được 30 ngày)
      const blob = Utilities.newBlob(Utilities.base64Decode(req.b64 || ''), req.mime || 'application/octet-stream', name);
      const nf = sub.createFile(blob);
      return out_({ ok: true, fileId: nf.getId(), url: nf.getUrl(), sub: sub.getId() });
    }
    if (req.action === 'tplinfo') {   // nguồn & ngày sửa của từng mẫu
      const f = tplFolder_(), list = {};
      (req.names || []).forEach(function (n) {
        const r = tplResolve_(n);
        if (r.file) list[n] = { id: r.file.getId(), updated: r.file.getLastUpdated().getTime(), mime: r.file.getMimeType(), src: r.src, url: r.file.getUrl(), title: r.file.getName() };
        else if (r.err) list[n] = { src: 'link', err: r.err };
      });
      return out_({ ok: true, folder: f.getId(), files: list });
    }
    if (req.action === 'tplget') {
      const r = tplResolve_(req.name); if (!r.file) return out_({ ok: false, err: r.err || 'not_found' });
      return out_({ ok: true, updated: r.file.getLastUpdated().getTime(), b64: Utilities.base64Encode(tplBytes_(r.file)) });
    }
    if (req.action === 'tplset') {    // dán link file mẫu riêng (để trống = dùng mẫu trong thư mục MẪU)
      const props = PropertiesService.getScriptProperties(), key = tplKey_(req.name), id = idFromLink_(req.link);
      if (!String(req.link || '').trim()) { props.deleteProperty(key); return out_({ ok: true, src: 'folder' }); }
      if (!id) return out_({ ok: false, err: 'Link không hợp lệ' });
      let f; try { f = DriveApp.getFileById(id); } catch (e) { return out_({ ok: false, err: 'Tài khoản công ty chưa mở được file này – hãy chia sẻ file cho tài khoản công ty (hoặc "Bất kỳ ai có đường liên kết")' }); }
      const mt = f.getMimeType();
      if (mt !== MimeType.GOOGLE_DOCS && mt !== MimeType.MICROSOFT_WORD && !/wordprocessingml/.test(mt)) return out_({ ok: false, err: 'File phải là Word (.docx) hoặc Google Tài liệu' });
      props.setProperty(key, id);
      return out_({ ok: true, src: 'link', title: f.getName() });
    }
    if (req.action === 'tplput') {    // cài mẫu gốc lần đầu (không ghi đè mẫu đã có)
      lock.waitLock(20000);
      if (tplFile_(req.name)) return out_({ ok: true, existed: true });
      tplFolder_().createFile(Utilities.newBlob(Utilities.base64Decode(req.b64 || ''), 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', req.name));
      return out_({ ok: true });
    }
    if (req.action === 'delete') {
      lock.waitLock(20000);
      const f = DriveApp.getFileById(req.id);
      if (!inFolder_(f, folder)) return out_({ ok: false, err: 'not_found' });
      const m = meta_(f);
      f.setTrashed(true); // vào Thùng rác Drive, khôi phục được trong 30 ngày
      const sid = PropertiesService.getScriptProperties().getProperty('SUB_' + f.getId()) || m.sub;
      if (sid) { try { DriveApp.getFolderById(sid).setTrashed(true); } catch (e) {} }
      PropertiesService.getScriptProperties().deleteProperty('SUB_' + f.getId());
      return out_({ ok: true });
    }
    return out_({ ok: false, err: 'unknown_action' });
  } catch (x) {
    return out_({ ok: false, err: String(x && x.message || x) });
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}
