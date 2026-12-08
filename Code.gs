/**
 * Backend cho app "Tài sản tiết kiệm": backup lên Google Sheet + Drive, lấy giá vàng và USDT.
 * Dán vào: Google Sheet mới > Tiện ích mở rộng > Apps Script.
 */
const TOKEN = 'DOI-CHUOI-NAY'; // đổi thành chuỗi bí mật dài, nhập y hệt vào app
const FOLDER = 'TaiSanBackup';

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    if (TOKEN === 'DOI-CHUOI-NAY') return out({ ok: false, error: 'Chưa đổi TOKEN trong Code.gs' });
    if (req.token !== TOKEN) return out({ ok: false, error: 'Sai mã bí mật' });
    if (req.action === 'prices') return out({ ok: true, gold: goldPrices(), usdt: usdtVnd() });
    if (req.action === 'restore') return out(restore());
    if (req.action === 'backup') return out(backup(req));
    return out({ ok: false, error: 'Lệnh không hợp lệ' });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  }
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- backup ---------- */
function folder() {
  const it = DriveApp.getFoldersByName(FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER);
}
function writeFile(name, text) {
  const it = folder().getFilesByName(name);
  if (it.hasNext()) it.next().setContent(text);
  else folder().createFile(name, text, 'application/json');
}
function restore() {
  const it = folder().getFilesByName('latest.json');
  if (!it.hasNext()) return { ok: true, data: null, rev: 0 };
  const saved = JSON.parse(it.next().getBlob().getDataAsString());
  return { ok: true, data: saved.data, rev: saved.rev };
}
function backup(req) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const cur = restore();
    if (!req.force && cur.rev !== req.baseRev) return { ok: false, conflict: true, rev: cur.rev };
    const rev = cur.rev + 1;
    const text = JSON.stringify({ rev: rev, data: req.data });
    writeFile('latest.json', text);
    const day = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd');
    writeFile('backup-' + day + '.json', text); // mỗi ngày giữ 1 bản
    writeSheets(req.data);
    return { ok: true, rev: rev };
  } finally {
    lock.releaseLock();
  }
}

function sheet(name, header, rows) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.clearContents();
  // chặn chữ bắt đầu bằng = + - @ bị hiểu thành công thức
  const safe = v => (typeof v === 'string' && /^[=+\-@0]/.test(v)) ? "'" + v : (v === undefined ? '' : v);
  const all = [header].concat(rows.map(r => r.map(safe)));
  sh.getRange(1, 1, all.length, header.length).setValues(all);
  sh.getRange(1, 1, 1, header.length).setFontWeight('bold');
}
function writeSheets(d) {
  sheet('Vi VND', ['Ngày', 'Số tiền', 'Ghi chú'], d.cash.map(t => [t.date, t.amount, t.note]));
  sheet('Coin', ['Ngày', 'Loại', 'Số lượng', 'VND', 'Ghi chú'], d.coins.map(t => [t.date, t.type, t.qty, t.vnd, t.note]));
  sheet('Vang', ['Ngày', 'Loại', 'Số chỉ', 'VND', 'Ghi chú'], d.gold.map(t => [t.date, t.type === 'sjc' ? 'SJC' : '24K', t.qty, t.vnd, t.note]));
  sheet('Tiet kiem', ['Tên', 'Gốc', '%/năm', 'Ngày gửi', 'Đáo hạn', 'Tất toán', 'Tiền nhận'],
    d.deposits.map(x => [x.name, x.principal, x.rate, x.start, x.end, x.closed, x.paid]));
  sheet('Cho muon', ['Tên', 'SĐT', 'Số tiền', 'Còn lại', 'Ngày', 'Hẹn trả', 'Ghi chú'],
    d.loans.map(l => [l.name, l.phone, l.amount, l.amount - l.repays.reduce((s, r) => s + r.amount, 0), l.date, l.due, l.note]));
}

/* ---------- giá ---------- */
function goldPrices() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('gold');
  if (hit) return JSON.parse(hit);
  try {
    const res = UrlFetchApp.fetch('https://giavang.org/trong-nuoc/bao-tin-manh-hai/', {
      muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0' }
    });
    if (res.getResponseCode() !== 200) return null;
    const gold = parseGold(res.getContentText());
    if (gold) cache.put('gold', JSON.stringify(gold), 600);
    return gold;
  } catch (e) {
    return null;
  }
}
// Bảng nguồn tính bằng nghìn đồng / lượng, app dùng đồng / chỉ
function parseGold(html) {
  const rows = (html.match(/<tr[\s\S]*?<\/tr>/gi) || []).map(tr =>
    (tr.match(/<t[hd][\s\S]*?<\/t[hd]>/gi) || []).map(c => c.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim()));
  const perChi = s => Number(String(s).replace(/\D/g, '')) * 100;
  const find = label => {
    for (const r of rows) {
      if (r.length < 3 || !r.some(c => c.indexOf(label) >= 0)) continue;
      const buy = perChi(r[r.length - 2]), sell = perChi(r[r.length - 1]);
      if (buy > 3e6 && buy < 1e8 && sell >= buy && sell < 1e8) return { buy: buy, sell: sell };
    }
    return null;
  };
  const sjc = find('Vàng miếng SJC'), k24 = find('Vàng Kim Gia Bảo 24K');
  if (!sjc || !k24) return null;
  const at = html.match(/Cập nhật lúc\s*(?:<[^>]+>\s*)*([\d:]+\s+[\d\/]+)/);
  return { sjc: sjc, k24: k24, at: at ? at[1] : '' };
}

// Giá bán USDT lấy VND trên Binance P2P (trung vị 10 tin đầu)
function usdtVnd() {
  try {
    const res = UrlFetchApp.fetch('https://p2p.binance.com/bapi/c2c/v2/friendly/c2c/adv/search', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      payload: JSON.stringify({ asset: 'USDT', fiat: 'VND', tradeType: 'SELL', page: 1, rows: 10, payTypes: [] })
    });
    const list = JSON.parse(res.getContentText()).data.map(x => Number(x.adv.price)).filter(n => n > 0).sort((a, b) => a - b);
    return list.length ? list[Math.floor(list.length / 2)] : null;
  } catch (e) {
    return null;
  }
}

/** Chạy hàm này 1 lần trong editor để cấp quyền và xem giá có lấy được không */
function test() {
  folder();
  SpreadsheetApp.getActiveSpreadsheet();
  Logger.log('Vàng: ' + JSON.stringify(goldPrices()));
  Logger.log('USDT/VND: ' + usdtVnd());
}
