// 1) Đổi TOKEN thành chuỗi bí mật của bạn (nhập cùng chuỗi này trong app).
// 2) Deploy > New deployment > Web app: Execute as "Me", Who has access "Anyone".
const TOKEN = 'DOI-MA-NAY';
const NAME = 'DonHang';
const HEAD = ['id', 'capNhat', 'daXoa', 'trangThai', 'ngay', 'ten', 'sdt', 'diaChi', 'hang', 'sl', 'cod', 'json'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  let locked = false;
  try {
    const body = JSON.parse(e.postData.contents);
    if (TOKEN === 'DOI-MA-NAY') return out({ ok: false, error: 'Chưa đổi TOKEN trong Apps Script' });
    if (body.token !== TOKEN) return out({ ok: false, error: 'Sai mã bí mật' });
    lock.waitLock(20000);
    locked = true;
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(NAME) || ss.insertSheet(NAME);
    const map = {};
    sh.getDataRange().getValues().slice(1).forEach(r => {
      if (r[0]) map[r[0]] = { id: String(r[0]), u: Number(r[1]), gone: String(r[2]) === '1', o: r[11] ? JSON.parse(r[11]) : null };
    });
    (body.orders || []).forEach(o => {
      const c = map[o.id];
      if (!c || (!c.gone && (o.u || 0) > c.u)) map[o.id] = { id: o.id, u: o.u || 0, gone: false, o: o };
    });
    (body.gone || []).forEach(id => { map[id] = { id: id, u: Date.now(), gone: true, o: null }; });
    const all = Object.keys(map).map(k => map[k]);
    const safe = v => { const s = String(v === undefined || v === null ? '' : v); return /^[=+\-@]/.test(s) ? "'" + s : s; };
    const rows = [HEAD].concat(all.map(x => {
      const o = x.o || {};
      return [x.id, x.u, x.gone ? 1 : 0, o.deleted ? 'trash' : o.status, o.date, o.ten, o.sdt, o.diachi, o.hang, o.sl, o.cod]
        .map(safe).concat(x.o ? JSON.stringify(x.o) : '');
    }));
    sh.clearContents();
    sh.getRange(1, 1, rows.length, HEAD.length).setNumberFormat('@').setValues(rows);
    return out({ ok: true, orders: all.filter(x => !x.gone).map(x => x.o), gone: all.filter(x => x.gone).map(x => x.id) });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    if (locked) lock.releaseLock();
  }
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
