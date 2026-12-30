const KEY = 'CHANGE-THIS-PASSCODE';
function doGet() { return out({status: 'SIM Tracker is connected'}); }
function doPost(e) {
  const q = JSON.parse(e.postData.contents);
  if (q.key !== KEY) return out({error: 'Wrong passcode'});
  const ss = SpreadsheetApp.getActive(), tz = ss.getSpreadsheetTimeZone();
  const read = (n, row, cols) => { const s = ss.getSheetByName(n); return !s || s.getLastRow() < row ? [] : s.getRange(row, 1, s.getLastRow() - row + 1, cols).getValues(); };
  if (q.add) {
    const lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      const c = CacheService.getScriptCache(), x = q.add, s = ss.getSheetByName('Data Entry');
      if (!c.get(x.id)) {
        const col = s.getRange('A3:A3002').getValues(); let i = col.length;
        while (i && col[i - 1][0] === '') i--;
        if (i >= col.length) return out({error: 'Data Entry is full'});
        const r = i + 3, safe = t => String(t).replace(/^=/, "'="), d = x.date.split('-');
        s.getRange(r, 1, 1, 6).setValues([[new Date(d[0], d[1] - 1, d[2]), safe(x.dist), safe(x.dse), safe(x.ret), +x.fg || 0, +x.mnp || 0]]);
        s.getRange(r, 8).setValue(+x.dao || 0);
        c.put(x.id, '1', 21600);
      }
    } finally { lock.releaseLock(); }
    return out({ok: true});
  }
  const M = ['JANUARY','FEBRUARY','MARCH','APRIL','MAY','JUNE','JULY','AUGUST','SEPTEMBER','OCTOBER','NOVEMBER','DECEMBER'];
  out_ = {
    lag: ss.getSheetByName('Targets') ? +ss.getSheetByName('Targets').getRange('B1').getValue() || 3 : 3,
    assign: read('Assign', 5, 4).filter(r => r[0] && r[3]).map(r => [r[0], r[1], r[3]].map(String)),
    rows: read('Data Entry', 3, 8).filter(r => r[0] instanceof Date).map(r => [Utilities.formatDate(r[0], tz, 'yyyy-MM-dd'), String(r[1]), String(r[2]), String(r[3]), +r[4] || 0, +r[5] || 0, +r[7] || 0]),
    targets: read('Targets', 4, 15).filter(r => r[0]).map(r => ({m: M.indexOf(String(r[0]).toUpperCase()) + 1, y: +r[1], d: String(r[3]), s: String(r[4]), r: String(r[5]), v: [r[6], r[7], r[8], r[9], r[10], r[11], r[12], r[13], r[14]].map(Number)}))
  };
  return out(out_);
}
let out_;
const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
