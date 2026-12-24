// Google Sheet > Extensions > Apps Script. Paste, then Deploy > Web app
// (Execute as: Me, Who has access: Anyone). Put that URL in API_URL.
function json(o) { return ContentService.createTextOutput(JSON.stringify(o)); }
function doPost(e) {
  const d = JSON.parse(e.postData.contents), cache = CacheService.getScriptCache();
  if (d.action === 'dcs') {
    let list = cache.get('dcs');
    if (!list) { list = JSON.stringify(dcList()); cache.put('dcs', list, 60); }
    return json({dcs: JSON.parse(list)});
  }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return json({retry: true});
  try { return json(handle(d)); } finally { lock.releaseLock(); }
}
function tab(name, head) {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); s.appendRow(head); }
  return s;
}
function hash(text) {
  return 'h' + Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text));
}
const DC_OK = /^[A-Za-z][A-Za-z0-9 ._-]{1,39}$/;
function dcList() {
  return tab('DCs', ['DC']).getDataRange().getValues().slice(1).map(r => String(r[0]));
}
// Set the password in Project Settings > Script properties > ADMIN_KEY
function admin(d) {
  const cache = CacheService.getScriptCache(), fails = Number(cache.get('fails')) || 0;
  if (fails >= 5) return {error: 'Too many wrong tries. Wait 15 minutes.'};
  const key = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');
  if (!key || d.key !== key) {
    cache.put('fails', String(fails + 1), 900);
    return {error: 'Wrong admin password.'};
  }
  const users = tab('Riders', HEAD), rows = users.getDataRange().getValues(), dcs = tab('DCs', ['DC']);
  if (d.action === 'admin_add' || d.action === 'admin_rename') {
    const list = dcList();
    if (!DC_OK.test(d.dc) || list.includes(d.dc)) return {error: 'Invalid or duplicate DC name.'};
    if (d.action === 'admin_add') dcs.appendRow([d.dc]);
    else {
      const i = list.indexOf(d.from);
      if (i < 0) return {error: 'DC not found.'};
      dcs.getRange(i + 2, 1).setValue(d.dc);
      rows.forEach((r, n) => { if (n && r[2] === d.from) users.getRange(n + 1, 3).setValue(d.dc); });
    }
  }
  if (d.action === 'admin_active') {
    const n = rows.findIndex(r => String(r[0]) === d.mobile);
    if (n < 1) return {error: 'Rider not found.'};
    users.getRange(n + 1, 7, 1, 2).setValues([[0, d.active ? 'Yes' : 'No']]);
  }
  return {dcs: dcList(), riders: users.getDataRange().getValues().slice(1)
    .map(r => ({mobile: String(r[0]), name: r[1], dc: r[2], active: r[7] === 'Yes'}))};
}
const HEAD = ['Mobile', 'Name', 'DC', 'Salt', 'PIN hash', 'Token', 'Wrong tries', 'Active'];
function handle(d) {
  if (String(d.action).startsWith('admin_')) return admin(d);
  if (!/^\d{10}$/.test(d.mobile)) return {error: 'Invalid mobile number.'};
  const users = tab('Riders', HEAD);
  const rows = users.getDataRange().getValues();
  const i = rows.findIndex(r => String(r[0]) === d.mobile);
  const u = rows[i];
  const out = (name, dc, token) => ({user: {mobile: d.mobile, name: name, dc: dc, token: token}});

  if (d.action === 'signup') {
    if (i >= 0) return {error: 'This number already has an account.'};
    if (!/^\d{4}$/.test(d.pin) || !/^[A-Za-z .]{2,40}$/.test(d.name) || !dcList().includes(d.dc))
      return {error: 'Invalid details.'};
    const salt = 's' + Utilities.getUuid();
    users.appendRow(["'" + d.mobile, d.name.trim(), d.dc, salt, hash(salt + d.pin), '', 0, 'No']);
    return {pending: true};
  }
  if (i < 0) return {error: 'Wrong number or PIN.'};
  if (d.action === 'login') {
    if (u[6] >= 5) return {error: 'Account locked. Contact your TL.'};
    if (hash(u[3] + d.pin) !== u[4]) {
      users.getRange(i + 1, 7).setValue(u[6] + 1);
      return {error: 'Wrong number or PIN.'};
    }
    if (u[7] !== 'Yes') return {error: 'Account not active yet. Contact your TL.'};
    const token = u[5] || Utilities.getUuid();
    users.getRange(i + 1, 6, 1, 2).setValues([[token, 0]]);
    return out(u[1], u[2], token);
  }
  if (!d.token || d.token !== u[5]) return {error: 'Please log out and log in again.'};
  if (d.action === 'logout') { users.getRange(i + 1, 6).setValue(''); return {ok: true}; }
  if (u[7] !== 'Yes') return {error: 'Account is not active.'};
  if (d.action !== 'record' || !/^[A-Za-z0-9]{8,30}$/.test(d.awb)) return {error: 'Invalid request.'};

  const rec = tab('Records', ['First time', 'Last update', 'DC', 'Rider', 'Mobile', 'AWB', 'Last action', 'Rider confirmed paid']);
  const all = rec.getDataRange().getValues();
  let n = all.findIndex(r => String(r[4]) === d.mobile && String(r[5]) === d.awb);
  const now = new Date();
  if (n < 0) {
    rec.appendRow([now, now, u[2], u[1], "'" + d.mobile, "'" + d.awb, '', 'No']);
    n = rec.getLastRow() - 1;
  }
  rec.getRange(n + 1, 2).setValue(now);
  rec.getRange(n + 1, 7).setValue(String(d.event).replace(/[^A-Za-z ]/g, ''));
  if (d.event === 'Rider confirmed paid') rec.getRange(n + 1, 8).setValue('Yes');
  return {ok: true};
}
