// 春酒變裝投票：Google Apps Script 後端
const ADMIN_PASSWORD = '請改成新密碼';
const LINE_CHANNEL_ID = '請填LINE Login的Channel ID';

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    if (req.action === 'get') return out(snapshot(req.idToken ? voterKey(req.idToken) : null));
    if (req.action === 'vote') return vote(req);
    if (req.password !== ADMIN_PASSWORD || ADMIN_PASSWORD === '請改成新密碼') return out({ error: 'password' });
    return withLock(function () {
      if (req.action === 'save') sheet('config').getRange('A1').setValue(JSON.stringify(req.config));
      if (req.action === 'reset') sheet('votes').clear();
      return out(snapshot(null));
    });
  } catch (err) {
    return out({ error: String(err.message || err) });
  }
}

function vote(req) {
  const key = voterKey(req.idToken);
  return withLock(function () {
    const c = readConfig();
    if (!c || c.manualClosed || (c.deadlineMs && Date.now() >= c.deadlineMs)) return out({ error: 'closed' });
    if (!c.options.some(function (o) { return o.id === req.optionId; })) return out({ error: 'option' });
    const sh = sheet('votes');
    const rows = readVotes();
    const i = rows.findIndex(function (r) { return r[0] === key; });
    sh.getRange((i < 0 ? rows.length : i) + 1, 1, 1, 2).setValues([[key, req.optionId]]);
    SpreadsheetApp.flush();
    return out(snapshot(key));
  });
}

// 向 LINE 驗證身分，只保存無法直接看出是誰的代碼
function voterKey(idToken) {
  if (!idToken) throw new Error('relogin');
  const cache = CacheService.getScriptCache();
  const tokenHash = hex(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, idToken));
  const hit = cache.get(tokenHash);
  if (hit) return hit;
  const res = UrlFetchApp.fetch('https://api.line.me/oauth2/v2.1/verify', {
    method: 'post', payload: { id_token: idToken, client_id: LINE_CHANNEL_ID }, muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) throw new Error('relogin');
  const props = PropertiesService.getScriptProperties();
  let salt = props.getProperty('salt');
  if (!salt) { salt = Utilities.getUuid(); props.setProperty('salt', salt); }
  const key = hex(Utilities.computeHmacSha256Signature(JSON.parse(res.getContentText()).sub, salt));
  cache.put(tokenHash, key, 600);
  return key;
}

function snapshot(key) {
  const config = readConfig();
  const counts = {};
  const valid = {};
  (config ? config.options : []).forEach(function (o) { counts[o.id] = 0; valid[o.id] = true; });
  let total = 0, myVote = null;
  readVotes().forEach(function (r) {
    if (!valid[r[1]]) return;
    counts[r[1]]++; total++;
    if (r[0] === key) myVote = r[1];
  });
  return { config: config, counts: counts, total: total, myVote: myVote };
}

function readConfig() {
  const v = sheet('config').getRange('A1').getValue();
  return v ? JSON.parse(v) : null;
}
function readVotes() {
  const sh = sheet('votes'), n = sh.getLastRow();
  return n ? sh.getRange(1, 1, n, 2).getValues() : [];
}
function sheet(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}
function withLock(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}
function hex(bytes) {
  return bytes.map(function (b) { return ((b + 256) % 256).toString(16).padStart(2, '0'); }).join('');
}
function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
