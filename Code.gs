// Code.gs - sync backend for the ledger. Paste into: Google Sheet > Extensions > Apps Script.
// Deploy > New deployment > Web app > Execute as: Me, Who has access: Anyone. Copy the /exec URL into sync.json.
// Only needed if this script was created at script.google.com (not from the sheet's Extensions > Apps Script menu):
// paste the sheet's ID here (the long text between /d/ and /edit in the sheet's address). Otherwise leave it empty.
const SHEET_ID = '';
const TOKEN = 'PUT-A-LONG-RANDOM-SECRET-HERE';   // must equal "token" in sync.json
const HEAD = ['uuid', 'updated_at', 'deleted', 'g_date', 'j_date', 'time', 's1', 's2', 's3', 's4', 's5', 's6', 's7', 's8', 's9', 's10',
              'amount', 'note', 'tag', 'created_at', 'synced_at', 'no'];     // 'no' = record number 1..N (same numbering as the apps)
const DEL_HEAD = ['uuid', 'updated_at', 'synced_at'];            // deleted records: only a tombstone is kept, so other devices can remove them too
const META_HEAD = ['key', 'value', 'updated_at'];

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_(name, head) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setNumberFormat('@').setValues([head]);
    return sh;
  }
  // older sheet with fewer columns (6 groups) -> rewrite it with the new header, keeping every row
  const have = sh.getLastColumn() ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String) : [];
  if (have.join('|') !== head.join('|') && have.length && have[0] === head[0]) {
    const last = sh.getLastRow();
    const old = last > 1 ? sh.getRange(2, 1, last - 1, have.length).getValues() : [];
    const rows = old.map(r => head.map(h => { const k = have.indexOf(h); return k < 0 ? '' : r[k]; }));
    sh.clear();
    sh.getRange(1, 1, 1, head.length).setNumberFormat('@').setValues([head]);
    if (rows.length) {
      const rg = sh.getRange(2, 1, rows.length, head.length);
      rg.setNumberFormat('@'); rg.setValues(rows);
    }
  }
  return sh;
}

// A dropdown / data-validation rule on a column (e.g. "هزینه, درآمد" on column G) makes Sheets refuse our writes. Remove such rules.
function noValidation_(sh) {
  try { sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).clearDataValidations(); } catch (err) {}
}

// Run this ONCE from the editor (select "authorize" > Run) after you revoked access in your Google account:
// it makes Google ask for permission again.
function ss_() {
  const ss = SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('This script is not attached to a sheet: open it from the sheet (Extensions > Apps Script) or fill SHEET_ID at the top.');
  return ss;
}

function authorize() {
  const ss = ss_();
  Logger.log('OK: ' + ss.getName());
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const req = JSON.parse(e.postData.contents);
    if (req.token !== TOKEN) return out_({error: 'bad token'});
    const now = new Date().toISOString();

    // ---- records ----
    const sh = sheet_('records', HEAD);
    const dsh = sheet_('deleted', DEL_HEAD);
    noValidation_(sh); noValidation_(dsh);
    const iDel = HEAD.indexOf('deleted'), iSync = HEAD.indexOf('synced_at'), iNo = HEAD.indexOf('no');
    const isDel = v => ['1', 'true', '1.0'].indexOf(String(v).trim().toLowerCase()) >= 0;
    const last = sh.getLastRow();
    let data = last > 1 ? sh.getRange(2, 1, last - 1, HEAD.length).getValues().filter(r => String(r[0]) !== '') : [];   // ignore blank rows
    const dlast = dsh.getLastRow();
    const tombs = dlast > 1 ? dsh.getRange(2, 1, dlast - 1, 3).getValues().map(r => r.map(String)).filter(r => r[0] !== '') : [];
    const tombSet = {};
    tombs.forEach(t => { tombSet[t[0]] = 1; });
    const newTombs = [];
    let changed = false;
    const addTomb = (u, ts) => { if (!tombSet[u]) { tombSet[u] = 1; newTombs.push([u, ts, now]); } };

    // rows still flagged deleted (older versions) become tombstones and leave the sheet
    data = data.filter(row => {
      if (isDel(row[iDel])) { addTomb(String(row[0]), String(row[1])); changed = true; return false; }
      return true;
    });
    const pos = {};
    data.forEach((row, i) => { pos[String(row[0])] = i; });

    const accepted = {};
    (req.records || []).forEach(r => {
      const u = String(r.uuid);
      if (isDel(r.deleted)) {                                   // delete: remove the row for good
        if (pos[u] !== undefined) { data[pos[u]] = null; delete pos[u]; changed = true; }
        if (!tombSet[u]) { addTomb(u, String(r.updated_at)); changed = true; }
        accepted[u] = 1;
        return;
      }
      if (tombSet[u]) return;                                   // already deleted elsewhere: the client gets the tombstone
      const row = HEAD.map(h => h === 'synced_at' ? now : (h === 'no' ? '' : (r[h] === undefined || r[h] === null ? '' : String(r[h]))));
      const i = pos[u];
      if (i === undefined) {
        pos[u] = data.length; data.push(row); accepted[u] = 1; changed = true;
      } else if (String(data[i][1]) < String(r.updated_at)) {   // newer than the sheet copy
        data[i] = row; accepted[u] = 1; changed = true;
      }
    });
    data = data.filter(row => row !== null);

    // pull = rows and tombstones that changed since the client's last sync
    const since = String(req.since || '');
    const pull = [];
    data.forEach(row => {
      if (String(row[iSync]) > since && !accepted[String(row[0])]) {
        const o = {};
        HEAD.forEach((h, k) => { o[h] = row[k]; });
        pull.push(o);
      }
    });
    tombs.concat(newTombs).forEach(t => {
      if (t[2] > since && !accepted[t[0]]) pull.push({uuid: t[0], updated_at: t[1], deleted: '1'});
    });

    if (newTombs.length) {
      const rg = dsh.getRange(dsh.getLastRow() + 1, 1, newTombs.length, 3);
      rg.setNumberFormat('@'); rg.setValues(newTombs);
    }
    if (changed) {
      // re-index: order by date, time, created_at, uuid and number 1..N (the apps use the very same rule)
      const K = [HEAD.indexOf('g_date'), HEAD.indexOf('time'), HEAD.indexOf('created_at'), 0];
      data.sort((a, b) => {
        for (const k of K) { const x = String(a[k]), y = String(b[k]); if (x < y) return -1; if (x > y) return 1; }
        return 0;
      });
      data.forEach((row, i) => { row[iNo] = String(i + 1); });
      if (last > 1) sh.getRange(2, 1, last - 1, HEAD.length).clearContent();
      if (data.length) {
        const rg = sh.getRange(2, 1, data.length, HEAD.length);
        rg.setNumberFormat('@');          // keep dates/times as plain text
        rg.setValues(data);
      }
    }

    // ---- shared settings stored in the 'meta' sheet: option names and (budgets + opening balances) ----
    const meta = sheet_('meta', META_HEAD);
    const optOut = syncMeta_(meta, 'options', req.options, req.options_known);
    const cfgOut = syncMeta_(meta, 'config', req.config, req.config_known);

    return out_({now: now, records: pull, options: optOut, config: cfgOut});
  } catch (err) {
    return out_({error: String(err)});
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return out_({ok: true, info: 'ledger sync endpoint'});
}

// One row in the 'meta' sheet per key. The newest stamp wins; returns the stored value when the caller does not have it yet.
function syncMeta_(meta, key, incoming, knownStamp) {
  const last = meta.getLastRow();
  const rows = last > 1 ? meta.getRange(2, 1, last - 1, 3).getValues() : [];
  const i = rows.findIndex(r => String(r[0]) === key);
  let json = i >= 0 ? String(rows[i][1]) : '';
  let stamp = i >= 0 ? String(rows[i][2]) : '';
  if (incoming && incoming.json && String(incoming.updated_at) > stamp) {
    json = incoming.json;
    stamp = String(incoming.updated_at);
    const row = [key, json, stamp];
    if (i >= 0) {
      meta.getRange(i + 2, 1, 1, 3).setValues([row]);
    } else {
      const rg = meta.getRange(last + 1, 1, 1, 3);
      rg.setNumberFormat('@');
      rg.setValues([row]);
    }
  }
  return (stamp && stamp > String(knownStamp || '')) ? {json: json, updated_at: stamp} : null;
}
