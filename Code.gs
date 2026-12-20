const KEY = 'ividey-ningalude-rahasya-key';

function sh_(name, head) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); s.appendRow(head); }
  return s;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const o = JSON.parse(e.postData.contents);
    const name = String(o.name || '').slice(0, 40);
    const phone = String(o.phone || '').slice(0, 20);
    if (o.action === 'login') {
      const s = sh_('logins', ['ts', 'name', 'phone', 'dev']);
      s.appendRow([Number(o.ts) || Date.now(), name, '', String(o.dev || '').slice(0, 60)]);
      s.getRange(s.getLastRow(), 3).setNumberFormat('@').setValue(phone);
    } else if (o.action === 'score') {
      const best = Number(o.best) || 0;
      const s = sh_('scores', ['name', 'phone', 'best', 'ts']);
      const rows = s.getDataRange().getValues();
      const dg = phone.replace(/\D/g, '');
      let found = 0;
      for (let i = 1; i < rows.length; i++) {
        const same = dg ? String(rows[i][1]).replace(/\D/g, '') === dg
                        : String(rows[i][0]).toLowerCase() === name.toLowerCase();
        if (same) {
          found = i + 1;
          if (best > Number(rows[i][2])) s.getRange(found, 1, 1, 4).setValues([[name, rows[i][1], best, Date.now()]]);
          break;
        }
      }
      if (!found) {
        s.appendRow([name, '', best, Date.now()]);
        s.getRange(s.getLastRow(), 2).setNumberFormat('@').setValue(phone);
      }
    }
  } catch (err) {
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput('ok');
}

function doGet(e) {
  const p = e.parameter || {};
  let out;
  if (p.action === 'list' && p.key === KEY) {
    const rows = n => {
      const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(n);
      return s ? s.getDataRange().getValues().slice(1) : [];
    };
    out = {
      logins: rows('logins').map(r => ({ ts: r[0], name: r[1], phone: String(r[2]), dev: r[3] })),
      scores: rows('scores').map(r => ({ name: r[0], phone: String(r[1]), best: r[2] }))
    };
  } else {
    out = { error: 'forbidden' };
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}
