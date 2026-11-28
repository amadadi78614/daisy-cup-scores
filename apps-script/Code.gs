/**
 * Daisy Cup 2026 – score capture API
 * Standalone Apps Script web app. Reads and writes the Daisy Cup Google Sheet.
 * Deploy: Deploy > New deployment > Web app > Execute as: Me > Who has access: Anyone.
 * Writes only touch the input (yellow) cells. All calculations stay in the sheet.
 */
const SHEET_ID = '1dNeMKx-IVHy4ICjKW-P5XXb9SywPVeQ6pb3Sqsq_deM';
const DEFAULT_PIN = '2811'; // change in Project Settings > Script properties > PIN

function pin_() {
  return PropertiesService.getScriptProperties().getProperty('PIN') || DEFAULT_PIN;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) || 'data';
    if (action === 'ping') return json_({ ok: true });
    if (action === 'checkpin') return json_({ ok: e.parameter.pin === pin_() });
    return json_({ ok: true, data: readAll_() });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    if (String(body.pin) !== pin_()) return json_({ ok: false, error: 'Wrong PIN' });
    lock.waitLock(15000);
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const row = Number(body.row);

    if (body.action === 'group') {
      if (!(row >= 5 && row <= 49)) throw new Error('Invalid row');
      const v = clean_(body.values, 2);
      if (v[0] !== '' || v[1] !== '') {
        const a = v[0], b = v[1];
        const ok = a !== '' && b !== '' && Math.max(a, b) === 4 && Math.min(a, b) >= 0 && Math.min(a, b) <= 3;
        if (!ok) throw new Error('Group score must be 4-0, 4-1, 4-2 or 4-3');
      }
      ss.getSheetByName('Group Fixtures').getRange(row, 9, 1, 2).setValues([v]);
    } else if (body.action === 'ko') {
      if (['Championship', 'Plate'].indexOf(body.tab) < 0) throw new Error('Invalid draw');
      if (!(row >= 5 && row <= 11)) throw new Error('Invalid row');
      const v = clean_(body.values, 6);
      ss.getSheetByName(body.tab).getRange(row, 6, 1, 6).setValues([v]);
    } else if (body.action === 'tie') {
      if (!(row >= 5 && row <= 22)) throw new Error('Invalid row');
      const col = body.col === 'L' ? 12 : 10;
      const v = clean_([body.value], 1);
      ss.getSheetByName('Standings').getRange(row, col).setValue(v[0]);
    } else {
      throw new Error('Unknown action');
    }
    SpreadsheetApp.flush();
    return json_({ ok: true, data: readAll_() });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function clean_(arr, n) {
  const out = [];
  for (let i = 0; i < n; i++) {
    const x = arr && arr[i];
    if (x === '' || x === null || x === undefined) { out.push(''); continue; }
    const num = Number(x);
    if (!Number.isInteger(num) || num < 0 || num > 20) throw new Error('Scores must be whole numbers');
    out.push(num);
  }
  return out;
}

function readAll_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const fx = ss.getSheetByName('Group Fixtures').getRange('A5:K49').getDisplayValues();
  const st = ss.getSheetByName('Standings').getRange('A5:N22').getDisplayValues();
  const sd = ss.getSheetByName('Seeding').getRange('A5:F22').getDisplayValues();
  const ctl = ss.getSheetByName('Control').getRange('A5:B12').getDisplayValues();
  const fin = ss.getSheetByName('Final Results').getRange('A5:B8').getDisplayValues();
  const ko = tab => ss.getSheetByName(tab).getRange('A5:M11').getDisplayValues().map((r, i) => ({
    row: i + 5, match: r[0], time: r[1], court: r[2], p1: r[3], p2: r[4],
    s: [r[5], r[6], r[7], r[8], r[9], r[10]], status: r[11], winner: r[12]
  }));
  return {
    updated: new Date().toISOString(),
    fixtures: fx.map((r, i) => ({
      row: i + 5, match: r[0], start: r[1], court: r[2], group: r[3],
      slot1: r[4], p1: r[5], slot2: r[6], p2: r[7], g1: r[8], g2: r[9], status: r[10]
    })),
    standings: st.map((r, i) => ({
      row: i + 5, group: r[0], slot: r[1], pair: r[2], played: r[3], wins: r[4], losses: r[5],
      gw: r[6], gl: r[7], diff: r[8], tie: r[9], pos: r[10], xtie: r[11], seed: r[12], status: r[13]
    })).filter(x => x.slot),
    seeding: sd.map(r => ({ seed: r[0], draw: r[1], drawSeed: r[2], pair: r[3], group: r[4], points: r[5] })),
    championship: ko('Championship'),
    plate: ko('Plate'),
    control: ctl.map(r => ({ metric: r[0], value: r[1] })),
    finals: fin.map(r => ({ award: r[0], pair: r[1] }))
  };
}
