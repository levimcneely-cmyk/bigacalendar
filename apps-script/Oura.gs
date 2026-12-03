/**
 * Oura → "Oura" tab sync for the Annual Outlook (bigacalendar) Apps Script project.
 *
 * One-time setup (Apps Script editor):
 *   1. Project Settings → Script Properties → add:
 *        OURA_CLIENT_ID      (from developer.ouraring.com)
 *        OURA_CLIENT_SECRET  (from developer.ouraring.com — never commit this)
 *        OURA_REDIRECT_URI   https://levimcneely.com/bigacalendar/oura-callback.html
 *   2. In your existing doGet(e), add as the FIRST line:
 *        const oura = ouraRoute_(e); if (oura) return oura;
 *   3. Deploy → Manage deployments → Edit (pencil) → Version: New version → Deploy
 *      (keeps the same /exec URL the site already uses).
 *   4. Run ouraSetup() once (creates the tabs and the hourly trigger; approve permissions).
 *   5. Run ouraConnect(), open the URL it logs, approve in Oura. The callback page finishes the job.
 *
 * Oura is the source of truth for sleep, HRV, resting HR, readiness, and temperature.
 */

const OURA = {
  AUTH: 'https://cloud.ouraring.com/oauth/authorize',
  TOKEN: 'https://api.ouraring.com/oauth/token',
  API: 'https://api.ouraring.com/v2/usercollection/',
  SCOPES: 'daily heartrate personal workout',
  TAB: 'Oura',
  LOG_TAB: 'Coach Log',
  SHEET_ID: '1U7KVXS00x7YCWm74F-rhPPK2TOp_QSRHgOSJBtzHu-8', // Big A$$ Calendar Info (Responses)
  DAYS_BACK: 7,
  TZ: 'America/Indiana/Indianapolis',
};

const OURA_HEADERS = [
  'Date', 'Readiness', 'Sleep Score', 'Sleep (h)', 'Efficiency %', 'Avg HRV (ms)',
  'Lowest HR', 'Avg Sleep HR', 'Temp Dev (°C)', 'HRV Balance', 'Recovery Index',
  'Activity Score', 'Steps', 'Stress', 'Resilience', 'Bedtime', 'Wake', 'Updated',
];
const LOG_HEADERS = ['Run At', 'Date Affected', 'Action', 'Workout', 'Reason'];
const COACH_TAB = 'Coach';
const COACH_FIELDS = ['Updated', 'Status', 'Call', 'Workout', 'Details', 'Reason', 'Strength', 'Next 7 Days', 'Heads Up', 'Weather'];

/* Weather overlay (home = Greenwood, IN). Training windows: midday 11–1 at home, evening ~7 PM otherwise. */
const WX = {
  TAB: 'Weather',
  LAT: 39.6137, LON: -86.1067, PLACE: 'Greenwood',
  WINDOWS: [{ name: 'Midday 11–1', hours: [11, 12, 13], end: 14 }, { name: 'Evening 7 PM', hours: [19], end: 20 }],
  RUN_INSIDE_BELOW: 20, RUN_OUTSIDE_ABOVE: 55,   // °F; in between = either
  RIDE_OUTSIDE_FROM: 50, RIDE_MAX_WIND: 10,       // °F, mph
  WET_PRECIP_PCT: 50,                             // ≥ this chance of precip in the window = inside for both
};
const WX_HEADERS = ['Date', 'Window', 'Temp °F', 'Feels °F', 'Wind mph', 'Gust mph', 'Wind From', 'Precip %', 'Conditions', 'Run', 'Ride', 'Sunrise', 'Sunset', 'Dark', 'Updated'];

/* ---------------- setup ---------------- */

function ouraSetup() {
  const ss = ouraSS_();
  ouraTab_(ss, OURA.TAB, OURA_HEADERS);
  ouraTab_(ss, OURA.LOG_TAB, LOG_HEADERS);
  coachTab_(ss);
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'ouraSync')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('ouraSync').timeBased().everyHours(1).create();
  Logger.log('Oura tabs ready and hourly sync trigger installed.');
}

function ouraConnect() {
  const p = ouraProps_();
  ['OURA_CLIENT_ID', 'OURA_CLIENT_SECRET', 'OURA_REDIRECT_URI'].forEach(k => {
    if (!p.getProperty(k)) throw new Error('Missing Script Property ' + k);
  });
  const state = Utilities.getUuid();
  p.setProperties({ OURA_STATE: state, OURA_STATE_TS: String(Date.now()) });
  const url = OURA.AUTH + '?' + [
    'response_type=code',
    'client_id=' + encodeURIComponent(p.getProperty('OURA_CLIENT_ID').trim()),
    'redirect_uri=' + encodeURIComponent(p.getProperty('OURA_REDIRECT_URI').trim()),
    'scope=' + encodeURIComponent(OURA.SCOPES),
    'state=' + state,
  ].join('&');
  Logger.log('Open this within 15 minutes:\n' + url);
  return url;
}

/* ---------------- web route (called from doGet) ---------------- */

function ouraRoute_(e) {
  const prm = (e && e.parameter) || {};
  // Site load with &coach=1: run the normal doGet (passcode check included), then attach coach data.
  if (prm.coach === '1' && !prm.action) {
    const inner = Object.assign({}, prm);
    delete inner.coach;
    const res = doGet({ parameter: inner, parameters: {}, queryString: '' });
    let j;
    try { j = JSON.parse(res.getContent()); } catch (x) { return res; }
    if (j && j.ok) {
      try { j.coach = coachData_(); } catch (x) { j.coach = { error: String(x.message || x) }; }
    }
    return ContentService.createTextOutput(JSON.stringify(j)).setMimeType(ContentService.MimeType.JSON);
  }
  if (prm.action !== 'ouraCallback') return null;
  let out;
  try {
    out = ouraExchange_(prm.code, prm.state);
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function ouraExchange_(code, state) {
  const p = ouraProps_();
  const expected = p.getProperty('OURA_STATE');
  const age = Date.now() - Number(p.getProperty('OURA_STATE_TS') || 0);
  if (!code || !state || !expected || state !== expected || age > 15 * 60 * 1000) {
    throw new Error('That sign-in link expired or didn’t match. Run ouraConnect() again.');
  }
  p.deleteProperty('OURA_STATE');
  p.deleteProperty('OURA_STATE_TS');
  ouraTokenRequest_({
    grant_type: 'authorization_code',
    code: code,
    redirect_uri: p.getProperty('OURA_REDIRECT_URI').trim(),
  });
  return { ok: true, rows: ouraSync() };
}

/* ---------------- tokens ---------------- */

function ouraProps_() { return PropertiesService.getScriptProperties(); }

function ouraTokenRequest_(payload) {
  const p = ouraProps_();
  const id = String(p.getProperty('OURA_CLIENT_ID') || '').trim();
  const secret = String(p.getProperty('OURA_CLIENT_SECRET') || '').trim();
  // Try client credentials in the body first, then HTTP Basic (both are valid OAuth2 client auth).
  let r = UrlFetchApp.fetch(OURA.TOKEN, {
    method: 'post', muteHttpExceptions: true,
    payload: Object.assign({}, payload, { client_id: id, client_secret: secret }),
  });
  if (r.getResponseCode() === 401) {
    r = UrlFetchApp.fetch(OURA.TOKEN, {
      method: 'post', muteHttpExceptions: true, payload: payload,
      headers: { Authorization: 'Basic ' + Utilities.base64Encode(id + ':' + secret) },
    });
  }
  const body = r.getContentText() || '{}';
  let j = {};
  try { j = JSON.parse(body); } catch (e) {}
  if (r.getResponseCode() !== 200 || !j.access_token) {
    throw new Error('Oura token error ' + r.getResponseCode() + ': ' + body.slice(0, 200));
  }
  // Oura refresh tokens are single-use: always store the new one.
  p.setProperties({
    OURA_ACCESS_TOKEN: j.access_token,
    OURA_REFRESH_TOKEN: j.refresh_token || p.getProperty('OURA_REFRESH_TOKEN') || '',
    OURA_EXPIRES: String(Date.now() + (Number(j.expires_in) || 3600) * 1000 - 5 * 60 * 1000),
  });
  return j.access_token;
}

function ouraAccessToken_() {
  const p = ouraProps_();
  const tok = p.getProperty('OURA_ACCESS_TOKEN');
  if (tok && Date.now() < Number(p.getProperty('OURA_EXPIRES') || 0)) return tok;
  const rt = p.getProperty('OURA_REFRESH_TOKEN');
  if (!rt) throw new Error('Oura isn’t connected yet. Run ouraConnect().');
  return ouraTokenRequest_({ grant_type: 'refresh_token', refresh_token: rt });
}

/* ---------------- API ---------------- */

function ouraGet_(path, params, optional) {
  const tok = ouraAccessToken_();
  let out = [], next = null;
  do {
    const q = Object.assign({}, params, next ? { next_token: next } : {});
    const qs = Object.keys(q).map(k => k + '=' + encodeURIComponent(q[k])).join('&');
    const r = UrlFetchApp.fetch(OURA.API + path + '?' + qs, {
      headers: { Authorization: 'Bearer ' + tok }, muteHttpExceptions: true,
    });
    const code = r.getResponseCode();
    if (code !== 200) {
      if (optional) return [];
      throw new Error('Oura ' + path + ' ' + code + ': ' + r.getContentText().slice(0, 200));
    }
    const j = JSON.parse(r.getContentText());
    out = out.concat(j.data || []);
    next = j.next_token;
  } while (next);
  return out;
}

/* ---------------- sync ---------------- */

function ouraSync() {
  try { weatherSync(); } catch (e) { console.warn('weatherSync: ' + e); }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return 0;
  try {
    const fmt = d => Utilities.formatDate(d, OURA.TZ, 'yyyy-MM-dd');
    const now = new Date();
    const start = fmt(new Date(now.getTime() - OURA.DAYS_BACK * 864e5));
    const end = fmt(new Date(now.getTime() + 864e5)); // end_date is exclusive on some routes
    const range = { start_date: start, end_date: end };

    const byDay = {};
    const row = d => byDay[d] || (byDay[d] = {});

    ouraGet_('daily_readiness', range).forEach(x => {
      const o = row(x.day), c = x.contributors || {};
      o.readiness = x.score;
      o.temp = x.temperature_deviation;
      o.hrvBalance = c.hrv_balance;
      o.recoveryIndex = c.recovery_index;
    });
    ouraGet_('daily_sleep', range).forEach(x => { row(x.day).sleepScore = x.score; });

    // Main sleep = longest long_sleep period that day.
    ouraGet_('sleep', range).forEach(x => {
      if (x.type && x.type !== 'long_sleep' && x.type !== 'sleep') return;
      const o = row(x.day);
      if (o._dur && o._dur >= (x.total_sleep_duration || 0)) return;
      o._dur = x.total_sleep_duration || 0;
      o.sleepH = x.total_sleep_duration != null ? Math.round(x.total_sleep_duration / 36) / 100 : '';
      o.eff = x.efficiency;
      o.hrv = x.average_hrv;
      o.lowHR = x.lowest_heart_rate;
      o.avgHR = x.average_heart_rate != null ? Math.round(x.average_heart_rate * 10) / 10 : '';
      o.bed = x.bedtime_start ? Utilities.formatDate(new Date(x.bedtime_start), OURA.TZ, 'h:mm a') : '';
      o.wake = x.bedtime_end ? Utilities.formatDate(new Date(x.bedtime_end), OURA.TZ, 'h:mm a') : '';
    });
    ouraGet_('daily_activity', range).forEach(x => {
      const o = row(x.day);
      o.activity = x.score;
      o.steps = x.steps;
    });
    ouraGet_('daily_stress', range, true).forEach(x => { row(x.day).stress = x.day_summary; });
    ouraGet_('daily_resilience', range, true).forEach(x => { row(x.day).resilience = x.level; });

    const stamp = Utilities.formatDate(now, OURA.TZ, 'yyyy-MM-dd HH:mm');
    const v = x => (x === undefined || x === null ? '' : x);
    const rows = Object.keys(byDay).sort().map(d => {
      const o = byDay[d];
      return [d, v(o.readiness), v(o.sleepScore), v(o.sleepH), v(o.eff), v(o.hrv), v(o.lowHR),
        v(o.avgHR), v(o.temp), v(o.hrvBalance), v(o.recoveryIndex), v(o.activity), v(o.steps),
        v(o.stress), v(o.resilience), v(o.bed), v(o.wake), stamp];
    });
    ouraUpsert_(rows);
    return rows.length;
  } finally {
    lock.releaseLock();
  }
}

/* ---------------- coach data for the site ---------------- */

function coachData_() {
  const ss = ouraSS_();
  const rowsAsObjects = (sh, headers, n, fromBottom) => {
    if (!sh || sh.getLastRow() < 2) return [];
    const last = sh.getLastRow(), count = Math.min(n, last - 1);
    const start = fromBottom ? last - count + 1 : 2;
    return sh.getRange(start, 1, count, headers.length).getDisplayValues()
      .filter(r => r[0] !== '')
      .map(r => headers.reduce((o, h, i) => (o[h] = r[i], o), {}));
  };
  const oura = rowsAsObjects(ss.getSheetByName(OURA.TAB), OURA_HEADERS, 14, false); // newest first
  const weather = rowsAsObjects(ss.getSheetByName(WX.TAB), WX_HEADERS, 14, false); // soonest first
  const log = rowsAsObjects(ss.getSheetByName(OURA.LOG_TAB), LOG_HEADERS, 8, true).reverse(); // newest first
  const today = {};
  const c = ss.getSheetByName(COACH_TAB);
  if (c && c.getLastRow() > 1) {
    c.getRange(2, 1, c.getLastRow() - 1, 2).getDisplayValues().forEach(r => { if (r[0]) today[r[0]] = r[1]; });
  }
  return { oura: oura, log: log, today: today, weather: weather, place: WX.PLACE };
}

function coachTab_(ss) {
  let sh = ss.getSheetByName(COACH_TAB);
  if (!sh) sh = ss.insertSheet(COACH_TAB);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, COACH_FIELDS.length + 1, 2)
      .setValues([['Field', 'Value']].concat(COACH_FIELDS.map(f => [f, ''])));
    sh.getRange(1, 1, 1, 2).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

/* ---------------- weather ---------------- */

function weatherSync() {
  const url = 'https://api.open-meteo.com/v1/forecast?latitude=' + WX.LAT + '&longitude=' + WX.LON +
    '&hourly=temperature_2m,apparent_temperature,wind_speed_10m,wind_gusts_10m,wind_direction_10m,precipitation_probability,weather_code' +
    '&daily=sunrise,sunset&temperature_unit=fahrenheit&wind_speed_unit=mph&timezone=' + encodeURIComponent(OURA.TZ) + '&forecast_days=7';
  const r = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) throw new Error('Open-Meteo ' + r.getResponseCode());
  const body = JSON.parse(r.getContentText());
  const h = body.hourly;
  const sun = {}; // 'yyyy-MM-dd' -> { rise: 'HH:MM', set: 'HH:MM' } (local time strings)
  (body.daily && body.daily.time || []).forEach((d, i) => { sun[d] = { rise: body.daily.sunrise[i].slice(11, 16), set: body.daily.sunset[i].slice(11, 16) }; });
  const mins = hm => { const [a, b] = hm.split(':').map(Number); return a * 60 + b; };
  const ampm = hm => { let [a, b] = hm.split(':').map(Number); const p = a >= 12 ? 'PM' : 'AM'; a = a % 12 || 12; return a + ':' + (b < 10 ? '0' : '') + b + ' ' + p; };
  const at = {}; // 'yyyy-MM-ddTHH' -> index
  h.time.forEach((t, i) => { at[t.slice(0, 13)] = i; });
  const days = [...new Set(h.time.map(t => t.slice(0, 10)))];
  const stamp = Utilities.formatDate(new Date(), OURA.TZ, 'yyyy-MM-dd HH:mm');
  const pad = n => (n < 10 ? '0' : '') + n;
  const rows = [];
  days.forEach(d => WX.WINDOWS.forEach(w => {
    const idx = w.hours.map(hr => at[d + 'T' + pad(hr)]).filter(i => i !== undefined);
    if (!idx.length) return;
    const mean = k => idx.reduce((a, i) => a + h[k][i], 0) / idx.length;
    const max = k => Math.max(...idx.map(i => h[k][i]));
    const temp = Math.round(mean('temperature_2m'));
    const wind = Math.round(max('wind_speed_10m'));
    const dir = wxCompass_(h.wind_direction_10m[idx[Math.floor(idx.length / 2)]]);
    const precip = Math.round(max('precipitation_probability'));
    const wet = precip >= WX.WET_PRECIP_PCT || max('weather_code') >= 51; // drizzle, rain, snow, storms
    const sd = sun[d];
    // Dark if any part of the window (start hour to end) falls before sunrise or after sunset.
    const dark = sd ? (w.hours[0] * 60 < mins(sd.rise) || w.end * 60 > mins(sd.set)) : false;
    const run = wet ? 'Inside (rain)' : dark ? 'Inside (dark)' : temp < WX.RUN_INSIDE_BELOW ? 'Inside (cold)' : temp > WX.RUN_OUTSIDE_ABOVE ? 'Outside' : 'Either';
    const ride = wet ? 'Inside (rain)' : dark ? 'Inside (dark)' : temp < WX.RIDE_OUTSIDE_FROM ? 'Inside (cold)' : wind > WX.RIDE_MAX_WIND ? 'Inside (wind)' : 'Outside';
    rows.push([d, w.name, temp, Math.round(mean('apparent_temperature')), wind, Math.round(max('wind_gusts_10m')), dir,
      precip, wxText_(max('weather_code')), run, ride, sd ? ampm(sd.rise) : '', sd ? ampm(sd.set) : '', dark ? 'Yes' : 'No', stamp]);
  }));
  const sh = ouraTab_(ouraSS_(), WX.TAB, WX_HEADERS);
  sh.getRange(1, 1, 1, WX_HEADERS.length).setValues([WX_HEADERS]).setFontWeight('bold');
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(sh.getLastColumn(), WX_HEADERS.length)).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, WX_HEADERS.length).setValues(rows);
  return rows.length;
}

function wxCompass_(deg) {
  const p = ['N', 'NNE', 'NE', 'ENE', 'E', 'ESE', 'SE', 'SSE', 'S', 'SSW', 'SW', 'WSW', 'W', 'WNW', 'NW', 'NNW'];
  return p[Math.round(((deg % 360) + 360) % 360 / 22.5) % 16];
}

function wxText_(c) {
  if (c >= 95) return 'Thunderstorms';
  if (c >= 85) return 'Snow showers';
  if (c >= 80) return 'Rain showers';
  if (c >= 71) return 'Snow';
  if (c >= 66) return 'Freezing rain';
  if (c >= 61) return 'Rain';
  if (c >= 51) return 'Drizzle';
  if (c >= 45) return 'Fog';
  if (c >= 3) return 'Cloudy';
  if (c >= 1) return 'Partly cloudy';
  return 'Clear';
}

/* ---------------- sheet helpers ---------------- */

function ouraSS_() {
  return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(OURA.SHEET_ID);
}

function ouraTab_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('@'); // keep dates as plain yyyy-mm-dd text
  }
  return sh;
}

function ouraUpsert_(rows) {
  if (!rows.length) return;
  const sh = ouraTab_(ouraSS_(), OURA.TAB, OURA_HEADERS);
  const last = sh.getLastRow();
  const existing = last > 1 ? sh.getRange(2, 1, last - 1, 1).getDisplayValues().map(r => r[0]) : [];
  const idx = {};
  existing.forEach((d, i) => { idx[d] = i + 2; });
  const append = [];
  rows.forEach(r => {
    if (idx[r[0]]) sh.getRange(idx[r[0]], 1, 1, r.length).setValues([r]);
    else append.push(r);
  });
  if (append.length) sh.getRange(sh.getLastRow() + 1, 1, append.length, append[0].length).setValues(append);
  if (sh.getLastRow() > 2) sh.getRange(2, 1, sh.getLastRow() - 1, OURA_HEADERS.length).sort({ column: 1, ascending: false });
}
