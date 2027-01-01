/**
 * "Sync COROS" button on the Dashboard.
 *
 * Setup:
 *   1. Add this as a new script file named Sync.
 *   2. In doGet(e), right under the ouraRoute_ line, add:
 *        const sync = syncRoute_(e); if (sync) return sync;
 *   3. Script Properties: add SYNC_TOKEN (the token made for the "COROS sync button" task).
 *   4. Deploy > Manage deployments > edit > New version > Deploy.
 *
 * The token can only start that one task. Never put it in the website or the repo.
 */
const SYNC_URL = 'https://api.anthropic.com/v1/claude_code/routines/trig_01LMfuNqg2S6D77UqzSiyq5M/fire';

function syncRoute_(e) {
  const prm = (e && e.parameter) || {};
  if (prm.action !== 'sync' && prm.action !== 'syncstatus') return null;
  let out;
  try {
    const p = PropertiesService.getScriptProperties(), pass = String(p.getProperty('PASSCODE') || '').trim();
    if (!pass || String(prm.key || '').trim() !== pass) out = { ok: false, error: 'unauthorized' };
    else if (prm.action === 'sync') out = syncStart_(p);
    else {
      const last = syncLast_();
      // finished: drop the 5-minute coach cache so the new climbing total shows right away
      if (last !== String(prm.since || '')) CacheService.getScriptCache().remove(COACH_CACHE_KEY);
      out = { ok: true, sync: true, last: last };
    }
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function syncStart_(p) {
  const token = String(p.getProperty('SYNC_TOKEN') || '').trim();
  if (!token) return { ok: false, error: 'Add SYNC_TOKEN in Script Properties' };
  const last = syncLast_(), cache = CacheService.getScriptCache();
  if (cache.get('sync_started') === last + '#') return { ok: true, sync: true, last: last }; // one is already running
  const r = UrlFetchApp.fetch(SYNC_URL, {
    method: 'post', contentType: 'application/json', payload: '{}', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + token, 'anthropic-version': '2023-06-01' }
  });
  const code = r.getResponseCode();
  if (code === 401 || code === 403) return { ok: false, error: 'The sync token was not accepted' };
  if (code === 429) return { ok: false, error: 'Too many syncs. Try again later' };
  if (code !== 200) return { ok: false, error: 'Sync could not start (' + code + ')' };
  cache.put('sync_started', last + '#', 240);
  return { ok: true, sync: true, last: last };
}

/** The "Last Sync" row of the Coach tab, written by the task when it finishes. */
function syncLast_() {
  const s = ouraSS_().getSheetByName('Coach');
  const row = s.getRange(1, 1, s.getLastRow(), 2).getDisplayValues().filter(r => r[0] === 'Last Sync')[0];
  return row ? row[1] : '';
}
