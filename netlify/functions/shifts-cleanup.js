// ONE-OFF (2 Dec 2026). Today's Excel imports put shifts on the wrong dates (Shifts read
// dd/mm text dates as mm/dd, e.g. 2 Jan landed on 1 Feb 2027).
//
// Clears the BNE team (AEL AU - BNE) schedule ready for the new 6-week roster import.
// Removes shifts and time off that are EITHER:
//   - created on 2 Dec 2026 (Brisbane), i.e. by today's imports, whatever date they landed on, OR
//   - starting on or after 2 Dec 2026 (shared or not).
// Anything before 2 Dec that was made on another day (the history) is left alone. Day notes too.
//
// POST (signed in to the staff app, as one of ADMINS):
//   {mode:'list'}                 → what would be removed (nothing is changed)
//   {mode:'delete', limit:200}    → removes up to `limit` of them; call again until remaining = 0
// Delete this file once the cleanup is done.
const { getAppToken, validateStaffToken } = require('./staff');

const TEAM = '2d11d80c-1357-4fb5-9325-d5646295c102';          // AEL AU - BNE
const FROM = Date.parse('2026-12-01T14:00:00Z');                // 2 Dec 2026 00:00 Brisbane (UTC+10)
const TO = Date.parse('2026-12-02T14:00:00Z');                  // 3 Dec 2026 00:00 Brisbane
const ADMINS = String(process.env.CLEANUP_ADMINS || 'a.mclennan@ael.co').toLowerCase().split(/[;,\s]+/).filter(Boolean);
const G = 'https://graph.microsoft.com/v1.0';

async function gfetch(token, url, opts) {
  const actAs = String(process.env.SHIFTS_ACT_AS || '').trim();
  const tries = actAs ? [{}, { 'MS-APP-ACTS-AS': actAs }] : [{}];
  let r;
  for (const extra of tries) {
    r = await fetch(url, { ...(opts || {}), headers: { Authorization: 'Bearer ' + token, 'Content-Type': 'application/json', ...extra } });
    if (r.ok || (r.status !== 403 && r.status !== 400)) return r;
  }
  return r;
}

async function listAll(token, kind) {
  const out = [];
  let url = `${G}/teams/${TEAM}/schedule/${kind}`;
  while (url) {
    const r = await gfetch(token, url);
    if (!r.ok) throw new Error(`read ${kind} ${r.status} ${(await r.text()).slice(0, 300)}`);
    const j = await r.json();
    out.push(...(j.value || []));
    url = j['@odata.nextLink'] || '';
  }
  return out;
}

// Everything to remove, as {kind, id, start, end, label, shared, userId, by}.
async function targets(token) {
  const [shifts, timesOff] = await Promise.all([listAll(token, 'shifts'), listAll(token, 'timesOff')]);
  const pick = (items, kind, sharedKey, draftKey, labelOf) => items
    .map(it => ({ it, d: it[draftKey] || it[sharedKey] }))
    .filter(({ it, d }) => {
      if (!d) return false;
      const c = Date.parse(it.createdDateTime || '');
      return (c >= FROM && c < TO) || Date.parse(d.startDateTime || '') >= FROM;
    })
    .map(({ it, d }) => ({ kind, id: it.id, userId: it.userId, start: d.startDateTime, end: d.endDateTime, label: labelOf(d), shared: !!it[sharedKey],
      by: ((it.lastModifiedBy || {}).user || {}).displayName || ((it.lastModifiedBy || {}).application || {}).displayName || '?' }));
  return {
    list: [
      ...pick(shifts, 'shifts', 'sharedShift', 'draftShift', d => d.displayName || ''),
      ...pick(timesOff, 'timesOff', 'sharedTimeOff', 'draftTimeOff', () => 'Time off'),
    ],
    seen: { shifts: shifts.length, timesOff: timesOff.length },
  };
}

exports.handler = async (event) => {
  const headers = { 'Content-Type': 'application/json', 'Cache-Control': 'no-store' };
  const user = await validateStaffToken(event.headers && (event.headers.authorization || event.headers.Authorization));
  if (!user) return { statusCode: 401, headers, body: '{"error":"sign in"}' };
  if (!ADMINS.includes(String(user.email).toLowerCase())) return { statusCode: 403, headers, body: '{"error":"not allowed"}' };
  let body = {};
  try { body = JSON.parse(event.body || '{}'); } catch (_) {}
  try {
    const token = await getAppToken();
    const { list, seen } = await targets(token);
    if (body.mode !== 'delete') {
      const byMonth = {}, byWho = {};
      for (const t of list) {
        const k = String(t.start).slice(0, 7) + ' ' + t.kind; byMonth[k] = (byMonth[k] || 0) + 1;
        byWho[t.by] = (byWho[t.by] || 0) + 1;
      }
      return { statusCode: 200, headers, body: JSON.stringify({ mode: 'list', seen, count: list.length, shared: list.filter(t => t.shared).length, byWho, byMonth, sample: list.slice(0, 15) }) };
    }
    const limit = Math.max(1, Math.min(400, Number(body.limit) || 200));
    const batch = list.slice(0, limit);
    let deleted = 0; const errors = [];
    for (let i = 0; i < batch.length; i += 20) {                     // Graph $batch: 20 requests per call
      const chunk = batch.slice(i, i + 20);
      const r = await gfetch(token, `${G}/$batch`, { method: 'POST', body: JSON.stringify({
        requests: chunk.map((t, n) => ({ id: String(n), method: 'DELETE', url: `/teams/${TEAM}/schedule/${t.kind}/${t.id}`,
          ...(process.env.SHIFTS_ACT_AS ? { headers: { 'MS-APP-ACTS-AS': String(process.env.SHIFTS_ACT_AS).trim() } } : {}) })),
      }) });
      if (!r.ok) { errors.push(`batch ${r.status}`); continue; }
      for (const resp of ((await r.json()).responses || [])) {
        if (resp.status >= 200 && resp.status < 300) deleted++;
        else if (errors.length < 10) errors.push(`${resp.status} ${JSON.stringify(resp.body || '').slice(0, 200)}`);
      }
    }
    return { statusCode: 200, headers, body: JSON.stringify({ mode: 'delete', deleted, remaining: list.length - deleted, errors }) };
  } catch (e) {
    console.error('shifts-cleanup', e);
    return { statusCode: 502, headers, body: JSON.stringify({ error: String(e.message || e) }) };
  }
};
