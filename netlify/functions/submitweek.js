// Saves ONE of the signed-in staff member's weeks — REPLACES their rows for that
// week: the new rows are written first and only then are the old ones removed,
// so a save that fails part-way is undone and leaves the week as it was. Week boundary is the home site's; hours are per
// the day's chosen site; allowances are validated against that day's site.
//
// Submit stays WEEKLY even for fortnightly staff: a fortnightly worker's app shows both
// weeks of the pay period but saves one week at a time, so each save targets the single week
// its days fall in (one of the period's weeks, or a sent-back week being fixed).
//
// Locking moved from Approved → PROCESSED: a day/week locks only once payroll has stamped it
// processed (the Notes marker). An approved-but-unprocessed day stays editable — if the worker
// edits it (the app flags that day `edited`) its approved rows are replaced with fresh Submitted
// rows, so it drops back to Submitted and must be re-approved (approved hours always = paid hours).
// Approved days the worker did NOT edit are kept exactly as they are.
const { getAppToken, validateStaffToken, getActiveSites, getSitesMap, getWorkerInfo, getFortnightAnchor, getAllowancesBySite, allowedOnDate, periodContext, getUserEntries, getRejectedWeek, createItemResilient, deleteItem, pool, getWorkOrdersBySite, listedWorkOrder } = require('./staff');
const { getRoster, rosterLabel, allowanceForShift } = require('./roster-snapshot');

exports.handler = async (event) => {
  const headers = { 'Content-Type': 'application/json' };
  const bad = msg => ({ statusCode: 400, headers, body: JSON.stringify({ ok: false, error: msg }) });

  const user = await validateStaffToken(event.headers && (event.headers.authorization || event.headers.Authorization));
  if (!user) return { statusCode: 401, headers, body: '{"ok":false}' };

  let data;
  try { data = JSON.parse(event.body || '{}'); } catch { return bad('bad json'); }

  try {
    const token = await getAppToken();
    const sitesMap = await getSitesMap(token);
    const { homeSite, payCycle } = await getWorkerInfo(token, user.email, sitesMap);
    // No home site = not on the Workers list. Without it the pay-week boundary can't be
    // worked out (it would default to a Sunday close and mis-date the week), so refuse the
    // save until the office adds them. Prevents invisible / wrongly-dated timesheets.
    if (!homeSite) return bad("Your site isn't set up yet, so this week can't be saved. Please ask the office to add you to the staff list, then re-open the app.");
    const closeDayIdx = (sitesMap.byName[String(homeSite || '').toLowerCase()] || {}).closeDayIndex || 0;
    const anchor = await getFortnightAnchor(token);
    const rejected = await getRejectedWeek(token, user.id, closeDayIdx);
    const submittedDates = (Array.isArray(data.days) ? data.days : []).map(d => String(d.date || '').slice(0, 10)).filter(Boolean);
    // Candidate weeks the save could be for: the weeks of the current open period, plus the
    // sent-back week being fixed (deduped). Submit is weekly, so one save = one of these weeks.
    const candidates = [...periodContext(closeDayIdx, payCycle, anchor).weeks];
    if (rejected) for (const w of periodContext(closeDayIdx, payCycle, anchor, rejected).weeks) if (!candidates.some(c => c.weekStart === w.weekStart)) candidates.push(w);
    const target = submittedDates.length ? candidates.find(w => submittedDates.some(d => w.days.includes(d))) : null;
    if (!target) return bad('This week is no longer open — please reload and try again.');
    const open = new Set(target.days);
    const activeSites = new Set(await getActiveSites(token));
    const allowancesBySite = await getAllowancesBySite(token, sitesMap);
    const weeklySet = new Set(((allowancesBySite[homeSite] || {}).weekly) || []);
    const roster = await getRoster(token, user.id, sitesMap, target.days);   // the week's fixed roster (not trusted from the phone)
    const [woBySite, existing] = await Promise.all([
      getWorkOrdersBySite(token, sitesMap),
      getUserEntries(token, user.id, target.weekStart, target.weekEnd),
    ]);
    const savedWos = new Set(existing.map(it => String((it.fields || {}).WorkOrder || '').trim().toLowerCase()).filter(Boolean));

    // Lock point = PROCESSED (paid), detected from the payroll Notes marker — not merely approved.
    const isProcessed = it => /Processed for payroll by /i.test(String((it.fields || {}).Notes || ''));
    const isApproved = it => String((it.fields || {}).Status || '') === 'Approved';
    const isWeeklyRow = it => { const f = it.fields || {}; return String(f.RowType || 'Hours') === 'Allowance' && weeklySet.has(String(f.Allowance || f.WorkOrder || '').trim()); };
    const rowDate = it => String((it.fields || {}).EntryDate || '').slice(0, 10);
    // Days the worker chose to edit (the app flags an approved day it reopened for editing).
    const editedDates = new Set((Array.isArray(data.days) ? data.days : []).filter(d => d && d.edited).map(d => String(d.date || '').slice(0, 10)));
    const processedDates = new Set(existing.filter(it => isProcessed(it) && !isWeeklyRow(it)).map(rowDate));   // paid → locked
    const approvedDates = new Set(existing.filter(it => isApproved(it) && !isProcessed(it) && !isWeeklyRow(it)).map(rowDate));
    // Kept untouched: paid days, and approved days the worker did NOT edit. Everything else on
    // the week is replaced — so an edited approved day drops back to Submitted automatically.
    const keptDates = new Set([...processedDates, ...[...approvedDates].filter(d => !editedDates.has(d))]);
    const weekProcessed = existing.some(it => isProcessed(it) && isWeeklyRow(it));
    const weekAllowKept = weekProcessed || (!data.weekAllowancesEdited && existing.some(it => isApproved(it) && !isProcessed(it) && isWeeklyRow(it)));
    const keepRow = it => isProcessed(it) || (isWeeklyRow(it) ? weekAllowKept : keptDates.has(rowDate(it)));
    // Re-sending a week the supervisor sent back → say so on its rows (shown on their card)
    const resent = rejected && target.weekStart === rejected.weekStart
      ? ' · Re-sent after being sent back' + (rejected.reason ? ` (“${rejected.reason.replace(/[“”]/g, '"').slice(0, 120)}”)` : '') : '';

    const clean = [];
    for (const day of (Array.isArray(data.days) ? data.days : [])) {
      const date = String(day.date || '').slice(0, 10);
      if (!open.has(date) || keptDates.has(date)) continue;
      const site = String(day.site || '').trim();
      if (!site) continue;
      if (!activeSites.has(site)) return bad('Unknown or inactive site: ' + site);
      const lines = (Array.isArray(day.lines) ? day.lines : [])
        .map(l => ({ wo: String(l.wo || '').trim().slice(0, 200), hr: parseFloat(l.hr), comment: String(l.comment || '').trim().slice(0, 500), jobs: Array.isArray(l.jobs) ? l.jobs.map(x => String(x || '').trim()) : [] }))
        .filter(l => l.wo && l.hr > 0 && l.hr <= 24);
      for (const l of lines) {                      // typed references (e.g. Maximo job numbers) are allowed;
        const wo = listedWorkOrder(woBySite, site, l.wo, savedWos);   // a listed work order keeps the list's spelling
        if (wo) l.wo = wo;
      }
      const siteAllow = allowancesBySite[site] || {};
      const perJob = new Set(siteAllow.perJob || []);
      for (const l of lines) l.jobs = [...new Set(l.jobs.filter(a => perJob.has(a)))];   // per-job allowances of the day's site
      const dailyOpts = new Set(siteAllow.daily || []);
      const allowances = (Array.isArray(day.allowances) ? day.allowances : [])
        .map(a => String(a || '').trim())
        .filter(a => dailyOpts.has(a) && allowedOnDate(siteAllow.days, a, date));   // daily allowances for the day's site, on their allowed days
      if (!lines.length && !allowances.length) continue;
      const shiftWorked = String(day.shiftWorked || '').trim().slice(0, 100);
      const workShifts = (roster.byDate[date] || []).filter(x => !allowanceForShift(x.name, allowancesBySite[x.site]));   // On call etc. are allowances, not the shift
      clean.push({ date, site, lines, allowances, shiftWorked, rosteredShift: rosterLabel(workShifts).slice(0, 255) });
    }
    const weekAllowances = (weekAllowKept ? [] : Array.isArray(data.weekAllowances) ? data.weekAllowances : [])
      .map(a => String(a || '').trim())
      .filter(a => weeklySet.has(a));             // weekly allowances = the home site's (kept as-is if paid/approved-unedited)

    // The new rows, grouped so each day is written in order (line order is kept);
    // different days are written side by side.
    const batchId = 'S-' + target.weekStart + '-' + Math.random().toString(36).slice(2, 8).toUpperCase();
    const groups = [];
    for (const day of clean) {
      const shiftCols = {};                           // stamped on every row of the day
      if (day.shiftWorked) shiftCols.ShiftWorked = day.shiftWorked;
      if (day.rosteredShift) shiftCols.RosteredShift = day.rosteredShift;
      const rows = [];
      for (const l of day.lines) {
        const fields = {
          Title: user.name, ContractorId: user.id, EntryDate: day.date + 'T00:00:00Z',
          Site: day.site, WorkOrder: l.wo, Hours: l.hr, Status: 'Submitted', BatchID: batchId,
          Notes: 'Staff app · ' + user.email, ...shiftCols,
        };
        if (l.comment) fields.Comment = l.comment;
        if (l.jobs.length) fields.JobAllowances = l.jobs.join(', ').slice(0, 255);   // e.g. "Call-out"
        rows.push(fields);
      }
      for (const a of day.allowances) {
        rows.push({
          Title: user.name, ContractorId: user.id, EntryDate: day.date + 'T00:00:00Z',
          Site: day.site, RowType: 'Allowance', Allowance: a, Hours: 0, Status: 'Submitted', BatchID: batchId,
          Notes: 'Staff app allowance · ' + user.email, ...shiftCols,
        });
      }
      groups.push(rows);
    }
    if (weekAllowances.length) groups.push(weekAllowances.map(a => ({
      Title: user.name, ContractorId: user.id, EntryDate: target.weekStart + 'T00:00:00Z',
      Site: homeSite, RowType: 'Allowance', Allowance: a, Hours: 0, Status: 'Submitted', BatchID: batchId,
      Notes: 'Staff app weekly allowance · ' + user.email,
    })));

    if (resent) for (const g of groups) for (const f of g) f.Notes += resent;

    // REPLACE the week: write the new rows first; if anything fails, remove what was
    // written and leave the old week untouched. Only after a full write are the old rows removed.
    const saveStarted = new Date().toISOString();     // rows created after this aren't old copies (see duplicate guard)
    const savedHours = clean.reduce((s, d) => s + d.lines.reduce((t, l) => t + l.hr, 0), 0);
    const cols = {};                                  // optional columns found missing + comment counts (shared by the save)
    const createdIds = [];
    try {
      await pool(groups, 4, async rows => { for (const f of rows) createdIds.push(await createItemResilient(token, f, cols)); });
    } catch (e) {
      await pool(createdIds.slice(), 4, id => deleteItem(token, id).catch(() => {}));
      throw e;
    }
    await pool(existing.filter(it => !keepRow(it)), 4, it => deleteItem(token, it.id));
    const created = createdIds.length;

    // DUPLICATE GUARD (16 Dec 2026). A save REPLACES the week, but only the rows the read
    // above found. When that read came back short (the paging fault fixed in 1.7.1), the
    // old rows were never removed and every re-save stacked another full copy of the week
    // (Dave 3×, Vinit 2×, Kaleb's "Lost time sheet" lines). So re-read the week now and
    // remove any older row the first read missed, by the same keep rules. Rows created
    // after this save started (e.g. the BNE job app writing a job meanwhile) are left alone.
    let duplicatesRemoved = 0, confirmed = true;
    try {
      const mine = new Set(createdIds.map(String));
      const after = await getUserEntries(token, user.id, target.weekStart, target.weekEnd);
      const missed = after.filter(it => !mine.has(String(it.id)) && !keepRow(it)
        && String(it.createdDateTime || '') < saveStarted);
      if (missed.length) {
        console.warn(`submitweek: ${user.email} ${target.weekStart} — removing ${missed.length} row(s) the first read missed`);
        await pool(missed, 4, it => deleteItem(token, it.id));
        duplicatesRemoved = missed.length;
      }
      const seen = new Set(after.map(it => String(it.id)));
      confirmed = createdIds.every(id => seen.has(String(id)));   // false = saved, but not readable back yet
    } catch (e) {
      console.error('submitweek duplicate check', e);
      confirmed = false;
    }
    return { statusCode: 200, headers, body: JSON.stringify({ ok: true, created, savedHours, duplicatesRemoved, confirmed, commentsShortened: cols.shortened || 0, commentsDropped: cols.dropped || 0, jobsDropped: cols.jobsDropped || 0, weekStart: target.weekStart, weekEnd: target.weekEnd }) };
  } catch (err) {
    console.error(err);
    return { statusCode: 502, headers, body: JSON.stringify({ ok: false, error: 'server' }) };
  }
};
