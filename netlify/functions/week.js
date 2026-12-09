// Returns the signed-in staff member's current open pay PERIOD + what they've entered.
// The period is driven by their HOME site's close day (Workers list, by email): one week
// for Weekly staff, two paired weeks for Fortnightly staff (PayCycle column + the shared
// FortnightAnchor). Fill/submit/approve stay WEEKLY — a fortnightly worker just SEES both
// weeks together; each week is still saved and approved on its own.
// Also returns each day's rostered shift (Teams Shifts, as captured at the start of the
// week — see roster-snapshot.js) and what was saved: the shift they say they worked.
// A day/week locks only once payroll has PROCESSED it (the Notes marker); an approved but
// not-yet-processed entry stays editable (editing it re-submits it — see submitweek.js).
const { getAppToken, validateStaffToken, getSitesMap, getWorkerInfo, getFortnightAnchor, getAllowancesBySite, periodContext, getUserEntries, getUserRows, getWorkOrdersBySite, getRejectedWeek, shiftKey } = require('./staff');
const { getRoster, allowanceForShift } = require('./roster-snapshot');
const { holidaysBySite } = require('./holidays');
const L = require('./leave-core');

// Approved leave on the days of this week → { date: { type, hours } } ({} if leave is switched off).
async function weekLeave(token, user, from, to) {
  const email = String(user.email || '').trim().toLowerCase();
  if (!L.leaveOnFor(await L.leaveSwitch(token), email)) return {};
  const { requests } = await L.getRequests(token);
  const out = {};
  for (const r of requests) {
    if (!L.FINAL_OK.includes(r.status) || !(r.email === email || r.personId === user.id)) continue;
    for (const d of L.daysOf(r)) if (d >= from && d <= to) out[d] = { type: r.type, hours: Number(r.dayHours[d]) || 0 };
  }
  return out;
}

exports.handler = async (event) => {
  const headers = { 'Content-Type': 'application/json', 'Cache-Control': 'no-store' };
  const user = await validateStaffToken(event.headers && (event.headers.authorization || event.headers.Authorization));
  if (!user) return { statusCode: 401, headers, body: '{"ok":false}' };

  try {
    // Independent SharePoint reads run side by side — one after another they took ~8s.
    const token = await getAppToken();
    const [sitesMap, rows, anchor] = await Promise.all([getSitesMap(token), getUserRows(token, user.id), getFortnightAnchor(token)]);
    const sites = sitesMap.active;
    const [{ homeSite, contractHours, payCycle }, allowancesBySite] = await Promise.all([
      getWorkerInfo(token, user.email, sitesMap),                          // home site + weekly contract hours + pay cycle
      getAllowancesBySite(token, sitesMap),                                // {site:{daily,weekly,perJob}}
    ]);
    const homeInfo = sitesMap.byName[String(homeSite || '').toLowerCase()] || {};
    const closeDayIdx = homeInfo.closeDayIndex || 0;
    const rejected = await getRejectedWeek(token, user.id, closeDayIdx, rows);    // a sent-back week to fix?
    // The period to show: one week (Weekly) or two paired weeks (Fortnightly). If a week was
    // sent back, show the period containing THAT week so it can be fixed; else the open period.
    const period = periodContext(closeDayIdx, payCycle, anchor, rejected || undefined);
    const weekIndexOf = date => { for (let i = period.weeks.length - 1; i >= 0; i--) if (date >= period.weeks[i].weekStart) return i; return 0; };
    const weeklyOptions = ((allowancesBySite[homeSite] || {}).weekly) || []; // staff weekly = home site
    const weeklySet = new Set(weeklyOptions);
    const entries = await getUserEntries(token, user.id, period.weekStart, period.weekEnd, rows);
    const [workOrdersBySite, roster, holidays, leave] = await Promise.all([
      getWorkOrdersBySite(token, sitesMap),                                // the only work orders allowed, per site
      getRoster(token, user.id, sitesMap, period.days),                    // fixed at the start of each week
      holidaysBySite(token, sitesMap, period.weekStart, period.weekEnd).catch(() => ({})),   // {site:{date:name}}
      weekLeave(token, user, period.weekStart, period.weekEnd).catch(e => { console.warn('week leave', e.message); return {}; }),
    ]);

    // payroll's Notes marker: a line locks only once it's been PROCESSED (paid), not merely approved.
    const isProcessed = f => /Processed for payroll by /i.test(String(f.Notes || ''));

    // Split the roster: work shifts vs shifts that stand for a weekly allowance (On call).
    // The allowance ones tick that allowance instead of being the shift worked.
    const workRoster = {}, allowRoster = {};
    const rosterWeekAllowancesByWeek = period.weeks.map(() => []);
    for (const [date, list] of Object.entries(roster.byDate)) {
      for (const x of list) {
        const a = allowanceForShift(x.name, allowancesBySite[x.site]);
        if (!a) { (workRoster[date] = workRoster[date] || []).push(x); continue; }
        if (!(allowRoster[date] = allowRoster[date] || []).includes(a)) allowRoster[date].push(a);
        if (weeklySet.has(a)) { const wi = weekIndexOf(date); if (!rosterWeekAllowancesByWeek[wi].includes(a)) rosterWeekAllowancesByWeek[wi].push(a); }
      }
    }
    const rosterShiftNames = {};
    for (const [site, names] of Object.entries(roster.shiftNames || {})) rosterShiftNames[site] = names.filter(n => !allowanceForShift(n, allowancesBySite[site]));

    // group existing rows → per-day site/hours/daily-allowances + per-week weekly allowances
    const byDate = {};
    const weekAllowances = period.weeks.map(() => []);     // weekly allowances, per week (submit stays weekly)
    const weekLocked = period.weeks.map(() => false);      // the week's weekly allowances were PROCESSED (locked)
    const weekApproved = period.weeks.map(() => false);    // approved but not yet processed (still editable)
    const weekSaved = period.weeks.map(() => false);
    const day = d => (byDate[d] = byDate[d] || { site: '', lines: [], allowances: [], shiftWorked: '', rosteredAtSave: '' });
    for (const it of entries) {
      const f = it.fields || {};
      const date = String(f.EntryDate || '').slice(0, 10);
      const dd = day(date);
      const st = String(f.Status || '');
      const proc = isProcessed(f);
      const weeklyRow = String(f.RowType || 'Hours') === 'Allowance' && weeklySet.has(String(f.Allowance || f.WorkOrder || '').trim());
      const wi = weekIndexOf(date);
      weekSaved[wi] = true;
      if (proc) { if (weeklyRow) weekLocked[wi] = true; else dd.locked = true; }           // processed = locked (paid)
      else if (st === 'Approved') { if (weeklyRow) weekApproved[wi] = true; else dd.approved = true; }   // approved, still editable
      if (st === 'Rejected' && !weeklyRow) { dd.sentBack = true; if (!dd.sentBackWhy && f.RejectionReason) dd.sentBackWhy = String(f.RejectionReason).trim(); }
      if (f.Site && !dd.site) dd.site = f.Site;
      if (f.ShiftWorked && !dd.shiftWorked) dd.shiftWorked = String(f.ShiftWorked);
      if (f.RosteredShift && !dd.rosteredAtSave) dd.rosteredAtSave = String(f.RosteredShift);
      if (String(f.RowType || 'Hours') === 'Allowance') {
        const a = String(f.Allowance || f.WorkOrder || '').trim();
        if (!a) continue;
        if (weeklySet.has(a)) { if (!weekAllowances[wi].includes(a)) weekAllowances[wi].push(a); }
        else dd.allowances.push(a);
      } else {
        // Per-job allowances (JobAllowances). Rows saved before v27 have Callout = Yes instead;
        // those were all taken during working hours, so they read as "Call-Out - Working Hours".
        let jobs = String(f.JobAllowances || '').split(/[;,]/).map(x => x.trim()).filter(Boolean);
        if (!jobs.length && (f.Callout === true || /^(yes|true|1)$/i.test(String(f.Callout || '')))) {
          const co = (((allowancesBySite[String(f.Site || '').trim()] || {}).perJob) || []).find(a => shiftKey(a) === 'calloutworkinghours');
          jobs = [co || 'Call-Out - Working Hours'];
        }
        dd.lines.push({ wo: String(f.WorkOrder || ''), hr: Number(f.Hours) || 0, comment: String(f.Comment || ''), jobs });
      }
    }
    // A day locked (processed) can't also be edited — processed wins over approved.
    const days = period.days.map(date => ({
      date, weekStart: period.weeks[weekIndexOf(date)].weekStart,
      site: (byDate[date] && byDate[date].site) || '',
      lines: (byDate[date] && byDate[date].lines) || [],
      allowances: (byDate[date] && byDate[date].allowances) || [],
      saved: !!byDate[date],
      locked: !!(byDate[date] && byDate[date].locked),             // processed/paid — shown, not editable
      approved: !!(byDate[date] && byDate[date].approved && !byDate[date].locked),  // approved, editable (re-submits if changed)
      sentBack: !!(byDate[date] && byDate[date].sentBack),
      sentBackWhy: (byDate[date] && byDate[date].sentBackWhy) || '',
      shiftWorked: (byDate[date] && byDate[date].shiftWorked) || '',
      rosteredAtSave: (byDate[date] && byDate[date].rosteredAtSave) || '',
      rostered: workRoster[date] || [],
      rosterAllowances: allowRoster[date] || [],
    }));

    // Per-week metadata (the UI renders one section per week; Fortnightly = two).
    const weeks = period.weeks.map((w, i) => ({
      weekStart: w.weekStart, weekEnd: w.weekEnd, closeDayName: w.closeDayName,
      weekAllowances: weekAllowances[i], weekLocked: weekLocked[i], weekApproved: weekApproved[i],
      rosterWeekAllowances: rosterWeekAllowancesByWeek[i].filter(a => weeklySet.has(a)),
      saved: weekSaved[i],
    }));

    return { statusCode: 200, headers, body: JSON.stringify({ ok: true, name: user.name, homeSite, contractHours, payCycle, holidays, leave, closeDayName: period.closeDayName, weekStart: period.weekStart, weekEnd: period.weekEnd, weeks, sites, allowancesBySite, weeklyOptions, workOrders: workOrdersBySite[homeSite] || [], workOrdersBySite, days, rosterSites: Object.values(sitesMap.byName).filter(x => x.shiftsTeamId).map(x => x.name), rosterErrors: roster.errors, rosterErrorDetail: roster.details || {}, rosterShiftNames, weekSaved: entries.length > 0, rejected: !!rejected, rejectionReason: rejected ? rejected.reason : '' }) };
  } catch (err) {
    console.error(err);
    return { statusCode: 502, headers, body: '{"ok":false,"error":"server"}' };
  }
};
