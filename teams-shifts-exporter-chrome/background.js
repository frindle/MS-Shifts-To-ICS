// background.js — service worker

const ALARM_NAME = 'daily-shifts-export';

// ─── Capture Teams auth headers via webRequest ────────────────────────────────

let capturedShiftsHeaders = null;
let capturedApiBase = null;
let capturedTenantId = null;

chrome.webRequest.onBeforeSendHeaders.addListener(
  (details) => {
    if (!details.requestHeaders) return;
    const hasAuth = details.requestHeaders.some((h) => h.name.toLowerCase() === 'authorization');
    if (hasAuth && details.url.includes('/api/')) {
      capturedShiftsHeaders = [...details.requestHeaders];
      try {
        const url = new URL(details.url);
        const region = url.pathname.split('/').filter(Boolean)[0];
        if (region) capturedApiBase = `${url.origin}/${region}/api`;
        const tenantMatch = url.pathname.match(/\/tenants\/([^/]+)/);
        if (tenantMatch) capturedTenantId = tenantMatch[1];
      } catch (e) {
        console.error('[ShiftsExport] webRequest parse error:', e);
      }
    }
  },
  { urls: ['https://flw.teams.cloud.microsoft/*'] },
  ['requestHeaders', 'extraHeaders']
);
const TEAMS_SHIFTS_URL = 'https://teams.cloud.microsoft/';
const OUTLOOK_CALENDAR_URL = 'https://outlook.office.com/calendar/view/month';

// ─── Alarm Setup ─────────────────────────────────────────────────────────────

chrome.runtime.onInstalled.addListener(() => {
  clearProgress();
  scheduleDailyAlarm();
});

chrome.runtime.onStartup.addListener(() => {
  clearProgress();
  scheduleDailyAlarm();
});

function scheduleDailyAlarm() {
  chrome.alarms.get(ALARM_NAME, (existing) => {
    if (!existing) {
      chrome.alarms.create(ALARM_NAME, {
        periodInMinutes: 24 * 60, // every 24 hours
        when: Date.now() + 60 * 1000, // first run in 1 minute (to allow Teams to load)
      });
    }
  });
}

// ─── Alarm Handler ───────────────────────────────────────────────────────────

const CATCHUP_ALARM = 'daily-shifts-export-catchup';

chrome.alarms.onAlarm.addListener(async (alarm) => {
  if (alarm.name !== ALARM_NAME && alarm.name !== CATCHUP_ALARM) return;
  // A run missed while Chrome was closed or the Mac asleep fires at launch or wake, before the
  // network and Teams are up: run it 90 seconds later instead.
  if (Date.now() - alarm.scheduledTime > 5 * 60 * 1000) {
    chrome.alarms.create(CATCHUP_ALARM, { when: Date.now() + 90 * 1000 });
    return;
  }
  await oneAtATime(() => runExport({ auto: true }));
});

// Two overlapping exports write the same shifts at once and the server refuses one (HTTP 409).
// The stored syncRunning flag can't prevent that: Cancel clears it while the old run is still going.
// In memory on purpose: a restarted worker has no export running.
let exportBusy = false;
async function oneAtATime(run) {
  if (exportBusy) return { success: false, error: 'A sync is still running or stopping. Try again in a minute.' };
  exportBusy = true;
  try { return await run(); } finally { exportBusy = false; }
}

// ─── Progress Helpers ─────────────────────────────────────────────────────────

function setProgress(step, percent) {
  chrome.storage.local.set({ syncRunning: true, syncStep: step, syncPercent: percent }).catch(() => {});
}

function clearProgress() {
  chrome.storage.local.set({ syncRunning: false, syncStep: '', syncPercent: 0, syncCancelled: false }).catch(() => {});
}

async function checkCancelled() {
  const { syncCancelled } = await chrome.storage.local.get('syncCancelled');
  if (syncCancelled) throw new Error('Sync cancelled');
}

// Watchdog: if syncPercent doesn't change for idleMs, cancel the sync automatically
function startWatchdog(idleMs = 90000) {
  let lastPercent = -1;
  let lastChange = Date.now();
  const interval = setInterval(async () => {
    try {
      const data = await chrome.storage.local.get(['syncRunning', 'syncPercent']);
      if (!data.syncRunning) { clearInterval(interval); return; }
      if (data.syncPercent !== lastPercent) {
        lastPercent = data.syncPercent;
        lastChange = Date.now();
      } else if (Date.now() - lastChange >= idleMs) {
        clearInterval(interval);
        await chrome.storage.local.set({ syncCancelled: true });
      }
    } catch {}
  }, 5000);
  return () => clearInterval(interval);
}

// ─── Export Logic ─────────────────────────────────────────────────────────────

// ─── Shifts via captured headers ─────────────────────────────────────────────

function getTargetEndDate() {
  const now = new Date();
  const twoWeeksFromNow = new Date(now.getTime() + 14 * 24 * 60 * 60 * 1000);
  const year = now.getFullYear();
  const cands = [
    new Date(year, 1, 28), new Date(year, 7, 31),
    new Date(year+1, 1, 28), new Date(year+1, 7, 31),
    new Date(year+2, 1, 28),
  ];
  cands.forEach((d, i) => {
    if (d.getMonth() === 1) {
      const ly = d.getFullYear();
      if ((ly % 4 === 0 && ly % 100 !== 0) || ly % 400 === 0) cands[i] = new Date(ly, 1, 29);
    }
  });
  const future = cands.filter((d) => d > now).sort((a, b) => a - b);
  return (future.length > 1 && future[0] <= twoWeeksFromNow) ? future[1] : future[0];
}

async function ensureShiftsFrameLoaded() {
  let tabs = await chrome.tabs.query({ url: 'https://teams.cloud.microsoft/*' });
  if (!tabs.length) {
    setProgress('Opening Teams...', 3);
    const tab = await chrome.tabs.create({ url: 'https://teams.cloud.microsoft/', active: true });
    const deadline = Date.now() + 30000;
    while (Date.now() < deadline) {
      await sleep(1000);
      try {
        const t = await chrome.tabs.get(tab.id);
        if (t.status === 'complete') break;
      } catch { break; }
    }
    await sleep(2000);
    tabs = [tab];
  }
  for (const tab of tabs) {
    for (let nav = 0; nav < 2; nav++) {
      const loadDeadline = Date.now() + 15000;
      while (Date.now() < loadDeadline) {
        await sleep(500);
        try {
          const t = await chrome.tabs.get(tab.id);
          if (t.status === 'complete') break;
        } catch { break; }
      }
      await sleep(1500);

      try {
        await chrome.tabs.sendMessage(tab.id, { action: 'NAVIGATE_TO_SHIFTS' });
      } catch {}

      // If clicking "Continue" on the Teams permission dialog caused a page reload,
      // wait for the reload to finish then navigate to Shifts on the reloaded page.
      await sleep(500);
      const tabAfterNav = await chrome.tabs.get(tab.id).catch(() => null);
      if (tabAfterNav?.status === 'loading') {
        const reloadDeadline = Date.now() + 20000;
        while (Date.now() < reloadDeadline) {
          await sleep(500);
          const t2 = await chrome.tabs.get(tab.id).catch(() => null);
          if (!t2 || t2.status === 'complete') break;
        }
        await sleep(2000);
        try {
          await chrome.tabs.sendMessage(tab.id, { action: 'NAVIGATE_TO_SHIFTS' });
        } catch {}
        await sleep(2000);
      }

      const frameDeadline = Date.now() + 20000;
      while (Date.now() < frameDeadline) {
        await sleep(500);
        const results = await chrome.scripting.executeScript({ target: { tabId: tab.id, allFrames: true }, func: () => window.location.href }).catch(() => []);
        if (results.some((r) => r.result && r.result.includes('flw.teams.cloud.microsoft'))) return true;
      }

      if (nav === 0) setProgress('Waiting for Teams to finish loading...', 6);
    }
  }
  return false;
}

// How far back Clear & Re-import reads from Teams.
const HISTORY_DAYS = 5 * 365;

async function fetchShifts(historyDays = 0) {
  for (let attempt = 0; attempt < 2; attempt++) {
    if (!capturedShiftsHeaders) {
      await ensureShiftsFrameLoaded();
      const deadline = Date.now() + 10000;
      while (Date.now() < deadline) {
        if (capturedShiftsHeaders) break;
        await sleep(500);
      }
      // Teams was already loaded and didn't emit new requests — force reload to get fresh headers
      if (!capturedShiftsHeaders) {
        setProgress('Reloading Teams to refresh auth...', 4);
        const tabs = await chrome.tabs.query({ url: 'https://teams.cloud.microsoft/*' });
        for (const tab of tabs) chrome.tabs.reload(tab.id);
        const reloadDeadline = Date.now() + 20000;
        while (Date.now() < reloadDeadline) {
          if (capturedShiftsHeaders) break;
          await sleep(500);
        }
      }
    }

    if (!capturedShiftsHeaders || !capturedApiBase) {
      if (attempt === 0) { capturedShiftsHeaders = null; continue; }
      throw new Error('Could not capture Teams auth — open Teams and navigate to Shifts first.');
    }

    const headers = {};
    for (const h of capturedShiftsHeaders) headers[h.name] = h.value;

    const teamsResp = await fetch(`${capturedApiBase}/users/me/teams`, { headers });
    const teamsText = await teamsResp.text();
    if (!teamsResp.ok || teamsText.trimStart().startsWith('<')) {
      capturedShiftsHeaders = null;
      if (attempt === 0) continue;
      throw new Error(`Teams API ${teamsResp.status}: ${teamsText.slice(0, 200)}`);
    }
    const teamsData = JSON.parse(teamsText);
    const teamList = teamsData.teams || teamsData.value || (Array.isArray(teamsData) ? teamsData : []);
    const teamIds = teamList.map((t) => t.team?.id || t.id || t.teamId).filter(Boolean);
    // Extract tenantId from team objects if not already captured from a URL
    if (!capturedTenantId) {
      for (const t of teamList) {
        const tid = t.tenantId || t.team?.tenantId || t.tid;
        if (tid) { capturedTenantId = tid; break; }
      }
    }
    if (!teamIds.length) {
      console.warn('[ShiftsExport] No teams found. Keys:', Object.keys(teamsData||{}), 'Sample:', JSON.stringify(teamsData).slice(0,400));
      throw new Error('No teams found in Shifts. Make sure you have a schedule set up in Teams Shifts.');
    }
    // A week back, so a shift added after one export and over before the next (last-minute OT) is still exported.
    const todayStart = new Date();
    todayStart.setHours(0, 0, 0, 0);
    const startTime = new Date(todayStart);
    startTime.setDate(startTime.getDate() - 7);
    const endTime = getTargetEndDate();
    const rangeUrl = (from, to) => `${capturedApiBase}/users/me/dataindaterange?${new URLSearchParams({
      teamIds: teamIds.join(','),
      startTime: from.toISOString(),
      endTime: to.toISOString(),
      includeShifts: 'true',
      includeNotes: 'true',
      includeOpenShifts: 'true',
      includeDraft: 'true',
    })}`;
    // Older shifts in 60-day pieces (about the size of the normal range), newest first.
    const older = [];
    for (let to = startTime, d = 7; d < historyDays; d += 60) {
      const from = new Date(to);
      from.setDate(from.getDate() - 60);
      older.push(rangeUrl(from, to));
      to = from;
    }
    let inOlder = false;

    const parseShiftItem = (item) => {
      const start = new Date(item.startTime || item.startDateTime || item.StartDateTime || item.start);
      const end = new Date(item.endTime || item.endDateTime || item.EndDateTime || item.end);
      if (isNaN(start) || isNaN(end)) return null;
      const notes = item.notes || item.Notes || '';
      const rawType = item.shiftType || item.theme || 'Shift';
      const summary = item.title || item.displayName || (rawType === 'Absence' ? 'Time Off' : rawType);
      const isAllDay = rawType === 'Absence';
      return { startMs: start.getTime(), endMs: end.getTime(), summary, notes, isAllDay };
    };

    const events = [];
    const rawOpenShifts = []; // collected during pagination; marked isAvailabilitySignup after sign-up fetch
    let nextUrl = rangeUrl(startTime, endTime);
    let pageCount = 0;

    while (nextUrl && pageCount < (historyDays ? 400 : 20)) {
      const resp = await fetch(nextUrl, { headers });
      const text = await resp.text();
      if (!resp.ok || text.trimStart().startsWith('<')) {
        // Teams may not serve shifts this old: keep what was read. Past calendar events are never deleted.
        if (inOlder) { console.warn('[ShiftsExport] Older shifts refused:', resp.status); break; }
        capturedShiftsHeaders = null;
        if (attempt === 0) { nextUrl = null; break; }
        throw new Error(`Shifts API ${resp.status}: ${text.slice(0, 200)}`);
      }
      const data = JSON.parse(text);

      for (const shift of (data.shifts || data.Shifts || [])) {
        const parsed = parseShiftItem(shift);
        if (parsed) events.push({ ...parsed, isOpenShift: false });
      }
      for (const shift of (data.openShifts || data.OpenShifts || [])) {
        const parsed = parseShiftItem(shift);
        if (parsed && parsed.endMs > todayStart.getTime()) rawOpenShifts.push({ parsed, id: shift.id, raw: shift });
        // Extract tenantId from open shift objects — most reliable source
        if (!capturedTenantId && shift.tenantId) capturedTenantId = shift.tenantId;
      }
      for (const tdo of (data.timesOff || data.TimesOff || data.timeOffRequests || [])) {
        const startStr = tdo.startTime || tdo.startDateTime || tdo.StartDateTime;
        if (!startStr) continue;
        const start = new Date(startStr);
        const endStr = tdo.endTime || tdo.endDateTime || tdo.EndDateTime;
        const end = endStr ? new Date(endStr) : new Date(start.getTime() + 86400000);
        const summary = tdo.title || tdo.reason?.displayName || tdo.displayName || 'Time Off';
        events.push({ summary, notes: tdo.notes || '', startMs: start.getTime(), endMs: end.getTime(), isOpenShift: false, isAllDay: true });
      }

      nextUrl = data.nextLink || data['@odata.nextLink'] || null;
      if (!nextUrl && older.length) {
        nextUrl = older.shift(); inOlder = true;
        setProgress('Fetching older shifts...', 69 - Math.min(older.length, 58)); // moves, so the watchdog doesn't cancel a long read
      }
      pageCount++;
    }

    // Fetch shift requests — shiftrequests returns pending open-shift sign-up requests (requestType: "Open")
    const signedUpOpenShiftIds = new Set();
    const tenantId = capturedTenantId || getTenantIdFromHeaders(capturedShiftsHeaders);
    if (tenantId) {
      for (const tid of teamIds) {
        let skipToken = null;
        let page = 0;
        do {
          try {
            let reqUrl = `${capturedApiBase}/tenants/${tenantId}/teams/${tid}/shiftrequests?count=25`;
            if (skipToken) reqUrl += `&skipToken=${encodeURIComponent(skipToken)}`;
            const reqResp = await fetch(reqUrl, { headers });
            if (!reqResp.ok) { skipToken = null; break; }
            const reqData = await reqResp.json();
            const requests = reqData.requests || reqData.shiftRequests || reqData.value || [];
            for (const req of requests) {
              const openShiftId = req.openShiftId || req.associatedOpenShiftId || req.shiftId;
              if (openShiftId && /^OPNSHFT_/.test(openShiftId)) signedUpOpenShiftIds.add(openShiftId);
            }
            skipToken = reqData.skipToken || null;
            page++;
          } catch (e) {
            console.warn('[ShiftsExport] shiftrequests error for team', tid, ':', e.message);
            skipToken = null;
          }
        } while (skipToken && page < 20);
      }
    }

    // Add open shifts to events now that signedUpOpenShiftIds is populated
    for (const { parsed, id } of rawOpenShifts) {
      if (signedUpOpenShiftIds.has(id)) {
        // Availability sign-up: all-day event on the shift date with formatted time as title
        const d = new Date(parsed.startMs);
        const de = new Date(parsed.endMs);
        const pad = (n) => String(n).padStart(2, '0');
        const timeStr = `${pad(d.getHours())}${pad(d.getMinutes())}`;
        const dayStart = new Date(d); dayStart.setHours(0, 0, 0, 0);
        events.push({ ...parsed, summary: `Avl ${timeStr}`, startMs: dayStart.getTime(), endMs: dayStart.getTime() + 86400000, isOpenShift: true, isAvailabilitySignup: true, isAllDay: true });
      } else {
        events.push({ ...parsed, isOpenShift: true, isAvailabilitySignup: false });
      }
    }

    // Nothing from today on is an empty read, even with past-week shifts in it: retry with fresh auth.
    if (attempt === 0 && !events.some((e) => e.endMs > todayStart.getTime())) { capturedShiftsHeaders = null; continue; }
    return events;
  }
}

async function runExport({ auto = false, force = false, skipICloud = false, skipNextcloud = false, historyDays = 0 } = {}) {
  const { syncRunning } = await chrome.storage.local.get('syncRunning');
  if (syncRunning) return { success: false, error: 'Sync already in progress' };

  // A Cancel pressed while nothing was running leaves this set; clear it so the
  // new sync doesn't stop at its first check with "Sync cancelled".
  await chrome.storage.local.set({ syncCancelled: false });
  const stopWatchdog = startWatchdog(120000);
  try {
    chrome.storage.local.set({ lastError: null });
    setProgress('Fetching shifts...', 10);
    await checkCancelled();

    let events = await fetchShifts(historyDays);
    await checkCancelled();
    setProgress('Processing shifts...', 70);

    // Filter open shifts based on user settings
    const { includeOpenShifts, includeSignedUpSlots } = await chrome.storage.local.get(['includeOpenShifts', 'includeSignedUpSlots']);
    const dayStart = new Date().setHours(0, 0, 0, 0); // open-shift rules ignore the past week, as before the look-back
    const scheduled = events.filter((e) => !e.isOpenShift && e.endMs > dayStart);
    events = events.filter((e) => {
      if (!e.isOpenShift) return true;
      if (e.isAvailabilitySignup) return includeSignedUpSlots === true;
      if (includeOpenShifts !== true) return false;
      if (/^\d{4}\b/.test(e.summary)) return false;
      return isEligibleOpenShift(e, scheduled);
    });

    // A scrape with no future shifts while history still has some is treated as a
    // bad read, not a cleared schedule: syncing it would delete every future event.
    const nowMs = Date.now();
    const { storedEvents: prevEvents } = await chrome.storage.local.get('storedEvents');
    if (!force && !events.some((e) => e.startMs > nowMs) && Array.isArray(prevEvents) && prevEvents.some((e) => e && e.startMs > nowMs)) {
      const msg = 'Teams returned no upcoming shifts; calendars left unchanged. Run a manual sync to accept an empty schedule.';
      chrome.storage.local.set({ lastError: msg, lastErrorTime: Date.now() + 1, lastErrorScope: 'export' });
      if (auto) chrome.notifications.create('sync-failed', { type: 'basic', iconUrl: 'icon128.png', title: 'Teams Shifts — Sync Skipped', message: msg });
      clearProgress();
      return { success: false, error: msg };
    }

    // Merge freshly scraped events with stored history, then rebuild ICS
    // History is stored without a place; the current setting is applied on top.
    const mergedEvents = await withWorkPlace(await mergeWithHistory(events));
    const mergedICS = generateICS(mergedEvents);

    // The export itself is done here. Record it now so a slow or failing calendar
    // destination below can never leave the "last export" line stale.
    await chrome.storage.local.set({ lastExport: Date.now(), lastCount: mergedEvents.length, lastICS: mergedICS, lastEvents: mergedEvents, lastExportSuccess: Date.now() });

    let outlookResult = null;
    let icloudResult = null;
    let nextcloudResult = null;
    let importToOutlook = false;
    // The export succeeded above, so a throw from a destination is stored as a
    // destination problem and not as a failed export.
    try {
      // Import to Outlook Web if the setting is enabled
      ({ importToOutlook } = await chrome.storage.local.get('importToOutlook'));
      if (importToOutlook) {
        outlookResult = await importToOutlookWeb(mergedICS, auto);
      }

      // Sync to iCloud Calendar via CalDAV if enabled (skipped when CLEAR_AND_REIMPORT handles it)
      const { importToiCloud } = await chrome.storage.local.get('importToiCloud');
      if (importToiCloud && !skipICloud) {
        icloudResult = await syncToiCloud(mergedEvents);
      }

      // Sync to Nextcloud via CalDAV if enabled (same skip rule as iCloud)
      const { importToNextcloud } = await chrome.storage.local.get('importToNextcloud');
      if (importToNextcloud && !skipNextcloud) {
        nextcloudResult = await syncToNextcloud(mergedEvents);
      }
    } catch (destErr) {
      console.error('[ShiftsExport] Destination error:', destErr);
      const destMsg = destErr?.message || (typeof destErr === 'string' ? destErr : '') || destErr?.name || 'Unknown error';
      clearProgress();
      chrome.storage.local.set({ lastError: destMsg, lastErrorTime: Date.now() + 1, lastErrorScope: 'destination' });
      if (auto) {
        chrome.notifications.create('calendar-sync-failed', {
          type: 'basic',
          iconUrl: 'icon128.png',
          title: 'Teams Shifts — Calendar Sync Failed',
          message: destMsg,
        });
      }
      return { success: true, count: mergedEvents.length, outlookResult, icloudResult, nextcloudResult };
    }

    clearProgress();
    // A calendar target that failed makes this sync a failure in the popup, and a
    // notification on automatic runs, instead of being dropped.
    const targetError = [
      importToOutlook && !outlookResult?.success ? `Outlook: ${outlookResult?.error || 'no response'}` : null,
      icloudResult && !icloudResult.success ? `iCloud: ${icloudResult.error}` : null,
      nextcloudResult && !nextcloudResult.success ? `Nextcloud: ${nextcloudResult.error}` : null,
    ].filter(Boolean).join(' · ');
    if (targetError) {
      chrome.storage.local.set({ lastError: targetError, lastErrorTime: Date.now() + 1, lastErrorScope: 'destination' });
      if (auto) {
        chrome.notifications.create('calendar-sync-failed', {
          type: 'basic',
          iconUrl: 'icon128.png',
          title: 'Teams Shifts — Calendar Sync Failed',
          message: targetError,
        });
      }
    } else {
      chrome.storage.local.set({ lastError: null });
    }
    return { success: true, count: mergedEvents.length, outlookResult, icloudResult, nextcloudResult };
  } catch (err) {
    console.error('[ShiftsExport] Export error:', err);
    const errMsg = err?.message || (typeof err === 'string' ? err : '') || err?.name || 'Unknown error';
    chrome.storage.local.set({ lastError: errMsg, lastErrorTime: Date.now() + 1, lastErrorScope: 'export' });
    if (auto) {
      chrome.notifications.create('sync-failed', {
        type: 'basic',
        iconUrl: 'icon128.png',
        title: 'Teams Shifts — Sync Failed',
        message: errMsg,
      });
    }
    clearProgress();
    return { success: false, error: errMsg };
  } finally {
    stopWatchdog();
  }
}

async function getOrOpenTeamsShiftsTab(autoMode) {
  const tabs = await chrome.tabs.query({ url: 'https://teams.cloud.microsoft/*' });
  if (tabs.length > 0) {
    const shiftsTab = tabs.find((t) => t.url && (t.url.includes('scheduling') || t.url.includes('shifts')));
    const tab = shiftsTab || tabs[0];
    if (!tab.url.includes('scheduling') && !tab.url.includes('shifts')) {
      await chrome.tabs.update(tab.id, { url: TEAMS_SHIFTS_URL });
      await sleep(3000);
    }
    return { tab, opened: false };
  }
  if (autoMode) return null;
  const tab = await chrome.tabs.create({ url: TEAMS_SHIFTS_URL, active: false });
  await sleep(4000);
  return { tab, opened: true };
}

// ─── Outlook Web Import ───────────────────────────────────────────────────────

async function importToOutlookWeb(icsContent, autoMode) {
  try {
    let outlookTab = await getOrOpenOutlookTab(autoMode);
    if (!outlookTab) {
      return { success: false, error: 'Outlook Web not open' };
    }

    // Give the page a moment to be ready
    await sleep(2000);

    // Inject Outlook content script in case the tab was open before the extension loaded
    await chrome.scripting.executeScript({ target: { tabId: outlookTab.id }, files: ['outlook_content.js'] });
    await sleep(300);

    const response = await chrome.tabs.sendMessage(outlookTab.id, {
      action: 'IMPORT_ICS_TO_OUTLOOK',
      icsContent,
    });

    return response;
  } catch (err) {
    console.error('[ShiftsExport] Outlook import error:', err);
    return { success: false, error: err.message };
  }
}

async function getOrOpenOutlookTab(autoMode) {
  const patterns = [
    'https://outlook.office.com/*',
    'https://outlook.office365.com/*',
  ];

  for (const pattern of patterns) {
    const tabs = await chrome.tabs.query({ url: pattern });
    if (tabs.length > 0) return tabs[0];
  }

  // In auto mode, don't open a new Outlook tab unexpectedly
  if (autoMode) return null;

  // Open Outlook in a background tab so it doesn't interrupt the user
  const tab = await chrome.tabs.create({ url: OUTLOOK_CALENDAR_URL, active: false });
  await sleep(5000); // wait for Outlook Web to load
  return tab;
}

// ─── History Merging ──────────────────────────────────────────────────────────

function deduplicateEvents(events) {
  const seen = new Set();
  return events.filter((e) => {
    const key = `${e.summary}|${e.startMs}`;
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
}

// Loads past events from storage, merges with freshly scraped events,
// deduplicates, saves back, and returns the full merged list.
async function mergeWithHistory(newEvents) {
  const now = Date.now();
  const { storedEvents = [], excludedStartMs = [] } = await chrome.storage.local.get(['storedEvents', 'excludedStartMs']);
  const excluded = new Set(excludedStartMs);

  // Validate storedEvents is an array with expected shape
  if (!Array.isArray(storedEvents)) {
    console.warn('[ShiftsExport] storedEvents corrupted, resetting');
    await chrome.storage.local.set({ storedEvents: [] });
    return newEvents.filter((e) => !excluded.has(e.startMs));
  }

  const pastStored = storedEvents.filter((e) => {
    if (!e || typeof e !== 'object') return false;
    if (typeof e.startMs !== 'number' || typeof e.endMs !== 'number') return false;
    return e.endMs < now && !excluded.has(e.startMs);
  });
  // A shift that already ended and overlaps a stored one is that shift edited in Teams (new time or title):
  // keep the exported copy, or it shows twice, since past calendar events are never deleted.
  const storedShifts = pastStored.filter((e) => !e.isOpenShift && !e.isAllDay);
  const filtered = newEvents.filter((e) => !excluded.has(e.startMs)
    && !(e.endMs < now && storedShifts.some((s) => s.startMs < e.endMs && e.startMs < s.endMs)));
  const merged = deduplicateEvents([...pastStored, ...filtered]);

  await chrome.storage.local.set({ storedEvents: merged });
  return merged;
}

// ─── Shift location ──────────────────────────────────────────────────────────
// Optional work address and "lat, lon" from settings. Every timed shift gets the
// address as LOCATION and, with coordinates, GEO plus Apple's structured location,
// so calendars and planners know where the shift is. All-day items (time off,
// availability sign-ups) never get one. Nothing is looked up online here.
function parseGeo(text) {
  const m = /^\s*(-?\d{1,2}(?:\.\d+)?)\s*[,; ]\s*(-?\d{1,3}(?:\.\d+)?)\s*$/.exec(text || '');
  if (!m) return null;
  const lat = Number(m[1]);
  const lon = Number(m[2]);
  return Math.abs(lat) <= 90 && Math.abs(lon) <= 180 ? { lat, lon } : null;
}

// Copies of events with the current setting's place on timed shifts. Any place an
// event carried from an earlier sync is dropped first, so a changed or cleared
// setting wins everywhere, including Clear & Re-import.
async function withWorkPlace(events) {
  const { workLocation = '', workGeo = '' } = await chrome.storage.local.get(['workLocation', 'workGeo']);
  const place = String(workLocation || '').trim();
  const geo = parseGeo(workGeo);
  return events.map(({ place: _p, geo: _g, ...e }) => (e.isAllDay || (!place && !geo) ? e : { ...e, place, geo }));
}

function icsText(s) {
  return s.replace(/\\/g, '\\\\').replace(/,/g, '\\,').replace(/;/g, '\;').replace(/\r?\n/g, '\\n');
}

// Quoted parameter values cannot hold a double quote or a line break.
function icsParam(s) {
  return s.replace(/"/g, "'").replace(/\r?\n/g, ', ');
}

// RFC 5545 folds content lines longer than 75 octets; a long address would
// otherwise push the structured-location line past it.
function foldLine(line) {
  const enc = new TextEncoder();
  if (enc.encode(line).length <= 75) return line;
  const parts = [];
  let cur = '';
  let n = 0;
  let limit = 75;
  for (const ch of line) {
    const b = enc.encode(ch).length;
    if (n + b > limit) { parts.push(cur); cur = ''; n = 0; limit = 74; }
    cur += ch;
    n += b;
  }
  parts.push(cur);
  return parts.join('\r\n ');
}

function placeLines(ev) {
  const lines = [];
  if (ev.place) lines.push(`LOCATION:${icsText(ev.place)}`);
  if (ev.geo) {
    const title = icsParam(ev.place || 'Work');
    lines.push(`GEO:${ev.geo.lat};${ev.geo.lon}`);
    lines.push(`X-APPLE-STRUCTURED-LOCATION;VALUE=URI;X-ADDRESS="${title}";X-APPLE-RADIUS=100;X-TITLE="${title}":geo:${ev.geo.lat},${ev.geo.lon}`);
  }
  return lines.map(foldLine);
}

// Generate an ICS string from a flat array of { summary, startMs, endMs }
const shiftUid = (e) => `teams-shift-${e.startMs}-${e.summary.replace(/[^a-zA-Z0-9]/g, '').toLowerCase()}`;

function generateICS(events) {
  const pad = (n) => String(n).padStart(2, '0');

  function toICSDate(ms) {
    // UTC with Z suffix: local floating times exported while the device was
    // in a different timezone (travel, or the Docker container's TZ) shifted
    // every shift by the offset. Calendars render Z-times in the viewer's
    // zone, which is always correct.
    return new Date(ms).toISOString().replace(/[-:]/g, '').slice(0, 15) + 'Z';
  }

  const lines = [
    'BEGIN:VCALENDAR',
    'VERSION:2.0',
    'PRODID:-//Teams Shifts Export//EN',
    'CALSCALE:GREGORIAN',
    'METHOD:PUBLISH',
    'X-WR-CALNAME:Teams Shifts',
  ];

  events.forEach((ev) => {
    const summaryText = ev.isOpenShift ? (ev.isAvailabilitySignup ? ev.summary : `OPEN: ${ev.summary}`) : ev.summary;
    lines.push('BEGIN:VEVENT');
    lines.push(`UID:${shiftUid(ev)}@shifts-export`);
    lines.push(`DTSTAMP:${toICSDate(Date.now())}`);
    if (ev.isAllDay) {
      lines.push(`DTSTART;VALUE=DATE:${toICSDateOnlyStr(ev.startMs)}`);
      lines.push(`DTEND;VALUE=DATE:${toICSDateOnlyStr(ev.endMs)}`);
    } else {
      lines.push(`DTSTART:${toICSDate(ev.startMs)}`);
      lines.push(`DTEND:${toICSDate(ev.endMs)}`);
    }
    lines.push(`SUMMARY:${summaryText.replace(/,/g, '\\,').replace(/\n/g, '\\n')}`);
    if (ev.notes) {
      lines.push(`DESCRIPTION:${ev.notes.replace(/\\/g, '\\\\').replace(/,/g, '\\,').replace(/;/g, '\\;').replace(/\n/g, '\\n')}`);
    }
    lines.push(...placeLines(ev));
    if (ev.isOpenShift) {
      lines.push('CATEGORIES:Open Shift');
    }
    lines.push('END:VEVENT');
  });

  lines.push('END:VCALENDAR');
  return lines.join('\r\n');
}

function buildFilename() {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const d = String(now.getDate()).padStart(2, '0');
  return `teams-shifts-${y}${m}${d}.ics`;
}

async function downloadICS(icsContent, filename) {
  // MV3 service workers can't use data: URLs with downloads.download().
  // Use an offscreen document to create a blob URL instead.
  await chrome.offscreen.createDocument({
    url: 'offscreen.html',
    reasons: ['BLOBS'],
    justification: 'Create object URL for ICS calendar download',
  }).catch(() => {}); // ignore if already exists

  await chrome.runtime.sendMessage({ action: 'OFFSCREEN_DOWNLOAD', content: icsContent, filename });

  await chrome.offscreen.closeDocument().catch(() => {});
}

function sleep(ms) {
  return new Promise((r) => setTimeout(r, ms));
}

function getTenantIdFromHeaders(headers) {
  const authHeader = headers.find((h) => h.name.toLowerCase() === 'authorization');
  if (!authHeader) return null;
  try {
    const parts = authHeader.value.replace('Bearer ', '').split('.');
    if (parts.length < 2) return null;
    const b64 = parts[1].replace(/-/g, '+').replace(/_/g, '/');
    const padded = b64 + '='.repeat((4 - b64.length % 4) % 4);
    const payload = JSON.parse(atob(padded));
    return payload.tid || null;
  } catch { return null; }
}

// Returns true if the open shift has no overlap AND at least 8 hours gap
// from every scheduled shift in the list.
function isEligibleOpenShift(openShift, scheduledShifts) {
  const minGapMs = 8 * 60 * 60 * 1000;
  for (const s of scheduledShifts) {
    if (openShift.startMs < s.endMs && openShift.endMs > s.startMs) return false; // overlap
    const gap = openShift.startMs >= s.endMs
      ? openShift.startMs - s.endMs
      : s.startMs - openShift.endMs;
    if (gap < minGapMs) return false;
  }
  return true;
}

// ─── iCloud CalDAV Sync ───────────────────────────────────────────────────────

// Date-only ICS formatter for all-day events (no time component)
function toICSDateOnlyStr(ms) {
  // ponytail: UTC calendar date. Correct for US home timezones (home-midnight
  // lands on the same UTC date); revisit with an explicit home-TZ setting if
  // shifts ever live east of UTC.
  return new Date(ms).toISOString().slice(0, 10).replace(/-/g, '');
}

// Shared ICS date formatter used by both generateICS and the CalDAV client
function toICSDateStr(ms) {
  // UTC (see toICSDate): absolute instants, immune to device/container TZ.
  return new Date(ms).toISOString().replace(/[-:]/g, '').slice(0, 15) + 'Z';
}

// Build a single-event VCALENDAR block for CalDAV PUT
function buildSingleEventICS(event, uid) {
  const summaryText = event.isOpenShift ? (event.isAvailabilitySignup ? event.summary : `OPEN: ${event.summary}`) : event.summary;
  const lines = [
    'BEGIN:VCALENDAR',
    'VERSION:2.0',
    'PRODID:-//Teams Shifts Export//EN',
    'CALSCALE:GREGORIAN',
    // No METHOD here: CalDAV servers built on Sabre (Nextcloud) refuse a calendar
    // object that has one (HTTP 415). The downloadable .ics keeps METHOD:PUBLISH.
    'BEGIN:VEVENT',
    `UID:${uid}@teams-shifts-export`,
    `DTSTAMP:${toICSDateStr(Date.now())}`,
    ...(event.isAllDay
      ? [`DTSTART;VALUE=DATE:${toICSDateOnlyStr(event.startMs)}`, `DTEND;VALUE=DATE:${toICSDateOnlyStr(event.endMs)}`]
      : [`DTSTART:${toICSDateStr(event.startMs)}`, `DTEND:${toICSDateStr(event.endMs)}`]),
    `SUMMARY:${summaryText.replace(/,/g, '\\,').replace(/\n/g, '\\n')}`,
  ];
  if (event.notes) {
    lines.push(`DESCRIPTION:${event.notes.replace(/\\/g, '\\\\').replace(/,/g, '\\,').replace(/;/g, '\\;').replace(/\n/g, '\\n')}`);
  }
  lines.push(...placeLines(event));
  if (event.isOpenShift) lines.push('CATEGORIES:Open Shift');
  // "No alert" (RFC 9074 ACTION:NONE, the form Apple Calendar writes itself).
  // Without any VALARM, iPhone and Mac Calendar add their Default Alert Time to
  // every event in a CalDAV calendar such as Nextcloud. The trigger is a fixed
  // date in the past, so servers never schedule a reminder for it.
  lines.push('BEGIN:VALARM', `UID:${uid}-no-alert`, 'TRIGGER;VALUE=DATE-TIME:19760401T005545Z', 'ACTION:NONE', 'END:VALARM');
  lines.push('END:VEVENT', 'END:VCALENDAR');
  return lines.join('\r\n');
}

// True when a REPORT block's calendar-data is an event with no VALARM at all:
// one written before v1.71 that Apple devices give a default alert. False when
// it has any VALARM (ours, or an alert the user set) or the server sent no data.
function calendarDataLacksAlarm(block) {
  const m = /<[a-zA-Z]*:?calendar-data[^>]*>([\s\S]*?)<\/[a-zA-Z]*:?calendar-data>/i.exec(block);
  return !!m && /BEGIN:VEVENT/i.test(m[1]) && !/BEGIN:VALARM/i.test(m[1]);
}

// The reason a CalDAV server gives for refusing a request, e.g. Sabre/Nextcloud's
// <s:message>. Returns ": <reason>" or ''. Never waits more than 5s for the body.
async function serverReason(res) {
  try {
    const body = await Promise.race([res.text(), new Promise(r => setTimeout(() => r(''), 5000))]);
    const m = /<(?:\w+:)?message>([\s\S]*?)<\/(?:\w+:)?message>/.exec(body || '');
    if (!m) return '';
    const text = m[1].replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"')
      .replace(/&#39;|&apos;/g, "'").replace(/&#13;/g, '').replace(/&amp;/g, '&').trim();
    // First line only, short, and with paths/URLs hidden: server text can name
    // folders or users.
    const line = text.split(/\r?\n/)[0].trim()
      .replace(/(?:\b[a-z][a-z0-9+.-]*:\/\/|(?<!\w)(?:\/|\\|[a-z]:\\))\S*/gi, '…')
      .slice(0, 120);
    return line ? `: ${line}` : '';
  } catch {
    return '';
  }
}

// Host-permission match pattern for a server URL. Host only: match patterns
// don't take a port, so "https://host:8443/x" becomes "https://host/*".
function hostPermissionPattern(url) {
  try {
    const u = new URL(String(url || '').trim());
    if (u.protocol !== 'https:' && u.protocol !== 'http:') return null;
    return `${u.protocol}//${u.hostname}/*`;
  } catch { return null; }
}

// True/false from chrome.permissions.contains; true when it can't be asked, so
// an unknown is never reported as a missing permission.
async function hasHostPermission(url) {
  const pattern = hostPermissionPattern(url);
  if (!pattern) return true;
  try { return !!(await chrome.permissions.contains({ origins: [pattern] })); }
  catch { return true; }
}

// One plain sentence saying which CalDAV step failed and why. Pure: no URL,
// credential or header ever goes in. step: discover | list | create | put | delete | test.
// status is set when the server answered; otherwise the request itself threw.
function describeCalDAVFailure({ label, step, status = null, host = '', permissionGranted = true,
                                 timedOut = false, redirected = false, detail = '' }) {
  const head = `${label} ${step} failed`;
  if (status === null) {
    if (!permissionGranted) {
      return `${head}: the browser has not given this extension access to ${host || 'the server'}. Open the popup and press "Save & Grant Access" again.`;
    }
    if (timedOut) return `${head}: no answer from the server in time. Check it is reachable from this browser.`;
    return `${head}: network error, no reply from the server. Likely reasons: the TLS certificate is not trusted (self-signed or private CA), the server name does not resolve or is unreachable from this browser (VPN, LAN-only), or a proxy dropped the connection. Try opening the server address in a normal tab.`;
  }
  let hint = '';
  if (status === 401 || status === 403) hint = ' Check the username and app password.';
  else if (status === 404) hint = ' Check the server URL (path, sub-folder).';
  else if (status === 429) hint = ' The server is rate-limiting requests.';
  else if (status >= 500) hint = ' The server reported an internal error.';
  if (redirected) hint += ' The request was redirected; a proxy or sign-in page may be in front of the server.';
  return `${head} (HTTP ${status}).${hint}${detail}`;
}

// Generic CalDAV client. Target-specific bits (label, discovery root, storage key
// for open-shift tracking, fetch options) are passed in by the thin subclasses below.
class CalDAVClient {
  constructor({ label, authHeader, origin, rootUrl, openKey = 'syncedOpenShiftUids',
                fetchOpts = {}, credHint = '', principalHint = '', fallbackPrincipalUrl = null }) {
    this.label = label;
    this.authHeader = authHeader;
    this.origin = origin;
    this.rootUrl = rootUrl;
    this.openKey = openKey;
    this.fetchOpts = fetchOpts;
    this.credHint = credHint;
    this.principalHint = principalHint;
    this.fallbackPrincipalUrl = fallbackPrincipalUrl;
    this.calendarHomeUrl = null;
  }

  // Resolve a (possibly relative) href against this server's origin
  _abs(href) {
    return href.startsWith('http') ? href : `${this.origin}${href}`;
  }

  // fetch wrapper that manually follows redirects to preserve HTTP method
  // `step` only labels error messages (see describeCalDAVFailure).
  async request(url, method, body = null, extraHeaders = {}, step = 'request', timeoutMs = 20000) {
    const headers = {
      'Authorization': this.authHeader,
      'Content-Type': 'application/xml; charset=utf-8',
      ...extraHeaders,
    };

    const fetchWithTimeout = (fetchUrl) => {
      const controller = new AbortController();
      const timer = setTimeout(() => controller.abort(), timeoutMs);
      return fetch(fetchUrl, { method, headers, body, redirect: 'manual', signal: controller.signal, ...this.fetchOpts })
        .finally(() => clearTimeout(timer));
    };

    // A thrown fetch carries no detail ("Failed to fetch"), so say what we can know.
    const fetchOrExplain = async (fetchUrl) => {
      try {
        return await fetchWithTimeout(fetchUrl);
      } catch (err) {
        let host = '';
        try { host = new URL(fetchUrl).host; } catch {}
        throw new Error(describeCalDAVFailure({
          label: this.label, step, host,
          permissionGranted: await hasHostPermission(fetchUrl),
          timedOut: err?.name === 'AbortError',
        }));
      }
    };

    let currentUrl = url;
    let response = await fetchOrExplain(currentUrl);

    let hops = 0;
    while (hops < 5) {
      const status = response.status;
      if (status === 0 || response.type === 'opaqueredirect') {
        // redirect:'manual' hides the Location, so this cannot be followed.
        throw new Error(`${this.label} ${step} failed: the server redirected the request (http to https, a missing trailing path, a proxy or a sign-in page). Use the final https address as the server URL.`);
      }
      if (status === 301 || status === 302 || status === 307 || status === 308) {
        const location = response.headers.get('Location');
        if (!location) break;
        currentUrl = new URL(location, currentUrl).href;
        response = await fetchOrExplain(currentUrl);
        hops++;
      } else {
        break;
      }
    }

    return response;
  }

  // Error for an HTTP answer that was not acceptable, naming the failed step
  async failure(res, step) {
    return new Error(describeCalDAVFailure({
      label: this.label, step, status: res.status, redirected: !!res.redirected,
      detail: await serverReason(res),
    }));
  }

  // Discover the calendar-home-set URL for this account
  async connect() {
    const principalBody = `<?xml version="1.0" encoding="utf-8"?><D:propfind xmlns:D="DAV:"><D:prop><D:current-user-principal/></D:prop></D:propfind>`;
    let res = await this.request(this.rootUrl, 'PROPFIND', principalBody, { 'Depth': '0' }, 'discover');
    let principalPath = null;
    if (res.ok) {
      const principalXml = await res.text();
      principalPath = this._hrefInsideTag(principalXml, 'current-user-principal');
    } else if (!this.fallbackPrincipalUrl || res.status === 401 || res.status === 403) {
      throw await this.failure(res, 'discover');
    }
    if (!principalPath && this.fallbackPrincipalUrl) principalPath = this.fallbackPrincipalUrl;
    if (!principalPath) throw new Error(`${this.label} did not return a principal URL. ${this.principalHint}`);

    const principalUrl = this._abs(principalPath);

    const homeBody = `<?xml version="1.0" encoding="utf-8"?><D:propfind xmlns:D="DAV:" xmlns:C="urn:ietf:params:xml:ns:caldav"><D:prop><C:calendar-home-set/></D:prop></D:propfind>`;
    res = await this.request(principalUrl, 'PROPFIND', homeBody, { 'Depth': '0' }, 'discover');
    if (!res.ok) throw await this.failure(res, 'discover');

    const homeXml = await res.text();
    const homePath = this._hrefInsideTag(homeXml, 'calendar-home-set');
    if (!homePath) throw new Error(`${this.label} did not return a calendar-home-set URL`);

    this.calendarHomeUrl = this._abs(homePath);
    if (!this.calendarHomeUrl.endsWith('/')) this.calendarHomeUrl += '/';
  }

  // Find the "Work Shifts" calendar URL, or create it if missing.
  // Matches by display name only — skipping resource-type checks that are
  // fragile across iCloud's varying namespace prefixes.
  async findOrCreateCalendar(displayName) {
    const listBody = `<?xml version="1.0" encoding="utf-8"?><D:propfind xmlns:D="DAV:"><D:prop><D:displayname/><D:resourcetype/></D:prop></D:propfind>`;
    const res = await this.request(this.calendarHomeUrl, 'PROPFIND', listBody, { 'Depth': '1' }, 'list');
    if (!res.ok) throw await this.failure(res, 'list');

    const xml = await res.text();

    for (const block of this._responseBlocks(xml)) {
      const name = this._tagText(block, 'displayname');
      if (name && name.trim() === displayName) {
        const href = this._tagText(block, 'href');
        if (href) return this._abs(href);
      }
    }

    // Calendar not found — create it
    const uid = crypto.randomUUID();
    const newCalUrl = `${this.calendarHomeUrl}${uid}/`;
    const mkBody = `<?xml version="1.0" encoding="utf-8"?><C:mkcalendar xmlns:D="DAV:" xmlns:C="urn:ietf:params:xml:ns:caldav"><D:set><D:prop><D:displayname>${xmlEscape(displayName)}</D:displayname></D:prop></D:set></C:mkcalendar>`;
    const mkRes = await this.request(newCalUrl, 'MKCALENDAR', mkBody, {}, 'create');
    if (mkRes.status !== 201) throw await this.failure(mkRes, 'create');
    console.info(`[${this.label}] Created calendar:`, displayName);
    return newCalUrl;
  }

  // REPORT the calendar to get a map of { uid -> { url, etag } } for our events.
  // Matches on the UID inside each event, not the filename: a calendar that was
  // copied or imported into the server keeps our UIDs under new filenames, and
  // a PUT to <uid>.ics would then be refused as a duplicate UID. Falls back to
  // the filename when the server doesn't return calendar-data.
  async getOurEvents(calendarUrl) {
    const reportBody = `<?xml version="1.0" encoding="utf-8"?><C:calendar-query xmlns:D="DAV:" xmlns:C="urn:ietf:params:xml:ns:caldav"><D:prop><D:getetag/><C:calendar-data/></D:prop><C:filter><C:comp-filter name="VCALENDAR"/></C:filter></C:calendar-query>`;
    const res = await this.request(calendarUrl, 'REPORT', reportBody, { 'Depth': '1' }, 'list');
    if (res.status !== 207 && !res.ok) throw await this.failure(res, 'list');

    const xml = await res.text();
    const result = new Map(); // uid -> { url, etag }
    for (const block of this._responseBlocks(xml)) {
      const href = this._tagText(block, 'href');
      if (!href || !href.endsWith('.ics')) continue;
      const uid = ourUidFromCalendarData(block) || href.split('/').pop().replace(/\.ics$/, '');
      if (uid.startsWith('teams-shift-')) {
        const rawEtag = this._tagText(block, 'getetag') || '';
        result.set(uid, {
          url: this._abs(href),
          etag: rawEtag.replace(/^"|"$/g, '').replace(/^&quot;|&quot;$/g, ''), // strip surrounding quotes
          lacksAlarm: calendarDataLacksAlarm(block),
        });
      }
    }
    return result;
  }

  // PUT a single event. Tries create-only first (If-None-Match: *); if the event
  // already exists (412), retries as an unconditional update. This avoids needing
  // to track ETags while still satisfying iCloud's precondition requirements.
  // Retries up to 2 times on timeout/network errors to handle iCloud stalls.
  // existingUrl: where the server already holds this UID (its filename may differ).
  // The same shift can appear under another filename after the sync read the calendar;
  // the server then refuses the UID, so look its address up again.
  async putEvent(calendarUrl, uid, icsContent, existingUrl = null) {
    const base = calendarUrl.endsWith('/') ? calendarUrl : calendarUrl + '/';
    let url = existingUrl || `${base}${uid}.ics`;
    const headers = { 'Content-Type': 'text/calendar; charset=utf-8' };

    let lastErr;
    for (let attempt = 0; attempt < 3; attempt++) {
      try {
        if (attempt > 0) await sleep(2000 * attempt);
        let res = await this.request(url, 'PUT', icsContent, existingUrl ? headers : { ...headers, 'If-None-Match': '*' }, 'put');
        if (res.status === 412) {
          res = await this.request(url, 'PUT', icsContent, headers, 'put');
        }
        if (res.status < 200 || res.status >= 300) {
          const err = await this.failure(res, 'put');
          if ([400, 403, 409].includes(res.status)) {
            existingUrl = (await this.getOurEvents(calendarUrl)).get(uid)?.url || existingUrl;
            url = existingUrl || url;
          }
          throw err;
        }
        return; // success
      } catch (err) {
        lastErr = err;
        console.warn(`[${this.label}] putEvent attempt ${attempt + 1} failed for ${uid}:`, err.message);
      }
    }
    throw lastErr;
  }

  async deleteEvent(eventUrl) {
    const res = await this.request(eventUrl, 'DELETE', null, {}, 'delete');
    if (res.status !== 204 && res.status !== 200) {
      console.warn(`[${this.label}] DELETE returned HTTP ${res.status}`);
    }
  }

  // Delete every teams-shift-* event from the calendar regardless of date
  // Sync events to iCloud:
  // - Scheduled shifts: always upsert (add new, update existing)
  // - Open shifts: only add if never synced before; if user deleted one from
  //   iCloud, leave it deleted (don't re-add on subsequent syncs)
  // - Stale future events no longer in Teams: delete from iCloud
  async syncEvents(calendarUrl, events, onProgress = null) {
    const currentUids = new Set();
    const now = Date.now();
    let uploaded = 0;

    // Load the set of open shift UIDs we've already pushed to iCloud
    const storedUids = (await chrome.storage.local.get(this.openKey))[this.openKey] || [];

    // Our events already on the server, by UID (their filenames may not be <uid>.ics)
    const existingOurEvents = await this.getOurEvents(calendarUrl);
    const syncedOpenShiftUids = new Set(storedUids);

    // Pre-calculate how many events will actually be uploaded so the fraction
    // fills 0→1 over real uploads, not skipped open shifts.
    // An open shift is sent when it was never pushed, or once more when the
    // server still holds it without any alarm (written before v1.71), so it
    // gets the "no alert" marker. One the user deleted stays deleted.
    const openShiftNeedsPut = (uid) => !syncedOpenShiftUids.has(uid) || !!existingOurEvents.get(uid)?.lacksAlarm;
    const total = events.filter((e) => {
      if (!e.isOpenShift || e.isAvailabilitySignup) return true;
      const uid = shiftUid(e);
      return openShiftNeedsPut(uid);
    }).length || 1;

    for (const event of events) {
      const uid = shiftUid(event);
      currentUids.add(uid);

      if (event.isOpenShift && !event.isAvailabilitySignup) {
        if (openShiftNeedsPut(uid)) {
          await checkCancelled();
          if (onProgress) onProgress(`Uploading shift ${++uploaded} of ${total}…`, uploaded / total);
          await this.putEvent(calendarUrl, uid, buildSingleEventICS(event, uid), existingOurEvents.get(uid)?.url);
          syncedOpenShiftUids.add(uid);
        }
      } else {
        // Scheduled shifts and signed-up availability slots: always upsert
        await checkCancelled();
        if (onProgress) onProgress(`Uploading shift ${++uploaded} of ${total}…`, uploaded / total);
        await this.putEvent(calendarUrl, uid, buildSingleEventICS(event, uid), existingOurEvents.get(uid)?.url);
        // Pace requests to avoid iCloud rate-limiting
        await sleep(250);
      }
    }

    // Delete stale future events that are no longer in Teams
    if (onProgress) onProgress(`Checking ${this.label} calendar…`, 0.97);
    await checkCancelled();
    const stale = [...existingOurEvents.entries()].filter(([uid]) => {
      if (currentUids.has(uid)) return false;
      const startMs = parseInt(uid.replace('teams-shift-', ''), 10);
      return !isNaN(startMs) && startMs > now;
    });
    for (let i = 0; i < stale.length; i++) {
      const [uid, { url }] = stale[i];
      await checkCancelled();
      if (onProgress) onProgress(`Removing old shift ${i + 1} of ${stale.length}…`, 0.97 + (i / stale.length) * 0.02);
      await this.deleteEvent(url);
      syncedOpenShiftUids.delete(uid);
      console.info(`[${this.label}] Deleted stale event:`, uid);
    }

    // Persist updated open shift tracking set
    await chrome.storage.local.set({ [this.openKey]: [...syncedOpenShiftUids] });
  }

  // ── Regex-based XML helpers (DOMParser unavailable in MV3 service workers) ──

  // Namespace prefix is optional — iCloud may omit it in some responses
  _responseBlocks(xml) {
    const blocks = [];
    const re = /<(?:[a-zA-Z]+:)?response[\s>][\s\S]*?<\/(?:[a-zA-Z]+:)?response>/gi;
    let m;
    while ((m = re.exec(xml)) !== null) blocks.push(m[0]);
    return blocks;
  }

  _tagText(xml, localName) {
    const re = new RegExp(`<[a-zA-Z]*:?${localName}[^>]*>([^<]*)<`, 'i');
    const m = re.exec(xml);
    return m ? m[1].trim() : null;
  }

  _hasTag(xml, localName) {
    return new RegExp(`<[a-zA-Z]*:?${localName}[\\s/>]`, 'i').test(xml);
  }

  _hrefInsideTag(xml, parentLocalName) {
    const re = new RegExp(`<[a-zA-Z]*:?${parentLocalName}[^>]*>([\\s\\S]*?)<\\/[a-zA-Z]*:?${parentLocalName}>`, 'i');
    const m = re.exec(xml);
    if (!m) return null;
    return this._tagText(m[1], 'href');
  }
}

// Our UID (without the @teams-shifts-export suffix) from a REPORT response
// block's calendar-data, or null. Unfolds ICS lines and handles &#13; / CDATA.
function ourUidFromCalendarData(block) {
  const m = /<[a-zA-Z]*:?calendar-data[^>]*>([\s\S]*?)<\/[a-zA-Z]*:?calendar-data>/i.exec(block);
  if (!m) return null;
  const ics = m[1].replace(/^<!\[CDATA\[|\]\]>$/g, '').replace(/&#13;|&#xD;/gi, '\r').replace(/\r?\n[ \t]/g, '');
  const u = /(?:^|\n)UID[^:\r\n]*:([^\r\n]+)/.exec(ics);
  if (!u) return null;
  return u[1].trim().replace(/&amp;/g, '&').replace(/@teams-shifts-export$/, '');
}

function xmlEscape(str) {
  return String(str).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

// iCloud: thin wrapper over the generic client (fixed host, default open-shift key)
class iCloudCalDAVClient extends CalDAVClient {
  constructor(email, appPassword) {
    super({
      label: 'iCloud',
      authHeader: 'Basic ' + btoa(`${email}:${appPassword}`),
      origin: 'https://caldav.icloud.com',
      rootUrl: 'https://caldav.icloud.com/',
      credHint: 'Check your Apple ID and app-specific password.',
      principalHint: 'Ensure you are using an app-specific password.',
    });
  }
}

// Nextcloud: user-entered server URL, own storage key for open-shift tracking.
// credentials:'omit' keeps browser cookies for the origin out of the request,
// otherwise Nextcloud's strict cookie check answers 412.
class NextcloudCalDAVClient extends CalDAVClient {
  constructor(serverUrl, user, appPassword) {
    const base = normalizeNextcloudUrl(serverUrl);
    super({
      label: 'Nextcloud',
      authHeader: 'Basic ' + btoa(unescape(encodeURIComponent(`${user}:${appPassword}`))),
      origin: new URL(base).origin,
      rootUrl: `${base}/remote.php/dav/`,
      openKey: 'nextcloudSyncedOpenShiftUids',
      fetchOpts: { credentials: 'omit' },
      credHint: 'Check the server URL, username and app password.',
      principalHint: 'Check the server URL and that you are using an app password.',
      fallbackPrincipalUrl: `${base}/remote.php/dav/principals/users/${encodeURIComponent(user)}/`,
    });
    this.testUrl = `${base}/remote.php/dav/calendars/${encodeURIComponent(user)}/`;
  }

  // One authenticated PROPFIND on the user's calendar collection. Throws the same
  // step-named errors as a sync; nothing is written to the server.
  async testConnection() {
    const body = `<?xml version="1.0" encoding="utf-8"?><D:propfind xmlns:D="DAV:"><D:prop><D:resourcetype/></D:prop></D:propfind>`;
    const res = await this.request(this.testUrl, 'PROPFIND', body, { 'Depth': '0' }, 'test');
    if (res.status !== 207 && !res.ok) throw await this.failure(res, 'test');
    return res.status;
  }
}

// Popup "Test connection": uses the saved settings, returns { success, status | error }
async function testNextcloudConnection() {
  try {
    const cfg = await getNextcloudClient();
    if (cfg.error) return { success: false, error: cfg.error };
    const status = await cfg.client.testConnection();
    return { success: true, status };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

// Strip trailing slashes and any pasted /remote.php/dav path from the server URL
function normalizeNextcloudUrl(url) {
  let u = String(url || '').trim().replace(/\/+$/, '');
  u = u.replace(/\/remote\.php\/(?:dav|webdav).*$/i, '').replace(/\/+$/, '');
  return u;
}

// Build a Nextcloud client from stored settings, or return { error }
async function getNextcloudClient() {
  const cfg = await chrome.storage.local.get(['nextcloudUrl', 'nextcloudUser', 'nextcloudAppPassword', 'nextcloudCalendarName']);
  if (!cfg.nextcloudUrl || !cfg.nextcloudUser || !cfg.nextcloudAppPassword) {
    return { error: 'Nextcloud credentials not configured — open the popup to save them.' };
  }
  const pattern = hostPermissionPattern(normalizeNextcloudUrl(cfg.nextcloudUrl));
  if (!pattern) return { error: 'Nextcloud server URL is invalid.' };
  const granted = await chrome.permissions.contains({ origins: [pattern] }).catch(() => false);
  if (!granted) {
    return { error: 'Permission for the Nextcloud server was not granted — open the popup and save the Nextcloud settings again.' };
  }
  return {
    client: new NextcloudCalDAVClient(cfg.nextcloudUrl, cfg.nextcloudUser, cfg.nextcloudAppPassword),
    calendarName: (cfg.nextcloudCalendarName || '').trim() || 'Work Shifts',
  };
}

// Rewrites every shift in place and removes upcoming ones Teams no longer has. Never empties the
// calendar first: what the history or Teams can't supply again would be lost.
async function clearAndResyncToiCloud() {
  // No overall Promise.race timeout here — per-request 20s timeouts in request()
  // are sufficient. Using Promise.race causes a goroutine leak where syncEvents
  // continues running after timeout and saves syncedOpenShiftUids to storage,
  // marking open shifts as "already synced" even though they never reached iCloud.
  const { syncRunning } = await chrome.storage.local.get('syncRunning');
  if (syncRunning) return { success: false, error: 'Sync already in progress' };

  try {
    const { icloudEmail, icloudAppPassword, lastEvents: storedLast } = await chrome.storage.local.get(['icloudEmail', 'icloudAppPassword', 'lastEvents']);
    const lastEvents = storedLast && (await withWorkPlace(storedLast));
    if (!icloudEmail || !icloudAppPassword) {
      return { success: false, error: 'iCloud credentials not configured — open the popup to save them.' };
    }
    if (!lastEvents || !lastEvents.length) {
      return { success: false, error: 'No shift data available — run a sync first.' };
    }
    const client = new iCloudCalDAVClient(icloudEmail, icloudAppPassword);
    setProgress('Connecting to iCloud…', 68);
    await client.connect();
    const regularEvents = lastEvents.filter(e => !e.isAvailabilitySignup);
    const signupEvents = lastEvents.filter(e => e.isAvailabilitySignup);

    setProgress('Loading Work Shifts calendar…', 71);
    const calendarUrl = await client.findOrCreateCalendar('Work Shifts');
    const signupCalendarUrl = await client.findOrCreateCalendar('Open Time Signup');

    // Reset open shift tracking BEFORE re-syncing so all open shifts are re-added
    await chrome.storage.local.set({ syncedOpenShiftUids: [] });
    await client.syncEvents(calendarUrl, regularEvents, (step, fraction) => {
      setProgress(step, 80 + Math.round(fraction * (signupEvents.length ? 9 : 18)));
    });
    await client.syncEvents(signupCalendarUrl, signupEvents, (step, fraction) => {
      setProgress(step, 89 + Math.round(fraction * 9));
    });
    console.info('[ShiftsExport] iCloud clear & resync complete —', lastEvents.length, 'events');
    return { success: true };
  } catch (err) {
    console.error('[ShiftsExport] iCloud clear & resync error:', err);
    // Reset tracking set so the next regular sync re-adds any open shifts that
    // didn't make it to iCloud due to this failure.
    await chrome.storage.local.set({ syncedOpenShiftUids: [] }).catch(() => {});
    return { success: false, error: err.message };
  } finally {
    // Without this the progress flag stays set, every later sync (including the
    // automatic one) stops with "Sync already in progress", and the popup shows
    // the last step forever.
    clearProgress();
  }
}

async function syncToiCloud(events) {
  // No overall Promise.race timeout — per-request 20s timeouts in request() prevent
  // hanging. Promise.race leaks the inner async continuation, which can save
  // syncedOpenShiftUids to storage after a timeout, marking open shifts as synced
  // even when they never reached iCloud.
  try {
    const { icloudEmail, icloudAppPassword } = await chrome.storage.local.get(['icloudEmail', 'icloudAppPassword']);
    if (!icloudEmail || !icloudAppPassword) {
      return { success: false, error: 'iCloud credentials not configured — open the popup to save them.' };
    }
    const client = new iCloudCalDAVClient(icloudEmail, icloudAppPassword);
    setProgress('Connecting to iCloud…', 75);
    await client.connect();

    const regularEvents = events.filter(e => !e.isAvailabilitySignup);
    const signupEvents = events.filter(e => e.isAvailabilitySignup);

    setProgress('Loading Work Shifts calendar…', 79);
    const calendarUrl = await client.findOrCreateCalendar('Work Shifts');
    await client.syncEvents(calendarUrl, regularEvents, (step, fraction) => {
      setProgress(step, 83 + Math.round(fraction * (signupEvents.length ? 7 : 14)));
    });

    if (signupEvents.length) {
      setProgress('Loading Open Time Signup calendar…', 90);
      const signupCalendarUrl = await client.findOrCreateCalendar('Open Time Signup');
      await client.syncEvents(signupCalendarUrl, signupEvents, (step, fraction) => {
        setProgress(step, 90 + Math.round(fraction * 7));
      });
    }

    console.info('[ShiftsExport] iCloud sync complete —', events.length, 'events');
    return { success: true };
  } catch (err) {
    console.error('[ShiftsExport] iCloud CalDAV error:', err);
    return { success: false, error: err.message };
  }
}

// Rewrites every shift in place and removes upcoming ones Teams no longer has. Never empties the
// calendar first: what the history or Teams can't supply again would be lost.
async function clearAndResyncToNextcloud() {
  const { syncRunning } = await chrome.storage.local.get('syncRunning');
  if (syncRunning) return { success: false, error: 'Sync already in progress' };

  try {
    const { lastEvents: storedLast } = await chrome.storage.local.get('lastEvents');
    const lastEvents = storedLast && (await withWorkPlace(storedLast));
    const cfg = await getNextcloudClient();
    if (cfg.error) return { success: false, error: cfg.error };
    if (!lastEvents || !lastEvents.length) {
      return { success: false, error: 'No shift data available — run a sync first.' };
    }
    const { client, calendarName } = cfg;
    setProgress('Connecting to Nextcloud…', 68);
    await client.connect();
    const regularEvents = lastEvents.filter(e => !e.isAvailabilitySignup);
    const signupEvents = lastEvents.filter(e => e.isAvailabilitySignup);

    setProgress(`Loading ${calendarName} calendar…`, 71);
    const calendarUrl = await client.findOrCreateCalendar(calendarName);
    const signupCalendarUrl = await client.findOrCreateCalendar('Open Time Signup');

    await chrome.storage.local.set({ nextcloudSyncedOpenShiftUids: [] });
    await client.syncEvents(calendarUrl, regularEvents, (step, fraction) => {
      setProgress(step, 80 + Math.round(fraction * (signupEvents.length ? 9 : 18)));
    });
    await client.syncEvents(signupCalendarUrl, signupEvents, (step, fraction) => {
      setProgress(step, 89 + Math.round(fraction * 9));
    });
    console.info('[ShiftsExport] Nextcloud clear & resync complete —', lastEvents.length, 'events');
    return { success: true };
  } catch (err) {
    console.error('[ShiftsExport] Nextcloud clear & resync error:', err);
    await chrome.storage.local.set({ nextcloudSyncedOpenShiftUids: [] }).catch(() => {});
    return { success: false, error: err.message };
  } finally {
    clearProgress();
  }
}

async function syncToNextcloud(events) {
  try {
    const cfg = await getNextcloudClient();
    if (cfg.error) return { success: false, error: cfg.error };
    const { client, calendarName } = cfg;
    setProgress('Connecting to Nextcloud…', 75);
    await client.connect();

    const regularEvents = events.filter(e => !e.isAvailabilitySignup);
    const signupEvents = events.filter(e => e.isAvailabilitySignup);

    setProgress(`Loading ${calendarName} calendar…`, 79);
    const calendarUrl = await client.findOrCreateCalendar(calendarName);
    await client.syncEvents(calendarUrl, regularEvents, (step, fraction) => {
      setProgress(step, 83 + Math.round(fraction * (signupEvents.length ? 7 : 14)));
    });

    if (signupEvents.length) {
      setProgress('Loading Open Time Signup calendar…', 90);
      const signupCalendarUrl = await client.findOrCreateCalendar('Open Time Signup');
      await client.syncEvents(signupCalendarUrl, signupEvents, (step, fraction) => {
        setProgress(step, 90 + Math.round(fraction * 7));
      });
    }

    console.info('[ShiftsExport] Nextcloud sync complete —', events.length, 'events');
    return { success: true };
  } catch (err) {
    console.error('[ShiftsExport] Nextcloud CalDAV error:', err);
    return { success: false, error: err.message };
  }
}

// ─── Message Handler (from popup) ────────────────────────────────────────────

chrome.runtime.onMessage.addListener((msg, _sender, sendResponse) => {
  if (msg.action === 'SYNC_PROGRESS') {
    chrome.storage.local.set({ syncRunning: true, syncStep: msg.step, syncPercent: msg.percent }).catch(() => {});
    return false;
  }

  if (msg.action === 'CANCEL_SYNC') {
    clearProgress();
    chrome.storage.local.set({ syncCancelled: true, lastError: null }).catch(() => {});
    return false;
  }

  if (msg.action === 'EXPORT_NOW') {
    oneAtATime(() => runExport({ auto: false, force: true })).then((r) => {
      try { sendResponse(r); } catch {}
    });
    return true;
  }

  if (msg.action === 'GET_STATUS') {
    chrome.storage.local.get(['lastExport', 'lastCount', 'userName', 'importToOutlook'], (data) => {
      try { sendResponse(data); } catch {}
    });
    return true;
  }

  if (msg.action === 'SET_IMPORT_TO_OUTLOOK') {
    chrome.storage.local.set({ importToOutlook: msg.value });
    return false;
  }

  if (msg.action === 'SET_INCLUDE_OPEN_SHIFTS') {
    chrome.storage.local.set({ includeOpenShifts: msg.value });
    return false;
  }

  if (msg.action === 'SET_INCLUDE_SIGNED_UP_SLOTS') {
    chrome.storage.local.set({ includeSignedUpSlots: msg.value });
    return false;
  }

  if (msg.action === 'SET_IMPORT_TO_ICLOUD') {
    chrome.storage.local.set({ importToiCloud: msg.value });
    return false;
  }

  if (msg.action === 'SET_IMPORT_TO_NEXTCLOUD') {
    chrome.storage.local.set({ importToNextcloud: msg.value });
    return false;
  }

  if (msg.action === 'TEST_NEXTCLOUD') {
    testNextcloudConnection().then((r) => {
      try { sendResponse(r); } catch {}
    });
    return true;
  }

  if (msg.action === 'DOWNLOAD_ICS') {
    chrome.storage.local.get('lastICS', (data) => {
      if (!data.lastICS) {
        try { sendResponse({ success: false, error: 'No ICS available — run an export first.' }); } catch {}
        return;
      }
      const filename = buildFilename();
      downloadICS(data.lastICS, filename).then(() => {
        try { sendResponse({ success: true }); } catch {}
      }).catch((err) => {
        try { sendResponse({ success: false, error: err.message }); } catch {}
      });
    });
    return true;
  }

  if (msg.action === 'CLEAR_AND_REIMPORT') {
    oneAtATime(async () => {
      try {
        const { importToOutlook, importToiCloud, importToNextcloud } = await chrome.storage.local.get(['importToOutlook', 'importToiCloud', 'importToNextcloud']);

        // Scrape fresh shifts — skip iCloud sync here; we handle it below with a full clear+resync
        const exportResult = await runExport({ auto: false, force: true, skipICloud: true, skipNextcloud: true, historyDays: HISTORY_DAYS });
        if (!exportResult.success) {
          try { sendResponse({ success: false, error: exportResult.error }); } catch {}
          return;
        }

        const { lastICS, lastCount } = await chrome.storage.local.get(['lastICS', 'lastCount']);
        let outlookResult = null;
        let icloudResult = null;
        let nextcloudResult = null;

        // Clear + reimport to Outlook
        if (importToOutlook) {
          if (!lastICS) {
            outlookResult = { success: false, error: 'No ICS content available' };
          } else {
            const outlookTab = await getOrOpenOutlookTab();
            await chrome.scripting.executeScript({
              target: { tabId: outlookTab.id },
              files: ['outlook_content.js'],
            });
            await sleep(500);
            outlookResult = await chrome.tabs.sendMessage(outlookTab.id, {
              action: 'CLEAR_AND_IMPORT_ICS',
              icsContent: lastICS,
            });
          }
        }

        // Clear + reimport to iCloud
        if (importToiCloud) {
          icloudResult = await clearAndResyncToiCloud();
        }

        // Clear + reimport to Nextcloud
        if (importToNextcloud) {
          nextcloudResult = await clearAndResyncToNextcloud();
        }

        const success = (!importToOutlook || outlookResult?.success) &&
                        (!importToiCloud || icloudResult?.success) &&
                        (!importToNextcloud || nextcloudResult?.success);
        // Store failures so the popup shows them on its next open, since the
        // popup that sent this message may already be closed.
        const targetError = [
          importToOutlook && !outlookResult?.success ? `Outlook: ${outlookResult?.error || 'no response'}` : null,
          icloudResult && !icloudResult.success ? `iCloud: ${icloudResult.error}` : null,
          nextcloudResult && !nextcloudResult.success ? `Nextcloud: ${nextcloudResult.error}` : null,
        ].filter(Boolean).join(' · ');
        await chrome.storage.local.set(targetError
          ? { lastError: targetError, lastErrorTime: Date.now() + 1, lastErrorScope: 'destination' }
          : { lastError: null });
        try { sendResponse({ success, count: lastCount, outlookResult, icloudResult, nextcloudResult }); } catch {}
      } catch (err) {
        clearProgress();
        await chrome.storage.local.set({ lastError: err.message, lastErrorTime: Date.now() + 1, lastErrorScope: 'export' }).catch(() => {});
        try { sendResponse({ success: false, error: err.message }); } catch {}
      }
    }).then((r) => { try { if (r) sendResponse(r); } catch {} }); // only a refused start returns something
    return true;
  }
});
