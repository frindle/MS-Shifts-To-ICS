// node tests/lookback.test.js: a shift that starts and ends between two exports is still exported, once,
// and the look-back changes nothing already exported.
const fs = require('fs'), vm = require('vm'), assert = require('assert');
async function check(dir) {
  const src = fs.readFileSync(__dirname + `/../${dir}/background.js`, 'utf8');
  const store = {}, synced = [], urls = [];
  const noop = new Proxy(function () {}, { get: () => noop, apply: () => undefined });
  const fake = new Proxy({}, { get: (_, n) => n === 'storage' ? { local: {
    get: async (k) => Object.fromEntries([].concat(k).filter((x) => x in store).map((x) => [x, store[x]])),
    set: async (o) => { Object.assign(store, o); },
  } } : noop });
  const H = 3600e3, today = new Date(); today.setHours(0, 0, 0, 0);
  const at = (h) => +today + h * H; // hours from today's midnight
  const shift = (h, title) => ({ id: title, title, startTime: new Date(at(h)).toISOString(), endTime: new Date(at(h) + 10 * H).toISOString() });
  const reply = (body) => ({ ok: true, status: 200, text: async () => JSON.stringify(body), json: async () => body });
  const fetch = async (url) => {
    urls.push(url);
    if (url.endsWith('/users/me/teams')) return reply({ teams: [{ id: 'T1' }] });
    if (!url.includes('/dataindaterange?')) return reply({});
    return reply({
      shifts: [
        shift(-63, 'D9P / edited'), // 3 days ago: the stored D9P, renamed in Teams after it was exported
        shift(-44, 'D4A'), // 2 days ago, never exported; a sign-up the same day must not hide it
        shift(-11, 'D3P'), // yesterday 13:00-23:00, never exported
        shift(28, 'D13P'), // tomorrow
      ],
      openShifts: [
        shift(-21, 'D6A'), // ended yesterday: can't be taken
        shift(5, 'D5A'), // today 05:00, 6 h after D3P: takeable, as before the look-back
      ],
    });
  };
  const ctx = vm.createContext({ chrome: fake, browser: fake, console, URL, URLSearchParams, fetch, setTimeout, clearTimeout, setInterval, clearInterval });
  vm.runInContext(src, ctx);
  vm.runInContext("capturedShiftsHeaders = [{ name: 'Authorization', value: 'x' }]; capturedApiBase = 'https://shifts.test'; capturedTenantId = 'TEN';", ctx);

  const events = await ctx.fetchShifts();
  const weekAgo = new Date(today); weekAgo.setDate(weekAgo.getDate() - 7);
  assert.equal(new URL(urls.find((u) => u.includes('/dataindaterange?'))).searchParams.get('startTime'), weekAgo.toISOString());
  assert.deepEqual(events.map((e) => e.summary).sort(), ['D13P', 'D3P', 'D4A', 'D5A', 'D9P / edited'].sort());

  Object.assign(store, { importToiCloud: true, includeOpenShifts: true, storedEvents: [
    { summary: 'D9P', notes: '', startMs: at(-63), endMs: at(-53), isOpenShift: false, isAllDay: false },
    { summary: 'Avl 0400', notes: '', startMs: at(-48), endMs: at(-24), isOpenShift: true, isAvailabilitySignup: true, isAllDay: false },
  ] });
  ctx.syncToiCloud = async (evs) => { synced.push(evs.map((e) => e.summary).sort()); return { success: true }; };
  for (let run = 0; run < 2; run++) { // the second run finds every shift in history too: still one copy each
    const r = await ctx.runExport({ auto: true });
    assert.equal(r.success, true, r.error);
    assert.deepEqual(synced[run], ['Avl 0400', 'D13P', 'D3P', 'D4A', 'D5A', 'D9P'].sort());
  }
  console.log(dir, 'ok');
}
(async () => { for (const d of ['teams-shifts-exporter-chrome', 'teams-shifts-exporter-firefox']) await check(d); })().catch((e) => { console.error(e); process.exit(1); });
