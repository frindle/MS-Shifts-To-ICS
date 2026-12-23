// node tests/lookback.test.js: a shift that starts and ends between two exports is still exported, once.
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
  const shift = (ms, title) => ({ id: title, title, startTime: new Date(ms).toISOString(), endTime: new Date(ms + 10 * H).toISOString() });
  const reply = (body) => ({ ok: true, status: 200, text: async () => JSON.stringify(body), json: async () => body });
  const fetch = async (url) => {
    urls.push(url);
    if (url.endsWith('/users/me/teams')) return reply({ teams: [{ id: 'T1' }] });
    if (!url.includes('/dataindaterange?')) return reply({});
    return reply({
      shifts: [shift(+today - 20 * H, 'D4A'), shift(+today + 28 * H, 'D13P')], // over yesterday; tomorrow
      openShifts: [shift(+today - 21 * H, 'D6A')], // an open shift that ended yesterday
    });
  };
  const ctx = vm.createContext({ chrome: fake, browser: fake, console, URL, URLSearchParams, fetch, setTimeout, clearTimeout, setInterval, clearInterval });
  vm.runInContext(src, ctx);
  vm.runInContext("capturedShiftsHeaders = [{ name: 'Authorization', value: 'x' }]; capturedApiBase = 'https://shifts.test'; capturedTenantId = 'TEN';", ctx);

  const events = await ctx.fetchShifts();
  const weekAgo = new Date(today); weekAgo.setDate(weekAgo.getDate() - 7);
  assert.equal(new URL(urls.find((u) => u.includes('/dataindaterange?'))).searchParams.get('startTime'), weekAgo.toISOString());
  assert.deepEqual(events.map((e) => e.summary).sort(), ['D13P', 'D4A']); // the ended open shift stays out

  Object.assign(store, { importToiCloud: true, includeOpenShifts: true });
  ctx.syncToiCloud = async (evs) => { synced.push(evs.map((e) => e.summary).sort()); return { success: true }; };
  for (let run = 0; run < 2; run++) { // the second run finds the shift in history too: still one copy
    const r = await ctx.runExport({ auto: true });
    assert.equal(r.success, true, r.error);
    assert.deepEqual(synced[run], ['D13P', 'D4A']);
  }
  console.log(dir, 'ok');
}
(async () => { for (const d of ['teams-shifts-exporter-chrome', 'teams-shifts-exporter-firefox']) await check(d); })().catch((e) => { console.error(e); process.exit(1); });
