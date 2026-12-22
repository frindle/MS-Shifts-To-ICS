// node tests/empty-scrape-guard.test.js: an empty scrape must not wipe future events; ICS UIDs are stable.
const fs = require('fs'), vm = require('vm'), assert = require('assert');
async function check(dir) {
const src = fs.readFileSync(__dirname + `/../${dir}/background.js`, 'utf8');
const store = {}, notes = [], synced = [];
const noop = new Proxy(function () {}, { get: () => noop, apply: () => undefined });
const fake = new Proxy({}, { get: (_, n) => n === 'storage' ? { local: {
  get: async (k) => Object.fromEntries([].concat(k).filter((x) => x in store).map((x) => [x, store[x]])),
  set: async (o) => { Object.assign(store, o); },
} } : n === 'notifications' ? { create: (id, o) => notes.push(o.message) } : noop });
const ctx = vm.createContext({ chrome: fake, browser: fake, console, URL, setTimeout, clearTimeout, setInterval, clearInterval });
vm.runInContext(src, ctx);
let scraped = [];
ctx.fetchShifts = async () => scraped;
ctx.syncToiCloud = async (evs) => { synced.push(evs); return { success: true }; };
const H = 3600e3, ev = (startMs, summary) => ({ startMs, endMs: startMs + 8 * H, summary });
  const future = ev(Date.now() + 48 * H, 'Day Shift');
  Object.assign(store, { importToiCloud: true, storedEvents: [future] });

  scraped = []; // 200 OK but zero events: keep calendar, warn
  let r = await ctx.runExport({ auto: true });
  assert.equal(r.success, false); assert.equal(synced.length, 0);
  assert.equal(notes.length, 1); assert.match(store.lastError, /no upcoming shifts.*manual sync/);
  assert.deepEqual(store.storedEvents, [future]);

  scraped = [ev(Date.now() + 72 * H, 'Night Shift')]; // real scrape: stale future event is dropped from the sync
  r = await ctx.runExport({ auto: true });
  assert.equal(r.success, true); assert.equal(synced.length, 1);
  assert.deepEqual(synced[0].map((e) => e.summary), ['Night Shift']);

  scraped = []; // empty again: auto still blocked, manual (force) goes through and clears future events
  r = await ctx.runExport({ auto: true });
  assert.equal(r.success, false); assert.equal(synced.length, 1);
  r = await ctx.runExport({ auto: false, force: true });
  assert.equal(r.success, true); assert.equal(synced.length, 2); assert.deepEqual(synced[1], []);

  const e = ev(Date.UTC(2030, 0, 1), 'Day Shift!'); // UIDs ignore array position
  const uid = (ics) => ics.match(/UID:(.*)@shifts-export/)[1];
  assert.equal(uid(ctx.generateICS([e])), uid(ctx.generateICS([ev(0, 'x'), e]).split('BEGIN:VEVENT').slice(2).join('BEGIN:VEVENT')));
  assert.equal(uid(ctx.generateICS([e])), `teams-shift-${e.startMs}-dayshift`);
  console.log(dir, 'ok');
}
(async () => { for (const d of ['teams-shifts-exporter-chrome', 'teams-shifts-exporter-firefox']) await check(d); })().catch((e) => { console.error(e); process.exit(1); });
