// node tests/clear-reimport.test.js: Clear & Re-import brings five years back from Teams, deletes no past event
// it can't bring back, and no second export starts while one runs, even after Cancel.
const fs = require('fs'), vm = require('vm'), assert = require('assert');
const H = 3600e3, D = 24 * H, today = +new Date().setHours(0, 0, 0, 0);
const shifts = [[-2000, 'TOO OLD'], [-700, 'D1A'], [-30, 'D2A'], [2, 'D3A']].map(([d, title]) => (
  { id: title, title, startTime: new Date(today + d * D + 6 * H).toISOString(), endTime: new Date(today + d * D + 16 * H).toISOString() }));
const uid = (day, title) => `teams-shift-${today + day * D + 6 * H}-${title.toLowerCase()}`;

async function run({ refuseOlder }) {
  const src = fs.readFileSync(__dirname + '/../teams-shifts-exporter-chrome/background.js', 'utf8');
  const store = { importToNextcloud: true }, server = new Set([uid(-500, 'GONE'), uid(-30, 'D2A'), uid(5, 'STALE')]), ranges = [];
  let listener, uploading = 0, most = 0;
  const noop = new Proxy(function () {}, { get: () => noop, apply: () => undefined });
  const chrome = new Proxy({}, { get: (_, n) => n === 'storage' ? { local: {
    get: async (k) => Object.fromEntries([].concat(k).filter((x) => x in store).map((x) => [x, store[x]])),
    set: async (o) => { Object.assign(store, o); },
  } } : n === 'runtime' ? { onInstalled: noop, onStartup: noop, onMessage: { addListener: (f) => { listener = f; } } } : noop });
  const reply = (body, ok = true) => ({ ok, status: ok ? 200 : 400, text: async () => JSON.stringify(body), json: async () => body });
  const fetch = async (url) => {
    await new Promise((r) => setTimeout(r, 5));
    if (url.endsWith('/users/me/teams')) return reply({ teams: [{ id: 'T1' }] });
    if (!url.includes('/dataindaterange?')) return reply({});
    const q = new URL(url).searchParams, from = +new Date(q.get('startTime')), to = +new Date(q.get('endTime'));
    ranges.push([from, to]);
    if (refuseOlder && to < today) return reply({ error: 'range' }, false);
    return reply({ shifts: shifts.filter((s) => +new Date(s.endTime) > from && +new Date(s.startTime) < to) });
  };
  const quiet = { ...console, warn() {}, info() {}, error() {} };
  const ctx = vm.createContext({ chrome, console: quiet, URL, URLSearchParams, fetch, btoa, TextEncoder, setTimeout: (f) => setTimeout(f, 0), clearTimeout, setInterval, clearInterval });
  vm.runInContext(src + ';this.Client = NextcloudCalDAVClient;', ctx);
  vm.runInContext("capturedShiftsHeaders = [{ name: 'Authorization', value: 'x' }]; capturedApiBase = 'https://shifts.test'; capturedTenantId = 'TEN';", ctx);
  const client = new ctx.Client('https://cloud.example', 'u', 'p');
  client.connect = async () => {};
  client.findOrCreateCalendar = async (name) => name;
  client.getOurEvents = async (cal) => new Map(cal === 'Work Shifts' ? [...server].map((u) => [u, { url: u }]) : []);
  client.deleteEvent = async (url) => { server.delete(url); };
  client.putEvent = async (cal, u) => {
    most = Math.max(most, ++uploading);
    await new Promise((r) => setTimeout(r, 5));
    uploading--; server.add(u);
  };
  ctx.getNextcloudClient = async () => ({ client, calendarName: 'Work Shifts' });
  // the answer goes out just before the run is over, hence the extra turn
  const send = (action) => new Promise((r) => listener({ action }, {}, (x) => setTimeout(r, 0, x)));

  const first = send('CLEAR_AND_REIMPORT');
  const second = await send('EXPORT_NOW');
  assert.match(second.error, /still running/);
  await new Promise((r) => setTimeout(r, 10)); // Teams is being read
  listener({ action: 'CANCEL_SYNC' }, {}, () => {});
  assert.match((await send('CLEAR_AND_REIMPORT')).error, /still running/);
  assert.match((await first).error, /cancelled/);
  assert.equal(server.size, 3); // cancelled: the calendar still holds all it had

  ranges.length = 0;
  const r = await send('CLEAR_AND_REIMPORT');
  assert.equal(r.success, true, JSON.stringify(r));
  assert.equal(most, 1);
  const want = [uid(-500, 'GONE'), uid(-30, 'D2A'), uid(2, 'D3A'), ...(refuseOlder ? [] : [uid(-700, 'D1A')])];
  assert.deepEqual([...server].sort(), want.sort());
  if (!refuseOlder) {
    assert(ranges.at(-1)[0] <= today - 5 * 365 * D);
    for (let i = 1; i < ranges.length; i++) assert.equal(ranges[i][1], ranges[i - 1][0]); // no gaps
  }
  assert.equal((await send('EXPORT_NOW')).success, true); // the lock is released
}
(async () => { await run({}); await run({ refuseOlder: true }); console.log('ok'); process.exit(0); })().catch((e) => { console.error(e); process.exit(1); });
