// node tests/alarm-catchup.test.js: the daily alarm's late-fire branch in the Chrome background.js.
const fs = require('fs'), vm = require('vm'), assert = require('assert');
const src = fs.readFileSync(__dirname + '/../teams-shifts-exporter-chrome/background.js', 'utf8');
const on = {}, created = [];
const ns = (n) => new Proxy({}, { get: (_, k) => (n === 'alarms' && k === 'create' ? (name, o) => created.push([name, o]) : { addListener: (f) => { on[n + '.' + k] = f; } }) });
const ctx = vm.createContext({ chrome: new Proxy({}, { get: (_, n) => ns(n) }), console, URL });
vm.runInContext(src, ctx);
let runs = 0;
ctx.runExport = async () => { runs++; };
const fire = (name, lateMs) => on['alarms.onAlarm']({ name, scheduledTime: Date.now() - lateMs });
(async () => {
  await fire('daily-shifts-export', 3 * 3600e3); // missed overnight: deferred, not run
  assert.equal(runs, 0); assert.equal(created.length, 1);
  assert.equal(created[0][0], 'daily-shifts-export-catchup');
  assert.ok(Math.abs(created[0][1].when - Date.now() - 90e3) < 5e3);
  await fire('daily-shifts-export-catchup', 1e3); // the catch-up on time: runs
  await fire('daily-shifts-export', 2e3); // the daily alarm on time: runs
  await fire('something-else', 0); // other alarms: ignored
  assert.equal(runs, 2); assert.equal(created.length, 1);
  console.log('alarm-catchup ok');
})().catch((e) => { console.error(e); process.exit(1); });
