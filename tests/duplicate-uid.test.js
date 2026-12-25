// node tests/duplicate-uid.test.js: a shift another app added under its own filename mid-sync is updated there, not refused.
const fs = require('fs'), vm = require('vm'), assert = require('assert');
async function check(dir) {
  const src = fs.readFileSync(__dirname + `/../${dir}/background.js`, 'utf8');
  const noop = new Proxy(function () {}, { get: () => noop, apply: () => undefined });
  const quiet = { ...console, warn() {}, info() {} };
  const ctx = vm.createContext({ chrome: noop, browser: noop, console: quiet, URL, setTimeout: (f) => setTimeout(f, 0), clearTimeout, setInterval, clearInterval, fetch: noop, btoa, AbortController, Response });
  vm.runInContext(src + ';this.Client = NextcloudCalDAVClient;', ctx);
  const cal = 'https://cloud.example/remote.php/dav/calendars/u/work/', uid = 'teams-shift-1800000000000-day';
  const make = (held) => {
    const c = new ctx.Client('https://cloud.example', 'u', 'p'), puts = [];
    c.request = async (url, method, body, headers) => {
      if (method === 'REPORT') return new Response(held ? `<d:multistatus><d:response><d:href>/remote.php/dav/calendars/u/work/${held}</d:href><d:getetag>"1"</d:getetag><cal:calendar-data>BEGIN:VCALENDAR\r\nBEGIN:VEVENT\r\nUID:${uid}@teams-shifts-export\r\nEND:VEVENT\r\nEND:VCALENDAR</cal:calendar-data></d:response></d:multistatus>` : '<d:multistatus></d:multistatus>', { status: 207 });
      puts.push([url, 'If-None-Match' in headers]);
      return held && url === cal + held ? new Response(null, { status: 204 })
        : new Response('<s:message>Calendar object with uid already exists in this calendar collection.</s:message>', { status: 409 });
    };
    return [c, puts];
  };
  let [c, puts] = make('323E-FOREIGN.ics'); // refused under our name, then updated where the server holds it
  await c.putEvent(cal, uid, 'ICS');
  assert.deepEqual(puts, [[`${cal}${uid}.ics`, true], [`${cal}323E-FOREIGN.ics`, false]]);
  [c, puts] = make(null); // refused for another reason: still fails with the server's words after 3 tries
  await assert.rejects(c.putEvent(cal, uid, 'ICS'), /409/);
  assert.equal(puts.length, 3);
  console.log(dir, 'ok');
}
(async () => { await check('teams-shifts-exporter-chrome'); })().catch((e) => { console.error(e); process.exit(1); });
