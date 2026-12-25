# MS Shifts To ICS

Browser extensions that scrape your Microsoft Teams Shifts schedule and export it to a calendar (ICS / Outlook / iCloud / Nextcloud).

## Download

### Firefox
> **[Download latest Firefox extension (.xpi)](https://github.com/frindle/MS-Shifts-To-ICS/releases/latest/download/teams-shifts-exporter-firefox-signed.xpi)**

1. Click the link above to download the `.xpi` file
2. In Firefox, go to `about:addons` → gear icon → **Install Add-on From File…**
3. Select the downloaded `.xpi`

### Chrome / Edge
Load unpacked from the `teams-shifts-exporter-chrome` folder:

1. Go to `chrome://extensions` and enable **Developer mode**
2. Click **Load unpacked** and select the `teams-shifts-exporter-chrome` folder from this repo

## Features

- Scrapes your Teams Shifts schedule (including open shifts)
- Exports to ICS file, Outlook Calendar, iCloud Calendar, or Nextcloud (CalDAV)
- Auto-syncs on a daily schedule
- Skips open shifts that overlap or are within 8 hours of your assigned shifts
- Supports midnight-crossing shifts

## Usage

1. Open Microsoft Teams Shifts in your browser
2. Click the extension icon and hit **Sync Shifts**
3. Optionally enable **Outlook Calendar**, **iCloud Calendar** or **Nextcloud / CalDAV** sync in the popup

### Nextcloud / CalDAV setup

1. In Nextcloud, go to **Personal settings → Security → Devices & sessions** and create an **app password**.
2. In the extension popup, enable **Nextcloud / CalDAV** and enter your server URL (e.g. `https://cloud.example.com`), username, app password and calendar name (default `Work Shifts`).
3. Click **Save & Grant Access** and accept the browser prompt to allow the extension to reach that server (the URL is user-entered, so the permission is requested at save time).

The calendar is created if it does not exist. Nextcloud sync tracks its own state, separate from iCloud, so both can be enabled at once.

If your server sits behind Cloudflare Access / SSO, the CalDAV path must be reachable from the browser or container, for example via a LAN URL or a bypass policy for `/remote.php/dav`.

**Docker:** set `NEXTCLOUD_URL`, `NEXTCLOUD_USER`, `NEXTCLOUD_APP_PASSWORD` (and optionally `NEXTCLOUD_CALENDAR_NAME`) in the container environment, or fill in the Nextcloud section of the dashboard. Dashboard values take precedence over environment variables.

### Shift location

Open **Shift location** in the popup and enter your work address, and optionally its coordinates (`latitude, longitude`). Every timed shift then carries the address as its location. With coordinates, each shift also gets `GEO` and Apple's structured location, so Calendar shows a map pin and travel time without looking the address up. Time off and availability sign-ups get no location. Leave both fields empty to turn it off.

**Docker:** fill in the two Shift location fields on the dashboard, or set `WORK_LOCATION` and `WORK_GEO` in the container environment. Dashboard values take precedence.

## Changelog

### v1.78
- **Clear & Re-import reads five years back from Teams**, not one. Shifts older than a year were missing after a re-import. Teams may keep less than that; what it returns is used.

### v1.77
- **Clear & Re-import no longer loses past shifts.** It used to empty the calendar first and then upload only the shifts in the extension's own history, so anything older was gone. Now nothing is deleted first: every shift is rewritten in place, upcoming shifts that Teams no longer has are removed, and past shifts the exporter can't supply again stay.
- **Clear & Re-import reads the past year from Teams**, so older shifts come back to the calendar. If Teams refuses older dates, what it did return is used.
- **Only one export runs at a time.** Pressing Cancel and starting again, or starting a second export while one ran, let both write to the calendar at once. A second start now says that a sync is still running or stopping.

### v1.76
- **"Calendar object with uid already exists" (HTTP 409) no longer stops the sync.** When the calendar already holds a shift under another filename, the server refuses the exporter's copy. The exporter now looks up where the server holds that shift, updates it there and goes on with the rest. Two exports running at once could cause this; see v1.77.

### v1.75
- **A shift added at the last minute is no longer lost.** Each export used to read shifts from midnight of the day it ran, so a shift added after one export and over before the next (a last-minute OT shift) was never exported. Exports now read from a week back. A past shift already in the history keeps its stored copy, so nothing already exported changes; open shifts that already ended are still left out.
- **An empty read from Teams no longer clears future shifts.** If Teams returns no upcoming shifts while the history still has some, the automatic export leaves the calendars alone and says so; a manual export accepts the empty schedule. Calendar event IDs no longer depend on list order.

### v1.74
- **A daily export missed while Chrome was closed or the Mac asleep no longer fails.** Chrome fires a missed alarm the moment it launches or wakes, before the network and Teams are up. That run now starts 90 seconds later; an on-time daily export still runs right away.

### v1.73 (Firefox v1.69)
- **"Last export" always updates after a good export.** It is recorded as soon as the shifts are read, so a slow or failing calendar destination can no longer leave it on an old date.
- **Nextcloud errors say what failed.** Instead of a bare "Failed to fetch", the popup names the CalDAV step (discover, list, create, upload, delete) and the reason: no answer, a missing site permission, a redirect, or the server's status. URLs, paths and credentials are never shown.
- **Test connection** for Nextcloud in the popup checks the saved settings with one read-only request.

### v1.72
- **Shifts can carry your work location.** A new optional **Shift location** setting (popup and Docker dashboard, or `WORK_LOCATION` / `WORK_GEO` for Docker) adds your work address to every timed shift as `LOCATION`. With coordinates, it also adds `GEO` and `X-APPLE-STRUCTURED-LOCATION`, so calendar apps and other planners know where each shift is. Scheduled shifts already on iCloud or Nextcloud get the location on the next sync. Clear the fields to remove it again. Nothing is looked up online.

### v1.71
- **Shifts synced to Nextcloud or iCloud no longer get an alert.** Each event now carries an explicit "no alert" (`ACTION:NONE`, the form Apple Calendar writes itself). Without it, iPhone and Mac Calendar gave every shift the Default Alert Time from Settings. Scheduled shifts get the change on the next sync. Open shifts already on the calendar with no alarm are rewritten once. An open shift with an alert you set yourself is left alone, and one you deleted stays deleted.

### v1.70
- **Calendar errors now say why the server refused an event.** When iCloud or Nextcloud rejects a shift, the error ends with the server's own reason (for example Nextcloud's "Validation error in iCalendar: …") instead of only the HTTP code.

### v1.69
- **Fixed Nextcloud refusing every shift (HTTP 415).** Each event sent over CalDAV included `METHOD:PUBLISH`, which CalDAV servers built on Sabre (Nextcloud) reject: "A calendar object on a CalDAV server MUST NOT have a METHOD property." It's removed from events sent to iCloud and Nextcloud. The downloadable .ics file keeps it.
- **Fixed every sync stopping with "Sync already in progress" after a Clear & Re-import.** The iCloud and Nextcloud clear steps never turned off the running flag, so later syncs, automatic ones too, refused to start and the popup kept showing the last step. The flag is now cleared whether the step works or fails.
- **Fixed the next sync stopping with "Sync cancelled"** after Cancel was pressed while nothing was running. Each sync now starts with that flag cleared.
- **Clear & Re-import now saves its errors**, so the popup shows "Last sync failed: …" when you open it again, the same as a normal sync.

### v1.68
- **Fixed Nextcloud sync failing on every run after a calendar was copied or imported.** Events are now matched by the UID inside them, not by filename. A copied calendar keeps the extension's UIDs under new filenames, and Nextcloud refused each write to `<uid>.ics` as a duplicate UID (HTTP 400). Existing events are now updated where they are, and stale future ones are removed. The same applies to iCloud.
- **Calendar sync failures are no longer reported as success.** If iCloud or Nextcloud fails, the popup shows "Last sync failed: …", and automatic runs send a notification. Before this, only a manual export showed the error.

### v1.67
- **Added Nextcloud / CalDAV sync target** alongside iCloud (Chrome, Firefox and Docker). Uses an app password, discovers the calendar home via `/remote.php/dav/`, and keeps its own open-shift tracking so it never interferes with iCloud state.
- The CalDAV code is now a generic client; iCloud is a thin wrapper around it with unchanged behavior.
- Server URL access is requested as an optional host permission when you save the Nextcloud settings.

### v1.66
- **Fixed shift times exported in the wrong timezone** — ICS events are now
  written as UTC instants (`Z` times) instead of floating local time, so
  exports are correct regardless of the device's or Docker container's
  timezone (e.g. while traveling). All-day events use the UTC calendar date.
- Docker image now builds from the Chrome extension directory directly —
  removed the stale duplicated `extension/` copy (it was missing the v1.6x
  sign-up-slot and Outlook calendar fixes).

### v1.65
- Availability sign-up slots now appear as all-day events titled `Avl HHMM` (e.g. `Avl 1430`) matching the compact shift-code style

### v1.64
- Fixed sign-up detection — now queries `shiftrequests` per team (the correct Teams endpoint) and matches `requestType: "Open"` entries by their `shiftId` field against open shift IDs, correctly detecting which availability slots the user has signed up for

### v1.63
- Fixed sign-up detection — pagination now runs first so tenantId can be extracted directly from open shift objects, then sign-up requests are fetched with the correct ID

### v1.62
- Fixed tenant ID detection — now reads from Teams API response and intercepted request URLs, with JWT decode as fallback (fixes sign-up requests not being fetched)

### v1.61
- Fixed sign-up requests not being detected — tenant ID is now read directly from captured request URLs instead of relying on JWT decoding

### v1.60
- Renamed toggle to "Sync sign-ups to Open Time Signup calendar" to make it clear sign-ups go to a separate calendar

### v1.59
- Availability sign-up slots now sync to a separate **"Open Time Signup"** iCloud calendar instead of "Work Shifts"

### v1.58
- Added "Sync sign-ups to Open Time Signup calendar" toggle (default off) — syncs availability slots you've signed up for to a separate iCloud calendar
- Changed "Include open shifts" toggle to default off (was previously on by default)

### v1.57
- Availability sign-up slots you've signed up for now appear on your calendar with a "Signed Up: [shift]" prefix — previously all bare time-code open shifts were filtered out regardless of sign-up status

### v1.56
- Fixed future shifts missing from ICS/iCloud — API responses are paginated via `nextLink`; previous code only read the first page (which was full of availability sign-up shifts), so scheduled shifts on page 2+ were silently dropped

### v1.55
- Exclude availability sign-up open shifts (titles that are bare time codes like "1430 DX" or "0015 DX/DXC") — real posted open shifts with position prefixes like "P2 1245" are still included

### v1.54
- Added open shift debug data panel in popup (▸ Open shift debug data) to inspect raw API fields after sync — needed to identify how new availability sign-up shifts differ from regular open shifts

### v1.53
- Fixed "Download ICS" button throwing `TypeError: Cannot read properties of undefined (reading 'download')` — `chrome.downloads` is not available in offscreen documents; switched to anchor-click on blob URL

### v1.52
- Fixed Firefox cancel sync button causing popup to close
- Fixed Outlook calendar auto-focus unfocusing the Work Shifts calendar itself
- Fixed Chrome/Docker iCloud upload rate limiting (added missing delays)
- Improved error logging in background scripts for better debugging
- Error messages no longer persist across browser restarts (stale errors auto-clear)
- Fixed potential crash when stored history data is corrupted (now validates and resets gracefully)
- Improved "No teams found" error to suggest checking if schedule is set up in Teams
- General stability improvements

### v1.26
- Added TDO (Time off) support: TDO blocks are now exported as all-day calendar events with any notes included in the description
- Fixed shift notes containing newlines (e.g. traded shifts with multi-line trade notes) being silently dropped due to regex not matching across line breaks — notes now appear in the event description
- Regex hardened to handle overnight shifts where Teams includes a weekday prefix before the end date, and non-standard theme names

### v1.25.6
- Fixed sync failure when Shifts is not pinned to the left sidebar: flyout now waits up to 2s for the menu to render, uses broader item matching, and reports a clear error instead of silently timing out
- Navigation errors (sidebar not found, Shifts not in menu) now surface immediately with a descriptive message

### v1.25.5
- Added 90-second watchdog: if no progress is made for 90 seconds the sync is automatically cancelled and an error is reported, preventing silent hangs

### v1.25.4
- Fixed sync failure after "Almost there!" Continue click: wait for Teams sidebar to become interactive before re-navigating to Shifts (prevents clicking into an unresponsive page after the post-auth reload)

### v1.25.3
- Increased per-week stability threshold from 1.2s to 2s so shifts finish rendering before moving to the next week

### v1.25.2
- Chrome: port iCloud putEvent retry logic (was Firefox-only)

### v1.25.1
- Replace fixed 500ms per-week pause with a smart wait (up to 1500ms) that exits as soon as shift cards appear

### v1.25
- Increased week-load timeouts: shifts-stable wait raised to 10s max, week-change wait to 8s (both still exit early as soon as content is ready)

### v1.24.6 (Firefox)
- Fixed iCloud upload hanging mid-way by making the background page persistent (Firefox was suspending it during long syncs, pausing all fetches and timeouts)

### v1.24.5 (Firefox)
- Close the Teams scrape window immediately after scraping, before iCloud/Outlook sync runs
- Increased iCloud upload delay to 500ms to further reduce rate-limit stalls

### v1.24.4
- Fixed wrong "more apps" button being clicked (was selecting chat's "..." instead of the left sidebar one), causing "Timed out waiting for Shifts iframe"

### v1.24.3
- Firefox: add 250ms delay between iCloud uploads to prevent rate-limit stalls mid-upload

### v1.24.3 (Chrome) / v1.24.2 (Firefox)
- Firefox: retry iCloud uploads up to 3 times on stall/timeout to fix hang mid-upload
- Firefox: increased popup width by 5% to reduce scrollbars

### v1.24.3 (Chrome)
- Close the Teams tab opened for scraping after sync completes

### v1.24.1 (Firefox) / v1.24.2 (Chrome)
- Chrome: reduced post-Continue pause to 2500ms

### v1.24.1 (Firefox) / v1.23.1 (Chrome)
- Fixed sync getting stuck after clicking Continue on the "Almost there!" dialog (added delay to let Teams finish its post-auth reload before re-navigating)

### v1.24 (Firefox) / v1.23 (Chrome)
- Auto-dismiss Teams "Almost there!" permissions dialog when opening Shifts
- Fixed sync failure when Teams reloads the page after accepting the permissions dialog

### v1.22 / v1.22.1 (Firefox)
- Fixed long status messages causing horizontal scrollbar in popup
- Firefox: fixed double-scrape when sync was triggered concurrently

### v1.21
- Firefox: fixed ICS download blocked by browser security (switched to blob URL)

### v1.20
- Chrome: fixed Outlook import window minimizing macOS windows (now opens as background tab)

### v1.19
- iCloud app password now persists between extension updates
- Chrome: fixed ICS download (was blocked by MV3 service worker restrictions)
- Chrome: fixed "stuck on Opening Teams" when Teams was already open
- Firefox: fixed week X of XX progress during scraping
- Firefox: sync now runs in a background window
- Show last sync error in popup if previous sync failed
- Update banner in popup when a newer version is available

### v1.17
- Open shift 8-hour gap filter is now always applied (no longer optional)
- Added calendar icon
- Firefox: fixed stale sync state on browser restart

### v1.16
- Added cancel sync button
- Fixed progress bar during iCloud upload phase
- Fixed "removing old shifts" step getting stuck
- Fixed sync button stuck disabled after Chrome restart mid-sync

### v1.15
- Added progress bar with step labels
- Fixed midnight-crossing open shifts (e.g. "Apr 28, 12:30 AM" end times)
- Fixed UID collision between open shifts and scheduled shifts with same start time
- Added iCloud open shift tracking to prevent re-upload issues
