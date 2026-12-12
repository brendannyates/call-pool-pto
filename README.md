# Call Pool PTO

Excel task-pane add-in for the provider Call Pool workbook. It logs provider time off on the **PTO** tab, shows who is out in each call pool for a coverage week (Saturday to Friday), flags on-call providers who are also out, fills **Dashboard › Covering** with live formulas, and drafts the weekly on-call email for each pool.

The hosted files hold no PHI and no provider data. Everything is read from and written to the open workbook.

## What it does

- **This week**: one card per call pool with the on-call provider (from `Tbl_Yr_Assignments`) and everyone out that week, with PTO, ½ day PTO, call out and leave dates. A provider on call who is also out is flagged, so you can add an override.
- **Log time off**: pick a provider, a type (PTO, ½ day PTO, Leave, Call out, Clear) and dates. The preview lists the days it will mark. It skips weekends unless you untick *Weekdays only*. It never overwrites holidays (H) or days off (O, OFF), and it warns if the provider is on call that week. It writes the PTO tab's own codes: `P`, `1/2 Day P`, `L`, `C`.
- **Import**: choose the HR time-off export (CSV, one row per request: Clinician, PTO start/end date, Request hours, Approval / cancellation status, Submitted at). The file is read in the pane only. Approved requests become `P` on weekdays, or `1/2 Day P` when under 6 hours a day. Canceled requests clear their `P` days unless an approved request covers the same day. H, O/OFF, L and C are never overwritten. Names match on full name (titles ignored), then last name plus a matching first name (Matt/Matthew), then the Email Contacts email. Last name alone never matches. People not on the PTO tab are listed and skipped. The preview shows what changes before **Update PTO tab** writes anything.
- **Coverage flags** (This week, Log preview, Import), weekdays from today on:
  - *On call but out*: the provider on call (Dashboard overrides included) has time off.
  - *Over the pool limit*: more providers out in a pool than its limit. It names the requests submitted last that push the pool over the limit.
  - *Additional support needed*: one provider would cover more than the cover limit (default 2). The on-call provider covers everyone out. On their day out or day off, their buddy (Provider Database) covers.
  - *No one covering*: the on-call provider is out or off and their buddy is out, or there's no buddy.
- **Setup › Coverage limits**: per call pool, a Flag toggle and *Most out at once* (default on, 2), plus the cover limit. Saved in the workbook's add-in settings (`cpLimits`), so everyone using the workbook shares them.
- **Coverage weeks** are read from the Settings sheet by header: a *Week Start Date* column (Mondays) and a *Coverage Week* column, with headers in the same row. The installed formulas point at those ranges. The old `Wk_Start_Date` / `Cov_Wk_Range` tables are only a fallback.
- **Setup › Install formulas** (also **Send to Dashboard**):
  - PTO tab: unhides columns B:C, which were empty and hidden (Jan–Jul 2026, no dates), and adds a **PTO** and a **Leave** column next to every name for the Dashboard week. `B2 = Dashboard!$B$3`. It moves the January header to D1, adds light pink and green highlights, and freezes A1:C2.
  - Dashboard: `D7:D14` (Covering) reads those two columns for each pool, for example `Dr. A PTO 10/26 to 10/30 & NP B Leave 10/26 to 10/30`. The on-call provider shows with `⚠ ON CALL:` when out.
  - Typed Covering notes it replaces are copied into the workbook's add-in settings (`cpCoveringBackup`).
  - Safe to run again.

- **Email**: the weekly on-call email (On-Call Guide, "Notifying Providers"), one card per call pool for the selected week.
  - Body is the **Email Template** sheet's text. The add-in drops the "Please Copy…" and "Paste Special" instructions, adds the week's dates after "Saturday through Friday:", and puts the list of covered providers and their dates where the Shifts screenshot used to go (for example `NP B: Leave Mon 11/16 to Fri 11/20`). Weekend days aren't listed.
  - Buddy line from **Provider Database**: `Your buddy, X, covers Fri 11/20 (your day off)`. It covers the on-call provider's *Day(s) Buddy Covers* (or *Weekday(s) Off*) and any day the on-call provider is out, and only appears on days someone needs coverage.
  - To: the on-call provider. CC: their buddy, their clinic, each provider being covered, those providers' Practice Leads and clinics, and the pool's RMD, RVP and RDNP. Addresses come from the **Email Contacts** sheet (table `Tbl_CP_Contacts`: Role | Name | Clinic | Call Pool | Email), which Setup creates and fills with a row per provider, clinic, Practice Lead and regional role. Missing addresses are listed on each card.
  - **Open draft** opens Outlook on the web (or the Outlook app via mailto) with To, CC, subject and a plain-text body. **Copy email** copies the formatted version. Nothing is sent by the add-in.
  - **Mark sent** writes `Yes 11.13.26` in Dashboard › Email Sent (Dashboard week only).
  - On call for the Dashboard week comes from Dashboard column C, so overrides are included.

## Name screen, toolbar, full screen and Dev Update bell

On open, a loading screen ticks off each read. Then, if nobody has picked a name on this computer today, the pane asks "Enter your name". The list of names is kept in the workbook's add-in settings (`cpUsers`), so no sheet is added; today's pick is kept in this computer's browser storage, per workbook. **Switch user** at the top changes it; Setup lists the names and can remove one.

Top right: refresh (reads the workbook again), full screen and light/dark (`shell.js`, `shell.css`, the same files as Confirmations and Kinnect Relay; keep them identical). Light/dark is remembered on this computer; until someone picks, it follows the computer's setting.

Full screen floats over the Excel page (an in-page dialog, not a new window), with the tabs in a rail on the left and the pools in columns. It never touches the workbook itself: every read and save goes through the pane, so keep the pane open. **Open Dashboard** and **Open PTO tab** go there and close full screen.

The Dev Update bell (`dev-updates.js`, `.css`, `.json`, shared with the IVK Tracker) lives only in full screen, right of the name at the top left. A red dot means something new; a click opens the history. Nothing pops up on its own. Add an entry to the top of `dev-updates.json` with each release.

## Protected sheets

The PTO and Dashboard sheets are password-protected. When a save needs them, the pane asks for the sheet password, unprotects, writes, then protects again with the same options. The password is kept only in memory: for one save, or until the pane closes if you tick *Remember*. It is never stored or sent. In full screen the prompt is full screen's own; the password goes to the pane with that one save, in memory, and *Remember* lasts until full screen closes. It is never put in the dialog's address or in browser storage.

## Formulas

`core.js` (`FORMULAS`) holds the exact formulas; Setup shows them with Copy buttons. They need Excel 365 (LET, LAMBDA, XLOOKUP, HSTACK; the workbook already uses these). They were checked in desktop Excel against the add-in's own logic on 7 weeks of a real copy (623 matching cells).

## Files

`core.js` rules (node tests in `tests/`), `excel.js` workbook I/O, `app.js` pane UI, `style.css` MHS add-in tokens, `shell.js` / `shell.css` toolbar, light/dark and full screen, `manifest.xml` (ExcelApi 1.13).

```
npm run check
npm test
```
