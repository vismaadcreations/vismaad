# Tests

Made-up data only: never put a real customer, phone number, payment reference or parcel number here (this repository is public).
They need Node and Playwright with Chromium. `APP=` and `GS=` point a test at another index.html or Code.gs.

## Before going live

| The change | Run |
|---|---|
| Only how a page looks or filters | `node tests/run.js --small sales home` (the pages it touches) |
| Money, GST, stock, saving or sync, the Sheet side, or not sure | `node tests/run.js` (everything) |

- The small run is the tests of those pages plus the main ones for bills, payments, stock and sync. It compares the change with the live app and refuses (`COMPLETE RUN NEEDED`) when a changed line may touch money, GST, stock or sync. Add `--looks-only` only after reading every line it names.
- At the end it prints a line such as `Tests: small (sales)` or `Tests: complete`. **Put that line in the commit message, on a line of its own.** The end-of-day run reads it. A commit without it counts as not fully tested.
- `node tests/run.js --day` is the end-of-day run: everything, on the live version, only if the newest change had no complete run.
- While working: `node tests/run.js --only ds_`, or one file: `node tests/test_sync_v778.js` (`ONLY='part of a name'` in most files).

## A test failed

Never run it again and call it passed. The runner does not try again by itself. Files share nothing, so side by side is not a reason to fail. Usual causes when it fails only sometimes:

- The test waits a fixed time where it should wait for the thing itself. Use `waitIdle(page)` after opening (it waits for the first sync to begin and end), `page.waitForFunction(...)` or `waitForSelector` for the rest. The app's first sync starts 1 second after it opens.
- The app itself has a timing fault. Find the cause with the same steps at the same millisecond, and tell the owner before changing the app.

## New test file

Name it `test_<name>_v<version>.js`, print `PASS` or `FAIL` for each check, end with exit code 1 if any failed, and add `<name>` to `tests/groups.js` (the runner does not start otherwise).
