# Tests

Made-up data only: never put a real customer, phone number, payment reference or parcel number here (this repository is public).

Run one: `node tests/test_sync_v778.js`. Run all, four at a time: `ls tests/test_*.js | xargs -P4 -n1 node`.
They need Node and Playwright with Chromium. `APP=` and `GS=` point a test at another index.html or Code.gs.
A payment test that fails while many run together should be run again alone.
