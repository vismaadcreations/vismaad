# Apps Script backend

These files are the Google Apps Script project "Vismaad Creations Backend". Do not paste them by hand any more:
when a change to this folder is merged into main, GitHub puts it live automatically (see
`.github/workflows/deploy-apps-script.yml`). It makes a new version of the existing web-app deployment, so the
app's link stays the same. Files that exist only in Apps Script are left alone.

If the deploy says the Google login expired, sign in again and update the `GAS_REFRESH_TOKEN` secret
(Settings > Secrets and variables > Actions).
