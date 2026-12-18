# Jobo (Job Clock)

A job and billing timer for the Spotify Car Thing running [bridgething](https://bridgething.com), by Layson Studio.

- `apps/jobclock` is the on-device webapp: pick a job, pick a task, and the clock runs while the timer is on screen.
- `sheet/Code.gs` is the Google Apps Script that receives logged time into a Google Sheet.

Pushing to `main` builds the app and publishes a bridgething app catalog to GitHub Pages at
`https://luckycatalog.github.io/jobclock/catalog.v1.json`. Add that URL as a source in the bridgething companion app to install.
