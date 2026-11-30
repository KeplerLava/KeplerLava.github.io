# Kepler Lava · equity research site

Static site for GitHub Pages. Models run in the browser; `data/prices.json` is refreshed by
`.github/workflows/update-prices.yml` after the ASX and NYSE closes (Yahoo Finance end-of-day).

Setup: push to a public repo named `<username>.github.io`, then Settings → Pages → Deploy from branch `main` / root,
and Actions → "Update prices" → Run workflow once. Settings → Actions → General → Workflow permissions must allow read and write.
