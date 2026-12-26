# Taco Timeline

Shared meal planner for two.

- `index.html`, `manifest.webmanifest`: the screen, served by GitHub Pages.
- `server/`: the Google Apps Script data service (Sheet + Calendar). Pushing a change
  here to `main` deploys it automatically (see `.github/workflows/deploy-apps-script.yml`),
  keeping the same web app address.

The workflow needs one repository secret, `CLASPRC_JSON`: the contents of `~/.clasprc.json`
after running `npx @google/clasp@2.4.2 login` with the Google account that owns the script.
