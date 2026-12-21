# Notes for Claude

Owner writes in Thai; reply in Thai.

## How this project works
- **This repository is public.** Never commit page data (JD text, KPI values, names), e-mail lists, tokens, setup codes, `.clasprc.json` or `.clasp.json`.
- `docs/index.html` is the whole front end, served by GitHub Pages from `main` `/docs`:
  - `#app-src` (type text/plain) holds the app: a single-page JD + KPI app that renders from a JSON state object. It is injected as `<script id="app-js">` only after login.
  - `#jd-data` is empty in the file. After login the shell fetches `getData` and puts the JSON there before starting the app.
  - `#shell-js` / `#shell-css` are the login gate, admin setup, first-time data import, account menu, user management and change password.
- `apps-script/Code.gs` is a JSON API (`doPost`, body = JSON text sent as `text/plain` so there is no CORS preflight). Actions: `status`, `bootstrap`, `login` (no token); `me`, `getVersion`, `getData`, `saveData`, `changePassword`, `listUsers`/`addUser`/`updateUser` (token). `doGet` only links to the Pages URL.
- The app calls the backend through `gasCall()` → `window.__kpiCall` (set by the shell). Saves send `baseVersion`; a stale one gets `conflict` and the page reloads the latest data. Other codes: `not_writer`, `auth` (shell shows the re-login card), `rate_limited`, `invalid_content`.
- Accounts are in the hidden `_users` tab. Passwords are iterated HMAC-SHA256 hashes. Tokens are HMAC-signed (secret in script properties), expire after 7 days, and are revoked by bumping the user's `tokenVer`. The first admin is created with a one-time code printed by `setup()` / `recoveryCode()`.
- The web app runs as the owner with access `ANYONE_ANONYMOUS`. Every data action checks the token itself.

## Deploying
- Push to `main`:
  - `.github/workflows/deploy.yml` runs clasp `push` + `deploy` (secret `CLASPRC_JSON`; the script and deployment IDs are in the workflow).
  - GitHub Pages republishes `docs/`.
- No PRs; commit straight to `main` unless the owner asks otherwise.

## Before pushing
1. Syntax-check both scripts in `docs/index.html` (`#app-src` and `#shell-js`) with `node --check`.
2. Run `node tools/e2e_test.js "$PWD" <out dir> <data.json>`. It must end with `ALL PASSED`.
   - The test runs the real Code.gs in Node against a mock sheet, and the page in Chromium with its API calls routed to it.
   - `data.json` is a page-data backup (admin menu › ดาวน์โหลดข้อมูลสำรอง). Ask the owner for one; never commit it.
3. Check layout at 1903 / 1280 / 1024 / 390 px: no horizontal page scroll, no table cell overflow.

## Style the owner likes
- Warm "ember" glass theme:
  - espresso floating sidebar card (frosted, semi-transparent)
  - light frosted panels over a peach/orange aura
  - burnt-orange accent; status colours green/amber/red kept separate from the accent
  - Anuphan + IBM Plex Sans Thai + IBM Plex Mono
  - light by default with a dark toggle
- Motion follows the owner's animation spec (reveal, count-up, bar grow, press scale, toasts), only inside `prefers-reduced-motion: no-preference`.
