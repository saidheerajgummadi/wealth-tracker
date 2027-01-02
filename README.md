# Dheeraj & Lasya — Wealth Tracker (CorpusIQ)

A GitHub Pages web app for tracking **income, expenses, marriage split & settlement, investments (pre/post-marriage & expandable Indian equities portfolio), loans & repayments, liabilities & FY repayment summaries, customizable categories, and full audit/access logs** — backed by an Excel workbook stored at [`data/wealth-tracker.xlsx`](data/wealth-tracker.xlsx).

When GitHub sync is configured (through the server-side secrets env file or a token saved in this browser), every add, delete, category change, or Excel import in the UI commits an updated `data/wealth-tracker.xlsx` to GitHub using the GitHub REST Contents API. Otherwise edits stay in the browser and can be moved via Download/Import Excel.

## What's Inside

- **10 visible tabs**:
  1. **Overview** — 8 KPI cards, 4 interactive Chart.js charts, Workbook & Data card (`Download Excel`, `Import Excel`, `Open on GitHub`). Focuses on income, expenses, assets and liabilities; marriage expenses stay in the Marriage tab.
  2. **Income** — Log, filter, search, delete, owner/source/month breakdowns.
  3. **Expenses** — Need/Want/Luxury tiers, categories, payment modes, breakdowns.
  4. **Marriage** — Event & expense tracking, interactive Dheeraj ↔ Lasya split calculator (50/50, 100%, custom), live settlement summary showing who owes whom.
  5. **Assets & Investments** — Expandable **Pre-Marriage**, **Post-Marriage** and **Real Estate** rows. Pre/Post expand to **Stocks**, **Mutual Funds**, **PPF** and **EPF** categories; Real Estate expands directly to its properties. Add/edit/delete for every asset, plus expandable funding/loan breakdowns for assets like the 2 BHK flat.
  6. **Loans & Liabilities** — Taken & Given loans, manual liabilities, live total debt (loans taken + liability balances), loan payments, FY repayment summaries (Apr–Mar), stacked Principal vs Interest chart, debt snapshot, add/edit/delete.
  7. **Future Plans** — Planned savings goals with target dates, planned monthly savings / savings start month, and a **Predicted Date** column that forecasts when the remaining budget will be accumulated (compared against the target date) from either the planned monthly pace or the average of recorded savings contributions.
  8. **FIRE** — corpus needed at retirement, monthly SIP needed, and a monthly SWP schedule through the live-till year.
  9. **CorpusIQ** — editable multi-asset **Suggestion Plan** across Mutual Funds, Fixed Deposits, PPF, Gold and REITs. Shows monthly investment by sleeve, suggested MF composition, editable expected CAGRs, optional yearly SIP step-up (enable/disable and set any %; 0% keeps SIP flat), year-by-year FD and PPF rate paths, year-by-year balances with contributions stopping at retirement, and a merged multi-source SWP ledger (pro-rata or waterfall). Fixed Deposits are modelled as annual lump-sum term deposits (3- or 5-year tenure, renewed at stepped-down rates) rather than monthly SIPs: the monthly FD budget is pooled and booked once a year. SIP sizing can match the FIRE tab or solve exactly on the editable sleeve return paths.
  10. **Categories & Lists** — Customize all 9 dropdown lists (synced to the `Categories & Lists` sheet in Excel).
- **Activity & Access** stays in the workbook (`Audit Log` for every add/update/delete/list change/import and `Access Log` for active/ended sessions with 5-min heartbeat & 15-min stale sweep).
- **Excel Workbook (`data/wealth-tracker.xlsx`)**:
  - Stored data sheets have every non-empty cell **AES-GCM encrypted/encoded** (`WTENC1:...`). The app decrypts them transparently on load and commits encrypted workbooks back to GitHub.
  - **`Audit Log` and `Access Log` are not encrypted** and stay readable in the stored workbook.
  - **Download Excel** from the UI exports a **decoded/plaintext workbook** with live Excel `SUM` / `SUMIFS` formulas on `Dashboard`, all ledger sheets, and the `Audit Log` and `Access Log` tabs included.
  - Ledger sheets include separate **`Pre-Marriage Assets`**, **`Post-Marriage Assets`** and **`Real Estate Assets`** tabs (assets are saved to the matching row/tab), plus `Categories & Lists`.
  - Hidden `Entry ID` / `Event ID` columns make conflict merging and replays idempotent.
- **Static hosting or local dev server**: works on GitHub Pages with automatic GitHub sync injected at deploy time from repository secrets, or run `npm run dev` for a small local server that auto-syncs through `data/wealth-tracker.xlsx` and reads the GitHub PAT from a gitignored `.env` file.

## Host on GitHub Pages

1. Create a GitHub repository (e.g. `YOUR_USERNAME/expenses-tracker`) and push this project to the `main` branch:
   ```bash
   git init
   git add .
   git commit -m "Initial commit: Wealth Tracker backed by data/wealth-tracker.xlsx"
   git branch -M main
   git remote add origin https://github.com/YOUR_USERNAME/expenses-tracker.git
   git push -u origin main
   ```
2. In your GitHub repo, go to **Settings → Pages → Build and deployment → Source** and choose **GitHub Actions**.
3. Add repository secrets under **Settings → Secrets and variables → Actions**:
   - `WEALTH_TRACKER_PAT` — fine-grained GitHub token with **Contents: Read and write** on this repository.
   - `WEALTH_TRACKER_REPO` — `owner/repo` (e.g. `saidheerajgummadi/dheeraj-lasya-expense-tracker-agreement`).
   - `WEALTH_TRACKER_BRANCH` — `main` (optional, defaults to `main`).
   - `WEALTH_TRACKER_WORKBOOK_PATH` — `data/wealth-tracker.xlsx` (optional).
   Secret names must not start with `GITHUB_`.
4. The included workflow (`.github/workflows/pages.yml`) automatically deploys `index.html`, `assets/`, and `data/wealth-tracker.xlsx` on every push to `main`, and injects the secret values into `_site/assets/js/runtime-config.js` at deploy time so a new device/browser connects automatically after access-key unlock.

> **Privacy/security note:** If your repository is public, `data/wealth-tracker.xlsx` is publicly readable by anyone. Its data-sheet cells are AES-GCM encrypted at rest, but the decryption key ships in the client app so the browser can load the workbook automatically — this prevents casual cell inspection, not determined access. `Audit Log` and `Access Log` are stored unencrypted by design. The generated runtime config used by static GitHub Pages also embeds the repository token in a public JS file so the browser can sync directly; anyone can read it, so use a fine-grained token limited to this repository's Contents permission and treat it as shareable. For stronger protection, run the app behind the local/server backend (`npm run dev` model) or move GitHub calls server-side. If no `WEALTH_TRACKER_PAT` secret is configured, the deployed site falls back to local/site workbook mode and can still accept a manually entered token.

## Access & sign-in

Access is controlled **only by the access key**. On first visit the app asks for a personal access key — one key for Dheeraj, a different one for Lasya (keys are shared privately; only SHA-256 hashes ship in the app). **Anyone holding a valid access key** can unlock the tracker and view or edit the shared workbook. No GitHub account, email address, or email verification is required.

- Each key identifies the person (name only): entries are stamped with their name and every sign-in is recorded under **Activity & Access**.
- The unlock is **not remembered** — every page load or reload returns to the access-key screen and requires the key again.
- **Lock** (top bar) signs out completely and returns to the access-key screen.
- After unlocking, the app loads `data/wealth-tracker.xlsx` from GitHub when sync is configured, or from the site itself (with a bundled snapshot fallback so it also works via `file://`) otherwise.

## Saving edits back to the Excel workbook

- **Local development with secrets env (`npm run dev`)**: create a gitignored `.env` file in the repo root:
  ```bash
  WEALTH_TRACKER_PAT=github_pat_...
  WEALTH_TRACKER_REPO=owner/repo
  WEALTH_TRACKER_BRANCH=main
  WEALTH_TRACKER_WORKBOOK_PATH=data/wealth-tracker.xlsx
  ```
  Secret names must not start with `GITHUB_` (reserved by GitHub Actions/deployment platforms). Copy `.env.example` as a starting point. The dev server reads the token from `.env` (or `.env.local` / `.env.secrets` / `secrets.env`) and proxies GitHub API calls server-side, so the token stays out of the browser bundle and browser storage. Edits commit to the configured GitHub repo automatically; if no token/repo is configured, edits still write straight to local `data/wealth-tracker.xlsx` on disk.
- **GitHub Pages / static hosting**: the Pages workflow injects repository secrets (`WEALTH_TRACKER_*`) into `_site/assets/js/runtime-config.js` during build, so the deployed site auto-connects to GitHub and syncs on any new device/browser/tab after the access-key unlock. The checked-in `assets/js/runtime-config.js` is only a token-free disabled placeholder. If you run a static build without those secrets, the app falls back to site workbook mode and the manual Connect flow remains available.
- Never commit `.env` or a token to the repository. `_site/` (including generated runtime config) and `.env*` files are gitignored.

GitHub sync accepts any valid token with access to the configured repository — token-owner email checks and the previous two-email allowlist have been removed. All entries are stamped with the signed-in access-key identity in `Updated By` and logged in `Audit Log` and `Access Log`.

## Local Development

```bash
npm install
npm run build:js         # rebuild assets/js/app.bundle.js after JS edits
npm run build:css        # rebuild assets/css/app.css after HTML/JS class changes
npm run dev              # start local server at http://127.0.0.1:4173/ (reads .env if present)
npm test                 # run unit tests
npm run test:e2e         # browser E2E tests
```

### Workbook CLI

```bash
npm run build:workbook                          # create data/wealth-tracker.xlsx only if missing
npm run build:workbook -- --force --import FILE # regenerate from an existing / legacy .xlsx export
```

> By default `build:workbook` never overwrites an existing `data/wealth-tracker.xlsx`.
