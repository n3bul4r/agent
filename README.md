# LEM Accountability

Production-ready accountability and finance platform with desktop Electron support, browser/mobile access, and optional Supabase cloud sync. It is designed as a shareable multi-user product: each person signs in with a private account, completes onboarding, and uses the app across desktop and phone with isolated personal data.

## Stack

- Electron + React + TypeScript
- Vite
- SQLite via `better-sqlite3`
- Supabase-compatible cloud mode via REST + Auth
- TailwindCSS
- Recharts
- Zustand
- Framer Motion
- Electron Builder

## What it includes

- Daily expense logging with date, amount, category, note, payment method, necessary/unnecessary flag, recurring flag, and tags
- Daily accountability review with discipline score and end-of-day notes
- Dashboard with monthly totals, savings, ratios, warnings, and accountability score
- Multi-user authentication in cloud mode with signup/login/logout
- Phone-friendly browser/PWA access with the same React app
- Daily, weekly, monthly, and long-term charts
- Expense and income history with edit/delete
- Reports with CSV export, PDF export, and printable view
- Settings for salary, rent, goals, categories, recurring transactions, theme, backup/export/import, and financial-history reset
- Bank statement PDF import with preview, deduplication, classification, and full replacement mode in both local and cloud account workflows
- Portfolio page for tracking cash, assets, objects, and estimated values

## V2 upgrade highlights

- Live local clock in the UI
- Automatic midnight date rollover for all "today" views
- Predictive end-of-month projections and burn-rate guidance
- Alerts and deterministic behavioral insights
- Streaks, achievements, waste tracking, and stronger discipline scoring
- Calendar heatmap with spend / discipline / waste modes
- Money leak analyzer
- Scenario simulator
- Dashboard widget visibility preferences
- Recurring cost detection suggestions
- Portfolio page for asset and object valuation
- BrowserRouter on web, HashRouter in Electron
- Service worker + web manifest for installable PWA behavior

## Project structure

```text
electron/
  main.ts            Electron app window, IPC handlers, export/backup flows
  preload.ts         Safe preload bridge
  db.ts              SQLite schema, migrations, import commit flow, CRUD methods
  import/            PDF statement parsing, normalization, dedupe, categorization
shared/
  defaults.ts        Generic onboarding defaults
  types.ts           Shared app-wide types
supabase/
  schema.sql         Cloud PostgreSQL / Supabase schema + RLS policies
src/
  App.tsx            Main app shell and routing
  main.tsx           React entry
  components/ui/     Reusable cards, dialogs, tables, editors
  features/
    auth/            Signup / login experience
    dashboard/       KPI dashboard
    daily/           Daily expense + accountability page
    expenses/        Expense history and editing
    income/          Income tracking
    analytics/       Long-range charts
    import/          Bank statement import review + confirmation
    portfolio/       Asset and object valuation tracking
    reports/         CSV/PDF/print reporting
    settings/        Profile, goals, categories, recurring transactions
  lib/
    cloud/           Supabase auth + data client
    data-client.ts   Chooses cloud or local data source
    platform.ts      Electron vs web/runtime feature detection
    metrics.ts       Finance calculations and chart datasets
    format.ts        Currency/date formatting helpers
  store/
    useAuthStore.ts  Session/auth state in cloud mode
  store/
    useFinanceStore.ts  Zustand app state
  styles/
    globals.css      Theme tokens and shared styling
public/
  manifest.webmanifest
  sw.js
release/
  Windows installer and unpacked app output after packaging
```

## Cloud mode setup

1. Create a Supabase project.
2. Run [schema.sql](C:/Users/lmeck/Desktop/AGENT/supabase/schema.sql) in the Supabase SQL editor.
   - If your Supabase project already existed before the synced accent-theme update, also run:

```sql
alter table public.profiles
add column if not exists "accentTheme" text not null default 'violet';
```

3. Copy [.env.example](C:/Users/lmeck/Desktop/AGENT/.env.example) to `.env` and fill in:

```powershell
VITE_SUPABASE_URL=https://your-project.supabase.co
VITE_SUPABASE_ANON_KEY=your-anon-key
VITE_WINDOWS_INSTALLER_URL=https://your-domain.com/downloads/LEM%20Accountability%20Setup%201.0.0.exe
```

4. Start the app normally. When these env vars are present:
   - authentication is enabled
   - cloud sync becomes the source of truth
   - the same account works on desktop and phone
   - per-user row-level security isolates private data

Without these env vars, the app falls back to the existing local desktop mode.

## Run locally

1. Install Node.js 22+.
2. Install dependencies:

```powershell
npm install
```

3. Start the desktop app in development mode:

```powershell
npm run dev
```

For web/mobile development, the same Vite app can be opened in a browser once `npm run dev` is running.

## Build production app

Compile renderer + Electron:

```powershell
npm run build
```

Generate the Windows installer `.exe`:

```powershell
npm run dist
```

Installer output:

- `release/LEM Accountability Setup 1.0.0.exe`

## Deploy the web app

- The renderer is a standard Vite build output in `dist/`.
- Deploy `dist/` to any static host such as Vercel, Netlify, Cloudflare Pages, or Supabase Hosting.
- Add the same Supabase environment variables to your host so browser sessions can authenticate and load private data.
- Optionally add `VITE_WINDOWS_INSTALLER_URL` so the login page and account/settings experience can surface a direct `Download for Windows` installer CTA.
- The app includes a web manifest and service worker registration for installable PWA behavior.

## iPhone app path with Capacitor

The codebase is now prepared for a proper iOS wrapper using Capacitor, so you can turn the same React app into a real iPhone app without rebuilding the product from scratch.

1. Install dependencies:

```powershell
npm install
```

2. Build the mobile web bundle:

```powershell
npm run build:mobile
```

3. Add the iOS platform once:

```powershell
npm run ios:add
```

4. Sync the latest web app into the native iOS shell:

```powershell
npm run ios:sync
```

5. Open the iOS project in Xcode:

```powershell
npm run ios:open
```

Notes:
- You need a Mac with Xcode to build and submit the iPhone app.
- The Capacitor config lives in [capacitor.config.ts](C:/Users/lmeck/Desktop/AGENT/capacitor.config.ts).
- The app now detects native Capacitor runtime and avoids browser-only install prompts/service worker behavior there.
- For password reset and auth redirects, keep your Supabase URL configuration aligned with your public site URL first. A deeper native deep-link flow can be added next if you want email recovery to jump straight back into the native shell.

## Edit salary, rent, goals, and recurring transactions later

- Open the `Settings` page in the sidebar.
- Update the planning salary baseline, rent, baseline expenses, daily target, and monthly savings target in `Profile settings`.
- Update weekly spending and accountability targets in `Goals & backups`.
- Manage repeating salary/rent or other monthly entries in `Recurring transactions`.
- Add or remove budget categories and monthly limits in `Categories`.
- For actual monthly pay, log the real amount you received on the `Income` page using the manual `Salary` entry flow.

## Fresh start from today

- Open `Settings`.
- Click `Fresh start from today`.
- This clears:
  - expenses
  - incomes
  - imported statement history
  - reviews
  - recurring items
  - achievements
  - recurring detections
  - portfolio assets
- It keeps:
  - profile identity fields
  - theme
  - categories
  - dashboard preferences
- It also resets salary/rent/baseline/targets to `0` so you can start entering them manually from the current day forward.

## Portfolio tracking

- Open the `Portfolio` page from the sidebar.
- Add money, savings, devices, watches, furniture, or any object you want tracked by value.
- Each asset stores:
  - name
  - category
  - quantity
  - value per unit
  - optional acquisition date
  - notes

## Import bank statement PDFs

- Open the `Import` page from the sidebar.
- In local desktop mode, imports write into the local SQLite history.
- In cloud mode, imports are parsed in the app and then committed into the signed-in user's Supabase-backed account.
- Click `Choose PDFs` and select one or more monthly bank statement files.
- Leave the default mode on `Replace existing financial data` if you want to wipe old test/demo transaction history and use the imported statements as the new source of truth.
- Click `Review import` to see:
  - files selected
  - detected statement periods
  - parsed transaction counts
  - duplicates
  - parse issues
  - normalized transaction previews
- Click `Commit import` to write the batch into SQLite.

In cloud mode, `Commit import` writes the batch into the authenticated user's cloud data instead of the local desktop database.

## Replacement mode and deduplication

- `Replace existing financial data` clears transactional history only:
  - expenses
  - incomes
  - imported bank transactions
  - daily/monthly review history
  - recurring detections
  - import logs/batches
- It keeps:
  - profile
  - categories
  - goals
  - theme/settings
  - dashboard layout preferences
- Deduplication is fingerprint-based and uses transaction date, value date, normalized description, signed amount, balance, and source account where available.
- Overlapping statement rows and repeated statement imports are skipped safely.
- In cloud mode, replacement and deduplication operate only inside the signed-in user's private dataset.

## Where imported data appears

- Imported bank rows are stored in dedicated import tables for audit/review.
- Spending/income rows are also mapped into the existing expense/income tables so the current dashboard, daily page, analytics, reports, and charts immediately refresh from the imported history.
- Manual entries still work after import and continue alongside the imported baseline.

## Authentication and privacy

- Cloud mode adds signup, login, logout, and persisted session handling.
- All primary data tables include `user_id`.
- [schema.sql](C:/Users/lmeck/Desktop/AGENT/supabase/schema.sql) enables row-level security and per-user policies for:
  - profiles
  - goals
  - dashboard preferences
  - categories
  - expenses
  - incomes
  - reviews
  - recurring items
  - imports
  - portfolio assets

## Desktop + phone behavior

- Electron remains available for desktop packaging and native file/backup workflows.
- The browser build uses the same React app and becomes phone-friendly through the responsive layout and PWA shell.
- Live clock and automatic day rollover continue to work in both desktop and web contexts.

## Persistence and data

- In local desktop mode, data is stored in a SQLite database under Electron `userData`.
- In cloud mode, authenticated users read and write their own data through Supabase-backed tables protected by row-level security.
- New accounts start with generic empty onboarding values instead of any hardcoded personal profile.
- The app no longer auto-seeds fake transaction history. Legacy seeded demo transactions are cleared on upgrade if they are still present.

## Notes

- The packaged installer built successfully in this workspace.
- Current packaged output is available in `release/`.
