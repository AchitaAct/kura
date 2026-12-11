<p align="center">
  <img src="./icon-192.png" width="96" alt="Kura App Icon" />
</p>

<h1 align="center">Kura v3.0.0</h1>

<p align="center">
  A minimalist, fluid personal finance Progressive Web App (PWA) built with glassmorphic design, 17 customizable themes, 4-language support, and dual cloud sync via Firebase and Google Sheets.
</p>

<p align="center">
  <img src="https://img.shields.io/badge/version-3.0.0-10b981?style=flat-square" alt="Version 3.0.0" />
  <img src="https://img.shields.io/badge/PWA-Ready-6366f1?style=flat-square" alt="PWA Ready" />
  <img src="https://img.shields.io/badge/languages-TH%20%7C%20EN%20%7C%20JA%20%7C%20ZH-0ea5e9?style=flat-square" alt="4 Languages" />
  <img src="https://img.shields.io/badge/sync-Firebase%20%2B%20Google%20Sheets-f59e0b?style=flat-square" alt="Cloud Sync" />
</p>

## Highlights

### Fluid Interface & Personalization
- **Fluid Chamber & Grid View**: Interactive Voronoi liquid pockets with smooth drag-and-drop physics, Pocket Action Menu, and instant Grid View switching.
- **17 Custom Themes (Light & Dark)**: Live visual showcase cards, full primary/secondary color overrides, in-app HSL custom color picker, **Saved Favorite Colors** (up to 16), 8 backdrops (including Stardust), glass/solid surface toggle, and an independent Aurora Glow switch.
- **Optical Magnifying Lens & Smooth Motion**: Magnifying droplet navigation across tabs, smooth font size toggle (`Normal | Large`), silent swipe-right back in Settings sub-pages, and a clean fade-out splash screen.
- **4-Language Support**: Full localization in Thai, English, Japanese, and Simplified Chinese (`tabular-nums` formatting without currency symbols) with custom-name protection.

### Complete 6-Tab Finance Workspace
- **Home**: 3D-tilt Hero Balance Card (double-tap to hide), 5-mode **Safe-to-Spend** calculator, editable **Split Income** rules, quick presets, slip scanner, 5-second Undo, and an interactive calendar with monthly bill indicators.
- **Monthly Summary**: Income, Expense, and Transfer breakdowns with donut charts, category trend lines, and monthly bar comparisons.
- **Goals & Portfolio**: Savings goals, category budgets, and investment DCA tracking with cost, value, and gain/loss charts.
- **Bills & Shopping**: Recurring bills & subscriptions, shopping planner (with optional purchase history & pocket deduction), and purchase history log.
- **Debts**: Track both **Owed** and **Receivable** balances with partial payment support.
- **Universal Row-to-Edit**: Tap anywhere on a list row across all modules to edit directly.

### Security, Account & Cloud Sync
- **Zero-Default Pre-Login State**: Starts cleanly at `0.00` before login and clears local cache on sign-out.
- **Flexible Authentication**: Sign in with Google or Email & Password, link/unlink providers (enforcing at least 1 linked account), and dedicated Sign Out.
- **Auto 4-Digit PIN & Privacy**: Persistent 4-digit PIN lock on launch and optional hide-balances-on-startup mode.
- **Google Sheets & Gmail Bill Reminders**: Direct Apps Script URL/PIN setup with Pull/Push sync, JSON/CSV import & export, and automated daily 08:00 Gmail bill reminders reading from `AppConfig`.

## Project Structure

```text
.
├── index.html            # Main Kura v3.0.0 PWA application
├── manifest.json         # PWA manifest configuration
├── sw.js                 # Service Worker for offline caching
├── Code.gs               # Google Apps Script backend (Sheets sync & Gmail reminders)
├── icon-192.png          # PWA app icon (192x192)
├── icon-512.png          # PWA app icon (512x512)
├── apple-touch-icon.png  # iOS home screen icon
└── favicon.png           # Browser favicon
