<div align="center">
  <img src="icon.png" alt="Kura Logo" width="84" height="84" />
  <h1>Kura — Personal Finance PWA</h1>
  <p>Minimalist, zero-backend personal finance tracker powered by your own Google Sheet.</p>

  <p>
    <img src="https://img.shields.io/badge/version-v1.1.0-191919?style=flat-square" alt="Version" />
    <img src="https://img.shields.io/badge/PWA-ready-10B981?style=flat-square" alt="PWA" />
    <img src="https://img.shields.io/badge/Backend-Google%20Sheets%20%2B%20Apps%20Script-0F9D58?style=flat-square" alt="Google Sheets" />
    <img src="https://img.shields.io/badge/UI-Tailwind%20CSS-38BDF8?style=flat-square" alt="Tailwind CSS" />
  </p>
</div>

## ✨ Key Features

- **Prominent Pocket Grid:** Track multiple spending & savings pockets at a glance with color accents, negative-balance alerts, 1-tap transaction filtering, and instant `+` quick-logging.
- **Optimistic UI (Zero-Lag):** Log, edit, delete, transfer, or toggle bills with instant UI updates while syncing seamlessly to Google Sheets in the background.
- **Smart Slip OCR v2:** Client-side Canvas preprocessing + Tesseract.js (`tha+eng`) supporting Thai bank slips (ttb, K PLUS, SCB, Krungthai NEXT, TrueMoney, Dime!) and digital receipts with automatic fee filtering.
- **Data-Driven Pocket Suggestions:** Learns from your own transaction history to suggest the right pocket and asks for confirmation before switching.
- **Universal Sheet Design:** Dynamically adapts to any pocket names, subscriptions, budgets, and goals in your connected Google Sheet.
- **Mobile & Desktop Ready:** Responsive PWA with Dark/Light mode, Privacy Blur, Bilingual UI (TH/EN), desktop hover polish, and tactile mobile press-pop animations.

## 🚀 Quick Start

1. Open the live web app via **GitHub Pages**.
2. Go to **Settings → API Connection** and enter your Google Apps Script `/exec` URL and PIN.
3. On iOS/Android, tap **Share → Add to Home Screen** to install Kura as a standalone app.

## 🛠️ Tech Stack

- **Frontend:** Vanilla JS, Tailwind CSS, Chart.js, Lucide Icons, Tesseract.js (Client-side OCR)
- **Storage & Sync:** Google Sheets + Google Apps Script JSON API
- **Hosting:** GitHub Pages
