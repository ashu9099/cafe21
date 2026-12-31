# DineFlow QR — Deployment Package

## Quick Setup (GitHub Pages / Cloudflare Pages)
1. Create a Google Sheet for your restaurant.
2. Open **Extensions → Apps Script**, paste the contents of `google_apps_script.gs`, save, and click **Deploy → New deployment → Web app (Execute as: Me, Who has access: Anyone)**.
3. Copy your deployed `/exec` URL and paste it into `config.js` (or download `config.js` from your Owner Dashboard after one-time setup).
4. Upload all files to your repository root (GitHub Pages) or Cloudflare Pages.
