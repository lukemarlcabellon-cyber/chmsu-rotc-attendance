# CHMSU ROTC QR Attendance System

Static web frontend for the CHMSU ROTC Unit QR attendance system, hosted on Cloudflare Pages and backed by Google Apps Script + Google Sheets.

## Folder Structure

- `/index.html` — Public Cadet QR ID page (search name, view and save QR ID as JPEG).
- `/scanner/index.html` — Officer QR Scanner page (password-locked, Time In / Time Out, score buttons).
- `/admin/index.html` — Officer Roster Manager (admin key login, add/delete cadets, print QR cards, sync sheet).
- `/apps-script/Code.gs` — Backup copy of the Google Apps Script backend (runs on Google, not executed by Cloudflare).
- `/_headers` — Cloudflare Pages HTTP headers (cache control, security headers, `noindex` for `/scanner` and `/admin`).
- `/robots.txt` — Disallows search engine crawling of `/scanner/`, `/admin/`, and `/apps-script/`.

## Security Notes

- Passwords (`SCAN_PASSWORD`, `ADMIN_KEY`) are stored **only** in Google Apps Script **Project Settings → Script Properties**, never in this repository.
- `/scanner` and `/admin` are marked `noindex, nofollow` and are not linked from the public cadet page.

## Deployment

- **Hosting:** Cloudflare Pages (connected to this GitHub repository)
- **Build command:** *(none / leave blank)*
- **Build output directory:** `/` (or leave blank / `.` for repository root)
- Pushing to the `main` branch automatically triggers a new deployment on Cloudflare.
