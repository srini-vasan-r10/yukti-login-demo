# YUKTI login demo

Small login + event registration demo. Frontend is one static page. Backend is Google Apps Script writing to a private Google Sheet. Razorpay is wired in TEST mode (order create and signature verify happen in the script, never in the browser).

## How it works
- `index.html` + `config.js`: static page (GitHub Pages).
- `Code.gs`: Web App. The browser calls it with a POST; the Sheet is never public.
- Sheet tabs: Users, Sessions, Registrations, Log.

## Safety
- Passwords are salted, peppered and hashed (2000 SHA-256 rounds). Plain passwords are never stored.
- Session tokens are random; only their hash is stored; they expire in 12 hours.
- 5 wrong logins per email locks it for 15 minutes.
- LockService stops two writes from clashing.
- Amounts come from the server. Delegate ID is minted only after Razorpay signature and payment status both check out.
- Honest limit: fine for a demo or small team logins, not bank-grade. For real volunteer roles use Supabase auth.

## Setup
1. Create a Google Sheet, copy its id from the URL.
2. Open script.google.com, new project, paste `Code.gs`.
3. Project Settings > Script properties: `SHEET_ID`, `PEPPER` (long random text). Optional: `RZP_KEY_ID`, `RZP_KEY_SECRET` (test keys).
4. Deploy > New deployment > Web app > Execute as Me > Anyone. Copy the `/exec` URL into `config.js`.
5. Turn on GitHub Pages for the main branch.

## Limits (Google Apps Script quotas)
30 simultaneous executions per user, 100 emails per day on free Gmail. See https://developers.google.com/apps-script/guides/services/quotas
