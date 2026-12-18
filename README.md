# Outreach — Spatial Command

Real-time cold email outreach monitor, on-demand Gmail batch sender, bounce guard, 4-day follow-up tracker, and 24/7 instant phone call meeting alert bridge for `rahanul052@gmail.com`.

## Files
- `index.html` — Mobile-first Apple visionOS Spatial Glass frontend (zero build step, ready for Vercel).
- `assets/backdrop.webp`, `assets/avatar.webp`, `assets/favicon.png`, `assets/apple-touch-icon.png` — Lightweight WebP assets + 3D character favicon.
- `apps-script/Code.gs` — Fast real-time Google Apps Script bridge with 120s Doc caching, bounce detection, `Gemini-Brief` feed, 4-day follow-up counter, live batch sending, and 24/7 instant phone call alerts.
- `vercel.json` — Clean static hosting config.

## Setup

### 1. Deploy Frontend on Vercel
Push this folder to GitHub and import it into Vercel (no build command needed).

### 2. Deploy Live Gmail & Alert Bridge (`apps-script/Code.gs`)
1. Open [script.google.com](https://script.google.com) signed in as `rahanul052@gmail.com` → **New project** → paste `apps-script/Code.gs`.
2. Set `API_SECRET` at the top to your private passphrase.
3. Click **Deploy → New deployment → Web app** (*Execute as: Me*, *Who has access: Anyone*), authorize access, and copy the Web App URL.
4. Paste the URL + `API_SECRET` into the site's **Connect** tab → **Connect & Sync Live**.

### 3. Instant Phone Call When a Client Wants a Meeting (24/7, Even When Laptop Is Off)
1. **Free Real Ringing Phone Call (Recommended — CallMeBot Telegram Voice Call):**
   - Open **Telegram** on your phone → search `@CallMeBot_txtbot` → tap **Start** (send `/start`).
   - Check Telegram **Settings → Privacy & Security → Calls** is set to **Everybody** so CallMeBot can ring you.
   - In `apps-script/Code.gs`, set `TELEGRAM_CALL_USER = '@your_telegram_username'` (or `'+8801XXXXXXXXX'`), then **Save** and **Deploy → Manage deployments → Edit → New version**.
   - In Apps Script left menu → **Triggers (clock icon) → Add Trigger**:
     - Function: `checkMeetingsAndAlert`
     - Event source: **Time-driven** → **Minutes timer** → **Every 5 minutes** → **Save**.
   - Tap **Send Test Call / Alert** in the site's **Connect** tab — your phone will ring and read the alert out loud (plus drop a text copy in Telegram).
2. **Optional Backup Channels in `Code.gs`:**
   - **WhatsApp Text (CallMeBot, free):** Set `WHATSAPP_PHONE` & `CALLMEBOT_API_KEY`.
   - **Urgent Push Alarm (`ntfy.sh`, free):** Set `NTFY_TOPIC`.
   - **SIM / GSM Cellular Call (Twilio, paid):** Set `TWILIO_SID`, `TWILIO_TOKEN`, `TWILIO_FROM`, `TWILIO_TO` (works without internet).
