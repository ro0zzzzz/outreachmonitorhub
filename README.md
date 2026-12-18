# Outreach

Minimal, real-time outreach workbench and on-demand Gmail batch sender for `rahanul052@gmail.com`.

## Files
- `index.html` — Static single-file frontend (zero build step, ready for Vercel).
- `apps-script/Code.gs` — Google Apps Script Web App connecting live Gmail drafts, sent counts, inbox replies (with meeting-only filtering), Google Doc `#201+` lead detection, and live batch sending.
- `vercel.json` — Clean static hosting config for Vercel.

## Setup

1. **Deploy Frontend on Vercel**
   - Push this repository to GitHub and import it into Vercel (no build command needed).

2. **Deploy Gmail & Google Doc Bridge**
   - Open [script.google.com](https://script.google.com) signed in as `rahanul052@gmail.com`.
   - Create a **New project** and paste `apps-script/Code.gs`.
   - Replace `API_SECRET` at the top with your own private secret token.
   - Click **Deploy → New deployment → Web app**:
     - **Execute as:** Me (`rahanul052@gmail.com`)
     - **Who has access:** Anyone
   - Authorize Gmail + Google Docs access and copy the Web App URL.

3. **Connect**
   - Open your live Vercel site → **Connect** tab.
   - Paste the Web App URL and `API_SECRET`, then click **Connect & Sync**.
   - From **Queue**, type any number of drafts (or select specific rows) and click **Send Selected** whenever you want to send manually. Scheduled weekday sending (20/day) continues running automatically.
