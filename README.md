# Outreach — Spatial Command (Public BYO-Workspace App)

A fast, mobile-first **Apple visionOS Spatial Glass** cold email outreach command center, live Gmail draft batch sender, bounce guard, 4-day follow-up tracker, and 24/7 instant phone-call meeting alert app.

**100% Private & Multi-User (Zero Backend Server):** Anyone who visits your deployed Vercel URL can connect their **own** Gmail, Google Doc, Portfolio, Booking Link, and Twilio/Telegram phone alerts. Every user's settings stay privately in their own browser (`localStorage`), and their Gmail bridge runs exclusively inside their own Google Apps Script account.

## Features
- **1-Click Personal Script Generator:** Visitors enter their own settings in the **Connect** tab and copy a ready-to-paste `Code.gs` script directly into `script.google.com` (no coding required).
- **Interactive Circular Batch Sender Dial:** Drag or type the exact number of Gmail drafts to send on demand with a live preview & confirmation modal.
- **Meetings & Briefs Feed:** Filters client replies to highlight meeting-ready leads, with 1-tap **Open Gmail**, **Copy Booking**, and **Quick Reply** buttons.
- **24/7 Instant Phone Call Alerts:** Rings your phone via **Twilio** (direct SIM/cellular call) or **Telegram Voice Call** (`@CallMeBot_txtbot`) whenever a client replies asking for a meeting — even when your laptop is off.
- **Installable Mobile App (PWA):** Includes `manifest.json` and 512×512 icon for full-screen **Add to Home Screen** on Android & iOS.

## Deploy Your Own Copy (1 Minute)
1. Push this repository to GitHub.
2. Import into [Vercel](https://vercel.com) (static site, zero build step).
3. Share your live Vercel URL — anyone can open it, try **Demo Mode**, and connect their own Gmail in 2 minutes from the **Connect** tab.
