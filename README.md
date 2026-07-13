# 🎓 Coaching Manager — Full-stack Flask app

A professional coaching-institute management system: students by class, monthly billing,
online/offline payments with approval workflow, WhatsApp + Telegram notifications,
Excel export, dashboards with graphs, PWA (installable, works offline), and one-click
deploy to Render.

## Features

- 🔐 Admin login + forgot password (email/telegram reset link)
- 🏫 Classes → each with its own student list
- 👨‍🎓 Complete student profiles (parent, DOB, phone, WhatsApp, address, notes)
- 🔎 Search bar across students / inside a class
- 💳 Bills per month with online / offline payment modes
- 📱 QR code payment page — student uploads screenshot → admin approves
- ✅ On approval: WhatsApp receipt sent + Telegram notification (with image)
- 📊 Dashboards with monthly / class-wise / paid-vs-due graphs & percentages
- 📈 Per-student dashboard with 12-month collection graph
- 📥 Export monthly / yearly Excel filtered by class
- 📲 PWA — install to desktop or phone, works offline, syncs when back online
- 📱 Fully responsive (mobile, tablet, desktop)
- 🐘 PostgreSQL ready (falls back to SQLite locally)

## Quick start (local)

```bash
python -m venv .venv && source .venv/bin/activate   # Windows: .venv\Scripts\activate
pip install -r requirements.txt
cp .env.example .env      # edit as needed — leave DATABASE_URL blank for SQLite
python app.py
```

Open <http://localhost:5000> — login with `admin / admin123` (change in Settings).

## Deploy to Render (one click)

1. Unzip this project and push it to a new GitHub repo.
2. On [Render](https://render.com) → **New +** → **Blueprint** → select your repo.
3. Render reads `render.yaml`, creates:
   - a free PostgreSQL database
   - a web service running `gunicorn app:app`
4. First deploy auto-creates tables and the admin user from env vars.
5. Open your `.onrender.com` URL → login with the admin credentials you set.

### Alternate: manual web service
- Build: `pip install -r requirements.txt`
- Start: `gunicorn app:app`
- Set env: `SECRET_KEY`, `DATABASE_URL` (Render's Postgres connection string),
  `ADMIN_USERNAME`, `ADMIN_PASSWORD`, `ADMIN_EMAIL`.

## Configure notifications

**Telegram** (Settings page): create bot via `@BotFather`, paste token; find your
chat id via `@userinfobot`, paste it. Every bill, submission, approval sends a
message (with screenshot image where relevant).

**WhatsApp** via CallMeBot free API: each student sends the activation message
to CallMeBot from their WhatsApp number to get an API key. Paste the key in
Settings; enter each student's WhatsApp number with country code.

**UPI QR** for online payments: upload your QR image in Settings, add your UPI ID.
Every bill has a public `/bills/<id>/pay-online` link the student can open on their phone.

## Structure

```
app.py              # Flask app + models + routes
templates/          # Jinja templates
static/css/         # Styles
static/sw.js        # Service worker (offline)
static/uploads/     # QR + payment screenshots
render.yaml         # Render blueprint
Procfile            # Gunicorn entry
requirements.txt
```

## Security notes

- Change `admin123` immediately in Settings.
- Set a strong `SECRET_KEY` in prod (Render can auto-generate one).
- All admin endpoints are login-protected. The only public routes are
  `/login`, `/forgot`, `/reset/<token>`, `/bills/<id>/pay-online`, `/receipt/<id>`.
