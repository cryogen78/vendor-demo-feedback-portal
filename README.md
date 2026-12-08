# Vendor Demo Feedback Portal

![Node.js](https://img.shields.io/badge/Node.js-18%2B-339933?logo=node.js&logoColor=white)
![Express](https://img.shields.io/badge/Express-4.x-000000?logo=express)
![License](https://img.shields.io/badge/License-MIT-blue)
![Status](https://img.shields.io/badge/status-active-brightgreen)

A self-hosted web portal for collecting **structured feedback on vendor product demonstrations** (Loan Origination System, Audit Risk, Core Banking System), then turning the answers into **vendor rankings, heat-maps, PDF and Excel reports**. Built with Node.js and Express. It needs no database: responses are stored in a single JSON file.

![Respondent form](docs/screenshots/01-respondent-form.png)

> Screenshots use fictional sample data ("Demo Vendor A", `example.com` emails). No real respondent data is included in this repository.

## Features

| Area | What it does |
|---|---|
| **Respondent form** | Mandatory details (name, designation, email, branch), then pick a form and a company. Progress chips per company, mandatory-question checks in the browser **and** on the server, auto-saved draft in the browser. |
| **Three forms** | LOS (14 questions), Audit Risk (18), CBS (76 rating and descriptive items, with N/A support). Every form ends with a 1-5 Overall Rating. |
| **Receipts** | After submitting, the respondent downloads their own PDF/Excel copy through a private random token (only its SHA-256 hash is stored). |
| **Admin panel** | Password login, response list, per-response PDF/Excel, all-responses PDF/Excel, delete. |
| **Analytics** | Vendor ranking, question-wise heat-map, rating distribution, same vendor across forms, written comments, branch filter, Excel export, print to PDF. |
| **Reports** | PDF via PDFKit with bundled Noto Sans fonts (English plus Marathi/Hindi Devanagari); Excel via ExcelJS. |
| **Safe storage** | Atomic writes, a cross-process lock file (works with PM2 cluster mode), refusal to overwrite a damaged data file. |

## Screenshots

| Questionnaire | Thank-you and downloads |
|---|---|
| ![Questionnaire](docs/screenshots/02-questionnaire.png) | ![Thank you](docs/screenshots/03-thank-you.png) |
| **Admin login** | **Admin dashboard** |
| ![Admin login](docs/screenshots/04-admin-login.png) | ![Admin dashboard](docs/screenshots/05-admin-dashboard.png) |
| **Analytics: vendor ranking** | **Analytics: heat-map** |
| ![Ranking](docs/screenshots/06-analytics-ranking.png) | ![Heat-map](docs/screenshots/07-analytics-heatmap.png) |

## Tech stack

- **Runtime:** Node.js, **Server:** Express 4
- **Reports:** PDFKit, ExcelJS
- **Front-end:** plain HTML, CSS and vanilla JavaScript (no build step)
- **Storage:** JSON file (`data/feedback-responses.json`)

## Quick start

```bash
git clone https://github.com/cryogen78/vendor-demo-feedback-portal.git
cd vendor-demo-feedback-portal
npm install
npm start
```

Open <http://localhost:3003> (form) and <http://localhost:3003/admin> (admin).

Admin password: set `ADMIN_PASSWORD` before starting, or leave it unset and a random one is generated on first run, printed in the console and saved to `data/admin-password.txt`.

```powershell
# Windows PowerShell
$env:ADMIN_PASSWORD = "YourStrongPassword"; npm start
```
```bash
# macOS / Linux
ADMIN_PASSWORD='YourStrongPassword' npm start
```

## Project structure

```
Feedback-portal/
├── server.js            # Express app: form definitions, validation, storage, auth, API routes
├── analytics.js         # Scoring, vendor ranking, analytics API and Excel export
├── reports.js           # PDF (PDFKit) and Excel (ExcelJS) generation
├── public/
│   ├── index.html       # Respondent form (single page, vanilla JS)
│   └── admin.html       # Admin login and response list
├── views/
│   └── analytics.html   # Admin analytics dashboard (served only to logged-in admins)
├── fonts/               # Noto Sans + Noto Sans Devanagari (SIL OFL)
├── data/                # Created at runtime; git-ignored (responses, password, session key)
└── docs/                # Screenshots and full documentation
```

## How data flows

1. The browser loads form definitions from `GET /api/config`.
2. The respondent's answers are kept in browser memory and in `localStorage` (draft).
3. `POST /api/submit` validates every answer on the server, then appends a record to `data/feedback-responses.json` under a lock, using an atomic write.
4. The server returns a one-time receipt token. Only its hash is stored.
5. The admin reads responses and analytics through cookie-protected `/api/admin/*` routes. Reports are generated on demand from the JSON file.

See the full write-up in [`docs/Feedback-Portal-Documentation.pdf`](docs/Feedback-Portal-Documentation.pdf).

## Main API

| Method | Route | Access | Purpose |
|---|---|---|---|
| GET | `/api/config` | public | Form definitions |
| POST | `/api/submit` | public | Submit a response |
| GET | `/api/receipt/:token/(pdf\|xlsx)` | token | Respondent's own copy |
| POST | `/api/admin/login` / `logout` | admin | Session cookie (8 h) |
| GET | `/api/admin/responses` | admin | List responses |
| DELETE | `/api/admin/responses/:id` | admin | Delete a response |
| GET | `/api/admin/download`, `/download-pdf` | admin | Export all |
| GET | `/api/admin/analytics`, `/analytics.xlsx` | admin | Analytics JSON / Excel |

## Data and privacy

Everything under `data/` is **runtime data** and is excluded by `.gitignore`. Never commit it: it contains respondent names and emails, the admin password and the session-signing key. Back up by copying the `data/` folder.

## Security notes and limitations

- Run it behind HTTPS (for example a reverse proxy) outside a trusted network; the admin cookie is `HttpOnly` and `SameSite=Strict` but is not flagged `Secure`.
- Login attempts are limited to 5 per 15 minutes per IP (in memory; resets on restart).
- JSON-file storage suits hundreds of responses, not heavy concurrent traffic.
- Form definitions live in `server.js`; changing questions means editing code.

## Roadmap ideas

- Move form definitions to JSON/YAML and storage to SQLite
- `Secure` cookie flag and `helmet` headers behind HTTPS
- Automated tests and a Dockerfile

## License

MIT, see [LICENSE](LICENSE).
