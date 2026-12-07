# MYV Profit Tracker

Node.js Express server running on Hostinger VPS, using Google Sheets as database.

## Setup on VPS

```bash
git clone https://github.com/Nusrath476/myv-profittracker.git /root/myv-tracker
cd /root/myv-tracker
npm install
# Place credentials.json (Google service account) in this folder
pm2 start server.js --name myv-tracker
pm2 save && pm2 startup
```

## Update (pull latest code)

```bash
cd /root/myv-tracker && git pull && pm2 restart myv-tracker
```

## Swap Google Sheet (every 4-5 weeks)

Open `http://YOUR_VPS_IP:3000/db.html` → Swap to New Google Sheet

## WhatsApp reports (Evolution API)

Reports are sent straight to your own Evolution API — no whapi.cloud, no n8n.
Open the **WhatsApp** page and fill in: Evolution API address (e.g. `https://evo-api.myvtrading.cloud`),
instance name, the instance's API token, and the number to send reports to. Then press **Send Test Message**.
The settings are saved on the server in `whatsapp_config.json` (not in git). You can instead set
`EVO_URL`, `EVO_INSTANCE`, `EVO_API_KEY` and `WA_PHONE` as environment variables.

## Files

- `server.js` — Express API server (Google Sheets backend)
- `public/index.html` — Full SPA frontend
- `public/db.html` — Database Manager (connect/swap Google Sheets)
- `package.json` — Dependencies
- `credentials.json` — ⚠️ NOT in git (add manually to VPS)
