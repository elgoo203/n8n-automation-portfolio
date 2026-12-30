# Uptime Monitor

Checks services every 5 minutes, incident alert after 2 consecutive failures, recovery downtime, daily report, owner-only /status.

## Stack

- n8n (self-hosted) workflow JSON in this folder
- Telegram Bot API
- Google Sheets via Google Apps Script (`apps-script.gs`, when present)

## Setup

1. Import the workflow JSON into your n8n.
2. Create your own Telegram bot with BotFather and add its token as an n8n Telegram credential (replace `YOUR_CREDENTIAL_ID`).
3. Replace placeholders: `YOUR_TELEGRAM_CHAT_ID`, `YOUR_GOOGLE_SHEET_ID`, `YOUR_DEPLOYMENT_ID`, `YOUR_MONITOR_KEY`, `YOUR_WEBHOOK_ID`.
4. Deploy the Apps Script as a web app (Execute as: Me, Access: Anyone) and put its URL in the workflow.

> No real tokens, keys, chat IDs, or sheet IDs are included in this repo.
