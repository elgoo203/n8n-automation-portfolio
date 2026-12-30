# Youssef Mohamed — AI Automation Projects

11 automation systems built with **n8n**, **Telegram bots**, **Google Sheets / Apps Script**, and public APIs. Each project folder contains the sanitized n8n workflow JSON, the Apps Script code (when used), and setup notes.

Portfolio: https://youssef-automation.pages.dev/  
LinkedIn: https://www.linkedin.com/in/youssef-mohamed-467b72366/  
CV: [Youssef_Mohamed_CV.pdf](Youssef_Mohamed_CV.pdf)

| # | Project | Demo | What it does |
|---|---|---|---|
| 1 | [Forge — Smart Assistant](projects/01-forge-social-ai/) | [Try bot](https://t.me/youssef_forge_ai_bot) | Rule-based smart assistant for automation services: keyword intents, lead capture to Google Sheets, hot-lead alerts, polite off-topic replies. |
| 2 | [Lawhati — Painting Orders](projects/02-lawhati/) | [Try bot](https://t.me/lawhati_orders_bot) | Painting order bot: photo or description orders, sizes/prices, 50% deposit flow, orders recorded in Sheets with owner stats. |
| 3 | [Restaurant Orders](projects/03-restaurant-orders/) | — | Customer order form, menu pricing + delivery fee, cash on delivery, kitchen Telegram alerts, orders recorded in Sheets. |
| 4 | [Uptime Monitor](projects/04-uptime-monitor/) | — | Checks services every 5 minutes, incident alert after 2 consecutive failures, recovery downtime, daily report, owner-only /status. |
| 5 | [Wake Up — Morning Assistant](projects/05-wake-up/) | — | Daily 8am Cairo Telegram brief: weather, prayer times, USD/EUR in EGP, gold, Bitcoin, Hacker News, services status. Free keyless APIs, per-section failure isolation. |
| 6 | [Booking Assistant](projects/06-booking-assistant/) | [Try bot](https://t.me/youssef_booking_bot) | Clinic booking bot: no double-booking, confirmation, reminder 2 hours before, cancellation, Sheets + stats. |
| 7 | [CRM Lead Follow-up](projects/07-crm-followup/) | [Try bot](https://t.me/youssef_crm_bot) | Lead capture with hot/warm/cold classification, follow-ups after 1 and 3 days, reply tracking, owner stats. |
| 8 | [Study Reminder](projects/08-study-reminder/) | [Try bot](https://t.me/youssef_study_bot) | Send an exam in Arabic (e.g. exam + date), it is saved to Sheets and you get a reminder one day before. |
| 9 | [Support Tickets](projects/09-support-tickets/) | [Try bot](https://t.me/youssef_support_tickets_bot) | Support ticket bot: open/track/close tickets, priorities, delayed-reply alerts, owner stats. |
| 10 | [Telegram Store](projects/10-telegram-store/) | [Try bot](https://t.me/youssef_store_orders_bot) | Store bot with catalog, cart/order flow, delivery fee, cash on delivery, orders and sales stats in Sheets. |
| 11 | [Invoices & Expenses](projects/11-invoices-expenses/) | [Try bot](https://t.me/youssef_expenses_bot) | Track expenses/invoices by chat message, categories, monthly report, Sheets storage. |

## Notes

- Workflows are exported from a self-hosted n8n and **sanitized**: no bot tokens, API keys, chat IDs, sheet IDs, or deployment URLs are included. Replace the `YOUR_*` placeholders with your own values.
- Bots reply politely when a customer goes off-topic, never address customers by username, and carry no n8n attribution line.
- Some assistants are intentionally rule-based (keyword/intent matching), not LLM agents — documented honestly per project.
