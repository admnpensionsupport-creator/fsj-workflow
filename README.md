# FSJ Workflow — Pipedrive Sync Automation

Syncs contacts from Google Sheets to Pipedrive with tagging, call timestamp tracking, and automatic email sending.

## Features

1. **Multi-Sheet Sync** — Pulls contacts from 2 Google Sheets in one run
2. **Tag/Label Mapping** — Notes column maps to Pipedrive labels (not interested, vm, do not call, warm leads, send email, etc.)
3. **Call Timestamp Tracking** — Detects calls made in Pipedrive, writes timestamp back to the sheet
4. **Auto-Email** — When Notes = "send email", sends FSJ follow-up email with brochure via Resend
5. **Deduplication** — Matches contacts by email across sheets to avoid duplicates

## Setup

```bash
npm install
cp .env.example .env
# Edit .env with your API keys
```

### Required credentials:
- **Pipedrive API key** — from Pipedrive Settings → Personal preferences → API
- **Google Service Account JSON** — put in `./credentials/google-service-account.json`
- **Resend API key** — from https://resend.com/api-keys (for auto-email feature)

### Share Google Sheets with the service account:
Share both sheets with the service account email as **Editor**.

## Usage

```bash
# One-shot sync
npm run sync

# Cron mode (every 15 min)
npm run sync:cron
```

## How It Works

1. Reads contacts from both Google Sheets (LEADS + CALL BACKS tabs)
2. Creates or updates Pipedrive persons (deduplicates by email)
3. Applies labels based on Notes column value
4. Syncs call-tracking data as pinned notes on Pipedrive persons
5. Checks for completed calls in Pipedrive, writes timestamps back to sheet
6. Sends auto-email when Notes = "send email" (skips if already sent)
7. Writes Pipedrive IDs back to sheets for fast future lookups

## Auto-Email

When a contact's Notes column is set to "send email":
- Sends FSJ branded email with services overview and Calendly booking link
- Attaches the FSJ brochure (services flyer)
- Marks "Sent Email" column as "Yes" (won't re-send)
- Sender: `support.firstservice@expressjanitors.com`

## Tag Mapping

| Sheet Notes Value | Pipedrive Label |
|---|---|
| not interested | Not Interested |
| vm | VM (Voicemail) |
| do not call | Do Not Call |
| not the right person | Not the Right Person |
| warm leads | Warm Leads |
| send email | Send Email |
