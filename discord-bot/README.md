# Secure Discord Record Bot

This bot distributes records from an Excel or CSV-compatible workbook to authorized Discord members. Each record is claimed atomically in SQLite, so it cannot be distributed twice—even after a restart.

## Features

- `!button` posts a private-record request panel.
- `Get Record` assigns one available row and sends its details by DM.
- Role-based access through `AUTHORIZED_ROLE_ID`.
- Admin commands: `!stats`, `!reset`, `!reload`, and `!export-logs`.
- Persistent SQLite status and access logs.
- Reloading updates available records while preserving existing used assignments.
- Personal details are never placed in the public channel or access logs.

## Setup

1. Create a Discord application and bot in the [Discord Developer Portal](https://discord.com/developers/applications).
2. Enable the **Message Content Intent** for the bot.
3. Invite the bot with `View Channel`, `Send Messages`, `Embed Links`, `Attach Files`, and `Read Message History` permissions. The bot also needs permission to send DMs.
4. Copy `.env.example` to `.env`.
5. Set `AUTHORIZED_ROLE_ID` to the role allowed to request records. Set `ADMIN_ROLE_ID` to a separate admin role if desired.
6. Add `data.xlsx` (or a CSV saved as `.csv`) with a header row. The first worksheet is read.
7. Install and run:

```bash
npm install
node index.js
```

The expected columns are `ID / Number`, `Address`, `City`, `Postal Code`, `Full Name`, `Title`, `Phone Number`, `Email`, and `Notes / Comments`. IDs are required; the other fields may be blank.

## Safe operations

- `!reload` is the normal way to apply an updated workbook. It preserves used rows and only updates available rows.
- `!reset` makes every used record available again. This is intentionally admin-only.
- `!export-logs` sends a CSV to the administrator's DM. Logs contain record ID, Discord user ID, timestamp, and action—not personal fields.

Keep `.env`, the SQLite database, and source spreadsheets private. Treat the records as sensitive personal information.