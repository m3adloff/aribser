# Secure Discord Record Bot

Role-gated Discord bot that distributes spreadsheet records exactly once through private messages.

## Run & Operate

- `pnpm --filter @workspace/api-server run dev` — run the API server (port 5000)
- `pnpm run typecheck` — full typecheck across all packages
- `pnpm run build` — typecheck + build all packages
- `pnpm --filter @workspace/api-spec run codegen` — regenerate API hooks and Zod schemas from the OpenAPI spec
- `pnpm --filter @workspace/db run push` — push DB schema changes (dev only)
- Required env: `DATABASE_URL` — Postgres connection string
- `cd discord-bot && npm install && node index.js` — run the Discord bot

## Stack

- pnpm workspaces, Node.js 24, TypeScript 5.9
- API: Express 5
- DB: PostgreSQL + Drizzle ORM
- Validation: Zod (`zod/v4`), `drizzle-zod`
- API codegen: Orval (from OpenAPI spec)
- Build: esbuild (CJS bundle)
- Bot: Node.js CommonJS, discord.js, Node 24 built-in SQLite, and SheetJS

## Where things live

- `discord-bot/index.js` — Discord commands, button interaction, workbook import, and private delivery
- `discord-bot/database.js` — SQLite schema, atomic claims, stats, reset, and access logs
- `discord-bot/README.md` — setup, permissions, environment variables, and operating notes

## Architecture decisions

- Record claims use an immediate SQLite transaction so concurrent button clicks cannot receive the same available row.
- Reloads update only available rows; used assignments remain used and keep their assignment history.
- Personal fields are sent only by DM; access logs contain IDs and actions, not record details.
- SQLite uses Node 24's built-in `node:sqlite` to avoid a native addon build requirement.

## Product

Authorized members can request records from an Excel/CSV-compatible workbook using a Discord button. Administrators can inspect counts, reset assignments, reload available data, and export audit logs.

## User preferences

No additional preferences recorded.

## Gotchas

- The bot requires `DISCORD_TOKEN` and `AUTHORIZED_ROLE_ID`; `ADMIN_ROLE_ID` defaults to the authorized role.
- Discord's Message Content Intent must be enabled for prefix commands.
- Replace the example workbook before running the bot in production.

## Pointers

- See the `pnpm-workspace` skill for workspace structure, TypeScript setup, and package details
