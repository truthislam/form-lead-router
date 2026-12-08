# form-lead-router

[![tests](https://github.com/truthislam/form-lead-router/actions/workflows/test.yml/badge.svg)](https://github.com/truthislam/form-lead-router/actions/workflows/test.yml)

**Skills shown:** Cloudflare Workers · ClickUp API · email integration · fault isolation · Vitest

A single Cloudflare Worker that turns a website contact-form submission into a
ClickUp task, with an optional email notification and an optional Outlook
calendar follow-up. Point any form's POST at this Worker — directly, or
through a same-origin proxy on your own site — and it does the rest.

Built to be generic: no client name, list ID, or address is hard-coded
anywhere in the code. Everything is a blank you fill in via environment
variables or Wrangler secrets.

## What it does

1. **Task** — creates a task in a ClickUp list.
2. **Email** — notifies you via [Resend](https://resend.com) (one API key,
   no DNS setup), or Microsoft Graph as an optional upgrade.
3. **Calendar** — optional Outlook follow-up event, via Microsoft Graph.

Each step is independent and fails safely on its own — a broken calendar
integration can never stop a lead from reaching your ClickUp list.

## Why this exists

Most "connect my contact form to my task tracker" wiring is either a no-code
tool you pay per submission for, or a one-off script hard-coded to one
client's list ID and one client's inbox. This is the middle ground: a small,
readable Worker you own, that any ClickUp + (optionally) Microsoft 365 setup
can point at.

## Quickstart

```bash
git clone <this repo>
cd form-lead-router
npm install
cp .dev.vars.example .dev.vars   # MOCK_MODE="1" out of the box — no credentials needed
npm run dev                      # POST a test lead to http://localhost:8787
```

With `MOCK_MODE="1"`, the Worker validates the payload and reports exactly
what it *would* do — no ClickUp or Microsoft calls, no credentials required.
Good for wiring up a new form before any real tokens exist.

```bash
curl -X POST http://localhost:8787 \
  -H "Content-Type: application/json" \
  -d '{"first_name":"Ada","email":"ada@example.com","message":"Interested in your services"}'
```

## Configuration

All blanks live in [`wrangler.toml`](wrangler.toml) (non-secret) and
[`.dev.vars.example`](.dev.vars.example) (the full list, including secrets).

### Tier 1 — ClickUp only (a complete, shippable flow)

| Variable | Secret? | Purpose |
|---|:---:|---|
| `CLICKUP_TOKEN` | ✅ | ClickUp API token (`pk_...`), from *Settings → Apps* |
| `CLICKUP_LIST_ID` | | Numeric ID of the target list (from its URL) |
| `CLICKUP_ASSIGNEE` | | ClickUp user ID — assigning the task is what triggers ClickUp's own notification email to that person |
| `CLICKUP_STATUS` | | Leave empty to use the list's default status |
| `CLICKUP_TAG` | | Leave empty unless the tag already exists in the Space |

### Tier 2 — Microsoft Graph (optional: branded email + calendar)

| Variable | Secret? | Purpose |
|---|:---:|---|
| `MS_TENANT_ID` | | Entra (Azure AD) tenant ID |
| `MS_CLIENT_ID` | | App registration client ID |
| `MS_CLIENT_SECRET` | ✅ | App registration client secret |
| `MS_MAILBOX` | | Mailbox to send from / calendar owner |

One-time setup: **Entra admin center → App registrations → New registration**,
then **API permissions → Microsoft Graph → Application permissions** → add
`Mail.Send` and `Calendars.ReadWrite` → **Grant admin consent**. A half-filled
Microsoft config is treated as "not configured," so a missing value here can
never block the ClickUp step.

### Email via Resend (simpler alternative to Graph)

| Variable | Secret? | Purpose |
|---|:---:|---|
| `RESEND_API_KEY` | ✅ | From resend.com/api-keys (free tier: 100/day) |
| `NOTIFY_TO` | | Where lead notification emails land |
| `RESEND_FROM` | | Verified sender; defaults to Resend's test address |

### Security

| Variable | Secret? | Purpose |
|---|:---:|---|
| `SHARED_SECRET` | ✅ | Recommended. If set, every POST must send it back in the `X-Shared-Secret` header, or the Worker returns 401. Without this, anyone who finds your `*.workers.dev` URL can post tasks into your list. Generate one with `openssl rand -hex 32`. |
| `ALLOWED_ORIGIN` | | CORS origin, e.g. `https://yourdomain.com`. Defaults to `*` — lock this down before launch. |

### Cosmetic

| Variable | Purpose |
|---|---|
| `TASK_TITLE_PREFIX` | Prefix for the ClickUp task name. Default: `"Lead: "` |
| `FALLBACK_CONTACT_MESSAGE` | Shown to the visitor if every integration fails. Default: a generic retry message — set this to your own phone/email. |
| `FOLLOWUP_OFFSET_HOURS` | Hours from now for the calendar follow-up. Default: `24` |

## Deploying

```bash
npx wrangler secret put CLICKUP_TOKEN
npx wrangler secret put SHARED_SECRET      # recommended
# edit wrangler.toml [vars] for the non-secret values, then:
npx wrangler deploy
```

`wrangler deploy` prints your Worker's URL
(`https://form-lead-router.<subdomain>.workers.dev`). `GET` that URL to see a
config report — it tells you which integrations are wired up without ever
echoing a secret value.

### Wiring a form to it

POST JSON or a standard form body with `first_name`, `last_name`, `email`,
`phone`, `business`, `message`. A hidden `website` field is treated as a spam
honeypot — if it's filled in, the submission is silently accepted and
dropped.

If your Worker requires `SHARED_SECRET`, either call it from a server-side
proxy on your own site that attaches the header (recommended — keeps the
secret off the client), or accept that a public form can't keep a header
secret from its own visitors and rely on `ALLOWED_ORIGIN` + the honeypot
instead.

## Testing

```bash
npm test
```

Unit tests cover request parsing, the shared-secret auth gate, honeypot and
validation handling, `MOCK_MODE`, and each integration path with `fetch`
mocked — no live ClickUp/Microsoft/Resend credentials needed to run them.

## How this was built

Built with AI, openly. I'm not a programmer by training; the code was written by Claude (Anthropic's AI)
under my direction. It is the lead router behind a live client site (a Pennsylvania CPA firm), rebuilt here
as a generic version with no client names, IDs or addresses.

## License

MIT
