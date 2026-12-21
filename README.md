# Google Scripts Email Automation

An outreach automation system built with **Google Apps Script + Google Sheets + Gmail**.

The production private deployment runs this engine across four sender accounts
with a shared lead contract, automated outreach classification/rendering,
recipient-local scheduling, signed unsubscribe, reply/bounce handling, Google
Chat operational alerts and a local control panel API.

> **Documentation scope:** this public repository documents the production
> private implementation as of December 2026. Credentials, lead data, account
> email addresses, spreadsheet/script IDs, deployment IDs, webhook URLs and
> API secrets are intentionally excluded. See [`OUTREACH.md`](OUTREACH.md) for
> the outreach layer reference.

It manages:
- new cold outreach sends (legacy Templates engine and deterministic outreach engine)
- timed follow-ups
- bounced email handling, suppression and grouped alerts
- reply detection, positive-reply triage and Chat alerts
- campaign progression across multiple services
- one-click HMAC-signed unsubscribe
- recipient-local scheduling with daily/hourly/domain caps
- activity logging and dashboard reporting

---

## What this application does

This project automates a multi-step outbound email workflow using Google Sheets
as the control center and Apps Script as the sender/queue worker.

For each lead in the `Leads` sheet, the system can:

1. Validate and verify the recipient email
2. Classify the business (`Outreach.js`) and render a deterministic outreach mail; or
   use the legacy template engine with AI personalization where configured
3. Send **Email 1** as plain text + HTML through the Gmail API
4. Track authoritative Gmail thread IDs
5. Send follow-ups (`FOLLOWUP_1` to `FOLLOWUP_3`) in the same thread
6. Stop sends for leads marked replied / invalid / do-not-contact, suppressed,
   bounced or unsubscribed
7. Detect bounced emails, classify DSNs and update suppression
8. Move no-reply leads to the next service campaign (if configured)
9. Write all actions into `ActivityLog` and expose metrics on `Dashboard`
10. Alert Google Chat for replies, human-review positives, unsubscribes,
    quota trips, render failures, daily cap, bounce summaries and daily digest

Main orchestration entrypoint:
- `runAutomation()` in `EmailEngine.js`

Execution flow inside `runAutomation()`:
1. Optional personal-project bootstrap (`personalEnsureSetup_()` when present)
2. Load config, reset caches/budgets, enforce `AUTOMATION_ENABLED` and schedule gate
3. `checkBounces()` — classify DSNs, suppress hard bounces, send grouped/rate alerts
4. `checkReplies()` — detect human replies (skippable via `SKIP_REPLIES_IN_MAIN_RUN`;
   normally run by its own 5-minute trigger)
5. `processFollowUps()` — threaded follow-ups (outreach projects run with `FOLLOWUP_COUNT=0`)
6. `processEmails()` — Email 1 for `NEW` leads. In outreach mode this sorts by
   `Rank`, requires `SendState=scheduled`, enforces the recipient-local window,
   sends the pre-rendered subject/plain/HTML and writes `SendState=sent|failed`.
7. `outreachMaybeSendDailyDigest_()` — once per IST day after `OUTREACH_DIGEST_HOUR`

Every stage boundary checks the 299-second execution self-cap so the script
lock is always released cleanly.

---

## Core architecture (code map)

- `EmailEngine.js`  
  Sending engine, follow-up logic, automation runner, delay handling,
  thread-aware follow-ups, per-run send budget (`MAX_SENDS_PER_RUN`),
  new-lead floor, execution self-cap, suppression gates.

- `HtmlEmailEngine.js`  
  Renders HTML + plain-text emails, component-based layout, theme support,
  MIME construction for Gmail API sends (From/Reply-To and RFC 8058
  `List-Unsubscribe` headers).

- `Templates.js`  
  Template lookup, active variant selection, placeholder expansion
  (including the signed `{{UnsubscribeLink}}`).

- `Leads.js`  
  Canonical lead column map (legacy base A–AO + outreach block AP–BV), lead
  object builder (`buildLeadFromRow`), editable field map, statuses and
  follow-up step mapping, plus the suppression layer (`SuppressionList`
  sheet, `isSuppressed`, `addToSuppressionList`, `ensureLeadsBounceColumns`).

- `Outreach.js`
  Production outreach layer: five editable templates (`OUTREACH_TEMPLATES`)
  and niche sentences, manual override handling, business short-name cleanup,
  classification (`03_collaborative_marketing`, `04_branding_seo_b2b`,
  `05_visibility_short`, `01`/`02` generic sales), deterministic spintax,
  markdown-to-underlined-HTML rendering, timezone inference, recipient-local
  slot scheduling, bulk import/prepare/preview state, `SendState` helpers,
  Google Chat alert helpers, daily digest and `testOutreachAcceptance()`.

- `ReplyAI.js`
  Optional positive-reply triage (`off` / `draft` / `auto` via Script
  Properties): clear positives get the booking link; pricing/legal/unclear
  replies are flagged for human review and trigger the outreach chat alert.

- `Approvals.js`, `HitlSetup.js`, `IndiaSetup.js`, `IndiaTemplates2026.js`,
  `IndiaSeed.js`
  Private-deployment helpers for review/approval queues, India campaign
  setup, triggers (30-minute `runAutomation`, 5-minute `checkReplies`), service
  templates and the seed loader. Production lead data and installed triggers
  live only in the private deployment.

- `Personalization.js`, `Personalizer.gs`
  Website fetch/audit and AI personalization support used by the private
  deployment. `ReplyAI.js` uses Typesafe/Jev for positive-reply decisions.

- `Replies.js`  
  Automatic human-reply detection: thread scan via the Gmail API plus a
  mailbox fallback for replies that start a new thread; filters
  auto-replies/bounces so only human replies set `REPLIED`.

- `Unsubscribe.js`  
  One-click unsubscribe web app (RFC 8058) with HMAC-signed per-lead links;
  marks leads `DO_NOT_CONTACT` and adds them to the SuppressionList.

- `Bounces.js`  
  DSN classification into `HARD_BOUNCE` / `SOFT_BOUNCE` /
  `POLICY_REJECTION` / `UNKNOWN`, suppression writes, soft-retry cap,
  message-ID dedup.

- `SuppressionReconcile.js`  
  One-time 30-day mailbox bounce backfill and historical suppression audit;
  config-driven domain blocking (`SUPPRESSED_DOMAINS`).

- `VerificationCleanup.js`  
  Applies a bulk email-verification export (undeliverable → HARD_BOUNCE,
  risky → UNKNOWN). Lists are empty placeholders — no lead data committed.

- `TestModeFix.js`  
  One-time helpers: test-date reconciliation against Gmail, ActivityLog
  burst purge, local-time display column.

- `Campaigns.js`  
  Service ordering, next-service movement, campaign completion transitions.

- `Validation.js`  
  Email format validation, daily sent count, daily-limit gate, hourly and
  per-domain caps, Gmail quota circuit breaker.

- `Modes.js`  
  Mode parsing (`TEST_MODE`, `FAST_TEST_MODE`, `PREVIEW_MODE`) and recipient redirection.

- `Scheduling.js`  
  Working day + sending window checks with timezone support (minute
  precision via `SEND_WINDOWS`).

- `Dashboard.js`  
  Dashboard setup, KPI formulas, preview generation, activity logging.

- `Config.js`  
  Reads configuration from `Config` and `AIConfig` sheets (cached); one-click
  hardening migration (`ensureHardeningMigration`).

- `appsscript.json`  
  Apps Script manifest with Gmail advanced service enabled (`gmail` v1).

---

## Prerequisites

### Required accounts

1. **Google account** with Gmail access
2. Access to **Google Sheets**
3. Access to **Google Apps Script**

### Recommended account setup

For best reliability and sender reputation, use:
- a dedicated sender account (or mailbox alias) for outreach
- a business domain mailbox (preferred over a brand-new personal mailbox)
- warmed-up mailbox behavior before high volume sending

### Required Google permissions

When you first run the script, authorize scopes for:
- Spreadsheet read/write
- Gmail send/read/search access
- Script services (cache, lock, utilities)

### Script/Repo tooling (optional but recommended)

- Node.js + npm (if syncing locally)
- `@google/clasp` for push/pull Apps Script files (`.clasp.json` already exists in repo)

---

## Spreadsheet requirements

The automation expects these sheets (exact names):

- `Leads`
- `Templates`
- `Config`
- `AIConfig`
- `ActivityLog`
- `Services`
- `Dashboard`
- `Preview`
- `Themes` (optional, but supported)
- `SuppressionList` (created automatically by `ensureHardeningMigration()`)

If required sheets are missing, functions throw errors (for example: “Leads sheet not found.”).

---

## Leads sheet contract

The lead schema is defined in `Leads.js` (`LEADS_COL`). The legacy base block
(A–AO) stays intact; the outreach layer appends AP–BV. Header creation and
column alignment are verified by `outreachEnsureColumns_()` and the Node
harness.

### Base columns (A–AO)

| Cols | Fields |
|---|---|
| A–G | `Lead ID`, `Doctor Name` (business/doctor name), `Name` (contact name), `Email`, `Industry`, `Service` (`B1G1 - Pointer` / `B1G1 - Paragraph` in outreach), `Campaign` |
| H–P | Email 1 / Follow-up 1–3 sent timestamps, `Last Email Date`, `Status`, `Thread ID`, `Notes`, `Last Updated` |
| Q–T | `Bounce Category` (`HARD_BOUNCE` / `SOFT_BOUNCE` / `POLICY_REJECTION` / `UNKNOWN` / `UNSUBSCRIBED`), `Bounce Diagnostic`, `Suppressed At`, `Retry Count` |
| U–AF | `Website`, AI/personalization observation and status columns, `Verification` (`Deliverable` / `Risky` / `Unknown` / `Undeliverable`) |
| AG–AO | `City`, `State`, `Segment`, `Revenue`, `Source`, `Greeting`, `Sender`, `Verification Reason`, `SMTP Provider` |

### Outreach block (AP–BV)

| Cols | Fields |
|---|---|
| AP–AQ | `Rank`, `Preference Score` |
| AR–AV | `BusinessShortName`, `Niche`, `Approach`, `TemplateId`, `ClassificationReason` |
| AW–AY | `RenderedSubject`, `RenderedBody` (plain text), `RenderedHtml` |
| AZ–BA | `ScheduledAtRecipientLocal`, `ScheduledAtIST` |
| BB | `SendState` (`preview`, `scheduled`, `sent`, `bounced`, `replied`, `unsubscribed`, `suppressed`, `failed`) |
| BC–BD | `ApproachOverride`, `TemplateOverride` (manual overrides win over classification) |
| BE–BF | `RecipientTimezone`, `TimezoneSource` |
| BG–BN | `Country`, `Phone`, `Category`, `Reviews`, `Rating`, `WebsiteGaps`, `GapCount`, `RecommendedPitch` |
| BO–BT | `ContactRaw`, `ContactTitle`, `DynamisersIndustry`, `FitTier`, `FitScore`, `SourceFlag` |
| BU–BV | `OutreachError`, `OutreachPreparedAt` |

`Website` (U), `City` (AG), `Segment` (AI), `Source` (AK) and `Verification`
(AF) continue to be used by the outreach renderer/scheduler. `leads.update`
exposes the outreach fields as editable fields; `buildLeadFromRow()` returns
them all.

Important lead statuses include:
- `NEW`
- `EMAIL_1_SENT`
- `FOLLOWUP_1_SENT` / `FOLLOWUP_2_SENT` / `FOLLOWUP_3_SENT`
- `REPLIED`
- `INVALID`
- `DO_NOT_CONTACT`
- `COMPLETED`

Automation hard-stop statuses:
- `REPLIED`, `INVALID`, `DO_NOT_CONTACT`

Suppression/bounce/unsubscribe updates also write `SendState` when outreach is
active. `Scheduled` is explicitly not `sent`; uncertain send failures set
`failed` and are never retried blindly.

---

## Templates sheet contract

Expected columns in `Templates`:

- A Service
- B Campaign Step (`EMAIL_1`, `FOLLOWUP_1`, `FOLLOWUP_2`, `FOLLOWUP_3`)
- C Subject
- D Plain Text Template
- E Variant ID
- F HTML Template
- G CTA Button Text
- H CTA URL
- I Theme
- J Hero Image
- K Portfolio Image
- L Status (`ACTIVE` / `INACTIVE`)
- M Notes

Behavior notes:
- Only `ACTIVE` variants are eligible.
- A random variant is selected per send.
- Subject is tied to the selected variant.
- In the outreach mode (the production default), Email 1 copy comes from the
  deterministic `OUTREACH_TEMPLATES` constants in `Outreach.js` and the
  `Templates` sheet is not used for those sends. Wording changes for outreach
  belong in `OUTREACH_TEMPLATES` / `OUTREACH_NICHE_SENTENCES`; classification,
  links, unsubscribe, scheduling and alerts stay centralized.
- Outreach templates available: `01_generic_sales_pointer`,
  `02_generic_sales_paragraph`, `03_collaborative_marketing` (no Buy 1 Get 1),
  `04_branding_seo_b2b`, `05_visibility_short`. Every subject is
  `Where {{BusinessShortName}} is missing out`. Markdown links become
  underlined HTML anchors; the signed per-lead unsubscribe URL appears in the
  plain body, HTML footer and `List-Unsubscribe` header.

---

## Config sheet requirements

`Config` stores runtime switches and delivery settings. Key fields used by the code include:

- `AUTOMATION_ENABLED`
- `DAILY_LIMIT`
- `HOURLY_LIMIT` (+ per-group overrides `HOURLY_LIMIT_YAHOO`, `HOURLY_LIMIT_OUTLOOK`, `HOURLY_LIMIT_ICLOUD`)
- `MAX_SENDS_PER_RUN`
- `NEW_LEADS_DAILY_FLOOR` (default 8% of `DAILY_LIMIT`, min 2)
- `SUPPRESSED_DOMAINS` (comma-separated domain blocklist)
- `SKIP_REPLIES_IN_MAIN_RUN`
- `UNSUBSCRIBE_URL` (your deployed Unsubscribe.js web app URL)
- `TEST_MODE`
- `TEST_EMAIL`
- `PREVIEW_MODE`
- `FAST_TEST_MODE`
- `TIMEZONE`
- `WORKING_DAYS`
- `SEND_START_HOUR`
- `SEND_END_HOUR`
- `SEND_WINDOWS` (minute-precision ranges, e.g. `9:30-12:25,14:00-17:00` — overrides start/end hours)

Outreach configuration (all accounts in the private deployment; see
[`OUTREACH.md`](OUTREACH.md)):

| Key | Purpose / reference value |
|---|---|
| `OUTREACH_ENABLED` | `TRUE` activates the outreach layer |
| `OUTREACH_MODE` | `preview`, `manual_review` or `automated` |
| `OUTREACH_QUEUE_ENABLED` | `TRUE` allows automated queued sends (requires `OUTREACH_MODE=automated`) |
| `OUTREACH_START_DATE` | first recipient-local send date, e.g. `2026-12-22` (handles sheet date cells and ISO dates) |
| `OUTREACH_SLOT_MINUTES` | per-account slot spacing, default `8` (60 slots fit 09:30–17:28) |
| `OUTREACH_ACCOUNT_OFFSET_MINUTES` | account stagger offset, e.g. `0` / `2` / `4` / `6` |
| `OUTREACH_DIGEST_HOUR` | IST hour for the daily digest, default `21` |
| `BOOKING_URL` | Calendly booking link used by outreach mails |
| `DAILY_LIMIT` | `60` per account in the reference profile (counts `EMAIL_1`, follow-ups and `MANUAL_SEND`) |
| `HOURLY_LIMIT` | `8` per account |
| `MAX_SENDS_PER_RUN` | `4` |
| `WORKING_DAYS` / `SEND_WINDOWS` | account-wide gate; outreach queue uses the recipient-local Mon–Sat 09:30–17:30 gate instead |
| `FOLLOWUP_COUNT` | `0` for the outreach-only profile |
| `HTML_ENABLED` | `TRUE` |

Script Properties used by the production deployment: `UNSUB_TOKEN_SECRET`
(HMAC signing — generated on first use), `CHAT_WEBHOOK_URL` (Google Chat
incoming webhook), `APP_API_SECRET` (control-panel API auth) and optionally
`TYPESAFE_API_KEY` / `POSITIVE_REPLY_MODE` / `POSITIVE_REPLY_SINCE` for
positive-reply triage. Secrets never go in code, sheets, logs or alerts.

Follow-up timing:
- production: `FOLLOWUP_1_DAYS`, `FOLLOWUP_2_DAYS`, `FOLLOWUP_3_DAYS`, `NEXT_SERVICE_DAYS`
- fast test: `FOLLOWUP_1_MINUTES`, `FOLLOWUP_2_MINUTES`, `FOLLOWUP_3_MINUTES`, `NEXT_SERVICE_MINUTES`

Brand / signature placeholders (examples):
- `SENDER_NAME`, `REPLY_TO_EMAIL`, `SENDER_ROLE`
- `COMPANY_NAME`, `COMPANY_WEBSITE`, `COMPANY_EMAIL`, `COMPANY_PHONE`, `COMPANY_ADDRESS`
- `SOCIAL_LINKEDIN`, `SOCIAL_TWITTER`, `SOCIAL_GITHUB`
- `PORTFOLIO_URL`, `UNSUBSCRIBE_MESSAGE`

### AIConfig

`AIConfig` is read separately for AI personalization settings (e.g., `AI_ENABLED`, model/tone settings).

---

## Outreach automation (production private deployment)

The private outreach programme runs four sender accounts (60/day each in the
reference profile) in automated mode with no per-email manual review. The
shared `Outreach.js` layer is the implementation of the one-time outreach
specification; full operational detail is in [`OUTREACH.md`](OUTREACH.md).

### Classification order (first match wins)

1. **Manual override** — `ApproachOverride` or `TemplateOverride` on the row.
2. **Collaborative marketing** (`03_collaborative_marketing`) — agencies,
   partners, white-label, interior/architecture/design studios, events and
   similar audience/brand businesses. **No Buy 1 Get 1**.
3. **Branding & SEO, niche B2B** (`04_branding_seo_b2b`) — industrial,
   manufacturing, exporter, machinery/equipment, textile/packaging and similar
   specialised B2B sellers.
4. **Visibility short** (`05_visibility_short`) — only when trust is proven
   and facts exist: rating ≥ 4.7, reviews ≥ 30, gap count ≥ 5, known city.
5. **Generic sales** — `01_generic_sales_pointer` for `B1G1 - Pointer`,
   `02_generic_sales_paragraph` for `B1G1 - Paragraph`, everything else.

`BusinessShortName` removes legal suffixes and clunky descriptor tails while
keeping brand words. Missing facts (reviews, rating, city, gaps) are never
invented. Greeting uses the generic spintax greeting; raw extracted contact
names never drive it.

### Rendering and deliverables

- Every outreach template includes the exact subject
  `Where {{BusinessShortName}} is missing out`, a reply-or-book CTA
  (`Book a call` → Calendly), Portfolio (`Our Work`), WhatsApp
  (`Chat with us`), sender signature and a per-lead signed unsubscribe link.
- Spintax is deterministic (hash of sender/account + Lead ID + email) so
  re-rendering produces identical output and retries never re-randomise.
- Markdown links are escaped and rendered as underlined HTML anchors; plain
  text retains readable links.
- Rendering hard-fails if a `{{Token}}` remains, a required link is missing,
  template 03 accidentally contains Buy 1 Get 1, or template 05 lacks
  reviews/rating/city. Failures set `SendState=failed`, write `OutreachError`
  and trigger an immediate Chat alert.

### Scheduling and safety gates

- Timezone is inferred cautiously: country → known city → unambiguous phone
  country code → ccTLD; unknown locations are held as `SendState=preview`
  with an `OutreachError` instead of guessed.
- Each lead is assigned a recipient-local slot Monday–Saturday 09:30–17:30
  (`OUTREACH_SLOT_MINUTES` spacing plus account offset). Slot assignment sorts
  by `Rank` within each account.
- `outreachIsLeadDue_()` sends only when `NEW`, `SendState=scheduled`, now is
  at/after `ScheduledAtIST`, the recipient-local date is on/after
  `OUTREACH_START_DATE`, the local day is Mon–Sat and local time is inside
  09:30–17:30.
- `Scheduling.js` bypasses only the account-wide IST window when the outreach
  queue is enabled; the per-recipient local gate still applies.
- Existing guards remain: `AUTOMATION_ENABLED`, suppression/domain blocks,
  bounce state, stop statuses, duplicate checks, daily/hourly/per-domain caps,
  Gmail quota breaker and 3–4 s send jitter. Manual sends count against
  `DAILY_LIMIT` through `MANUAL_SEND` in `ActivityLog`.
- On send success `SendState=sent` (status moves to `EMAIL_1_SENT`); on a
  definite failure it becomes `failed` with the error; replies, bounces and
  unsubscribes set `replied` / `bounced` / `unsubscribed` respectively.
- If template/copy configuration changes, run `node --check`, then
  `outreach.prepare` with `force:true` or `testOutreachAcceptance()` before
  enabling automation.

### Google Chat alerts

All alerts use the existing `CHAT_WEBHOOK_URL` Script Property, include the
sender/account label and dedupe where appropriate:

| Event | Behaviour |
|---|---|
| New reply | Immediate alert via `notifyReplyDetected_()` (includes approach/niche) |
| Positive reply needing human review | Immediate `outreachAlertHumanReview_()`; no auto-reply |
| Unsubscribe | Immediate `outreachAlertUnsubscribe_()` |
| Quota breaker tripped | Immediate `outreachAlertQuotaBreaker_()` once/day |
| Render failure | Immediate per-lead `outreachAlertRenderFailure_()` |
| Unknown timezone / prepare failures | Immediate summary from `outreachPrepareAll_()` |
| Daily cap reached | Immediate once/day `outreachAlertCapReached_()` |
| Bounces | Grouped summary per scan + bounce-rate warning when hard bounces ≥ 3 or > 5% after ≥ 20 sends |
| Daily digest | Once per IST day after `OUTREACH_DIGEST_HOUR`: sent/cap, bounces, replies, unsubscribes, failures, queue states |

### Outreach API actions

- `outreach.import` — bulk-write outreach metadata to existing Lead rows by
  email or Lead ID (`payload.rows`).
- `outreach.prepare` — classify, render, timezone-gate and schedule all `NEW`
  leads (`payload.force` to re-render); writes AP–BV.
- `outreach.status` — returns `NEW` lead counts by `SendState` and up to 10
  rendered samples.
- `config.save` remains the supported way to write config keys (including the
  outreach keys above); `leads.update` supports the outreach fields.

### Acceptance test

`testOutreachAcceptance()` in `Outreach.js` renders sample leads without
writing anything and asserts:

1. collaborative sample → template 03, has `Book a call` + Calendly URL, no
   `Buy 1 Get 1`
2. niche B2B sample → template 04 with branding / digital presence / correct
   people / SEO rankings / meeting invitation
3. generic samples → templates 01/02 by Service field, exact subject
   `Where <Business> is missing out`, reply-or-book CTA
4. every mail has portfolio, WhatsApp, signature and that lead's own
   unsubscribe link
5. re-rendering produces identical output (deterministic spintax)
6. no leftover placeholders
7. links are rendered as underlined HTML anchors

Run `node --check` on every changed `.js` file before deploying with `clasp`.

---

## Gmail + Apps Script setup

1. Open the Apps Script project linked to your sheet.
2. Confirm `appsscript.json` includes Gmail advanced service (`gmail` v1).
3. In Apps Script editor, ensure **Gmail API advanced service** is enabled.
4. Run a safe function first (e.g., preview/test function) and grant permissions.
5. Verify emails can be sent from the intended mailbox.

---

## Sending limits and preferred operating limits

This project enforces a configurable `DAILY_LIMIT` through `canSendEmail()`.

### How limit enforcement works
- Sent count is derived from `ActivityLog` rows where:
  - action is one of `EMAIL_1`, `FOLLOWUP_1`, `FOLLOWUP_2`, `FOLLOWUP_3`,
    `MANUAL_SEND`
  - result is `SUCCESS`
  - timestamp is today (script timezone / IST)
- If sent count reaches `DAILY_LIMIT`, new sends are blocked. Manual live
  sends (`send.lead`) check the same daily, hourly, per-domain and quota gates.

### Additional layers (hardening)
- `HOURLY_LIMIT` — global cap per rolling hour (defaults to `DAILY_LIMIT / 4`).
- `HOURLY_LIMIT_YAHOO` / `HOURLY_LIMIT_OUTLOOK` / `HOURLY_LIMIT_ICLOUD` —
  per-provider caps for domains that defer under bursts.
- `MAX_SENDS_PER_RUN` — per-execution budget so a run always finishes
  before the 6-minute trigger limit.
- Gmail quota circuit breaker — a `quota exceeded` error blocks all sends
  until midnight instead of hammering the API.
- `NEW_LEADS_DAILY_FLOOR` — guarantees new-lead slots (default 8% of the
  daily limit) so fresh leads are not starved by the follow-up queue;
  overdue follow-ups keep priority.

### Preferred limit strategy (recommended)
Use conservative limits to protect sender reputation and avoid account restrictions.

Suggested approach:
- Start low (example: 20–50/day) for new or cold mailboxes
- Increase gradually based on bounce/reply health
- Keep follow-up cadence human and spread through working window
- Avoid sudden volume jumps
- Monitor bounce rates and complaint signals

**Important:** Provider limits vary by account type and trust history. Keep `DAILY_LIMIT` comfortably below your mailbox’s safe threshold.

---

## Test mode, preview mode, and production

### `TEST_MODE = TRUE`
- Actual recipient is redirected to `TEST_EMAIL`
- Lets you validate formatting, templates, threading logic safely

### `FAST_TEST_MODE = TRUE`
- Bypasses working-day and sending-window schedule checks
- Uses minute-based delays instead of day-based delays
- Best for QA and functional testing

### `PREVIEW_MODE`
- Use preview generation to inspect rendered content before live sends

### Production best practice
1. Keep `TEST_MODE=TRUE` during setup
2. Send test rows to your own inbox
3. Review `Preview`, `ActivityLog`, and thread behavior
4. Switch to production only after validation

---

## Scheduling behavior

Production sends are gated by:
- Working day check (`WORKING_DAYS`)
- Sending window check (`SEND_START_HOUR` → `SEND_END_HOUR` in configured `TIMEZONE`)

When `FAST_TEST_MODE` is enabled, schedule checks are bypassed.

---

## Campaign progression model

- Active services are read from `Services` sheet and ordered by sequence.
- A lead starts with assigned service and campaign (`Service N`).
- After `FOLLOWUP_3_SENT` and the configured next-service delay:
  - if next service exists: lead is rotated to next service and campaign reset
  - if no next service: lead status becomes `COMPLETED`

---

## Bounce handling

`checkBounces()` scans recent delivery-failure messages (7-day window) and
classifies each DSN into one of four categories:

- `HARD_BOUNCE` — permanent (mailbox not found, disabled) → status `INVALID`
  + added to `SuppressionList`
- `SOFT_BOUNCE` — temporary (greylist, mailbox full) → retry counter
  incremented; after 3 retries it is promoted to `UNKNOWN` for review
- `POLICY_REJECTION` — reputation/blocked (5.7.x) → logged, not retried
- `UNKNOWN` — unparseable → logged for manual review

Hard-bounced addresses land in the `SuppressionList` sheet and are blocked
before every send even if re-imported later. Duplicate Gmail DSN messages
are skipped via a 7-day message-ID dedup cache.

## Reply handling

`checkReplies()` (Replies.js) scans every active lead's Gmail thread for a
human reply:

- messages from the lead's own address, newer than the last send, and not
  auto-replies/bounces (filters `Auto-Submitted`, `Precedence`, etc.)
- a mailbox fallback catches replies sent via the mailto "reply to this
  email" link, which start a brand-new thread

On match the lead is set to `REPLIED` (terminal) and logged as
`REPLY_DETECTED`. Add a separate 5-minute trigger for `checkReplies()` and
set `SKIP_REPLIES_IN_MAIN_RUN=TRUE` to free the main run's send budget.

## Unsubscribe (one-click, RFC 8058)

`Unsubscribe.js` is a web app that lets recipients opt out with one click:

1. Deploy as a web app (Execute as: me, Access: Anyone).
2. Paste the URL into Config as `UNSUBSCRIBE_URL`.
3. Emails carry a signed `List-Unsubscribe` header and an
   `{{UnsubscribeLink}}` footer link (HMAC token, secret in Script
   Properties as `UNSUB_TOKEN_SECRET`).

On success the lead becomes `DO_NOT_CONTACT` and the address is added to
the `SuppressionList` as `UNSUBSCRIBED`.

---

## How to use (quick start)

1. **Create/prepare spreadsheet tabs** listed above.
2. **Populate `Config` and `AIConfig`** with required keys.
3. **Add services** in `Services` and mark active rows.
4. **Load templates** in `Templates` (EMAIL_1 + follow-ups per service).
5. **Add leads** in `Leads` with valid email + assigned service.
6. Set `TEST_MODE=TRUE` and set `TEST_EMAIL`.
7. Run `generatePreview()` and inspect output.
8. Run `runAutomation()` manually for first test cycle.
9. Verify `ActivityLog`, status transitions, and Gmail threads.
10. Set production config (disable test mode), then run on trigger schedule.

---

## Suggested trigger strategy

The private deployment installs triggers via `installIndiaTriggers_()`:

- `runAutomation` — every 30 minutes
- `checkReplies` — every 5 minutes (keeps reply/Chat alert latency low; set
  `SKIP_REPLIES_IN_MAIN_RUN=TRUE` to avoid duplicating the scan in the main run)

Guidance:
- choose an interval that matches your lead volume and daily limit
- avoid excessive trigger frequency if volume is low
- monitor logs, bounce rate and reply health weekly

---

## Operational checklist before going live

- [ ] Run `ensureHardeningMigration()` once (creates suppression/extension columns + SuppressionList + config keys)
- [ ] All required sheets exist and headers are correct (Leads AP–BV appended without changing A–AO)
- [ ] `DAILY_LIMIT` is set conservatively (reference outreach profile: 60/account)
- [ ] `WORKING_DAYS`, `SEND_START_HOUR`, `SEND_END_HOUR`, `TIMEZONE` are correct
- [ ] `OUTREACH_ENABLED`, `OUTREACH_MODE=automated`, `OUTREACH_QUEUE_ENABLED=TRUE`, `OUTREACH_START_DATE`, slot spacing and account offset set per account
- [ ] `CHAT_WEBHOOK_URL` configured and test alerts verified
- [ ] `TEST_MODE` validated with your own inbox
- [ ] Template placeholders resolve correctly; `testOutreachAcceptance()` passes
- [ ] `outreach.import` + `outreach.prepare` complete; counts/unknown timezone holds reviewed
- [ ] Bounce handling confirmed (`testBounceParser`, `dryRunHistoricalSuppression`)
- [ ] Reply detection confirmed (`testReplyDetection` dry run)
- [ ] Unsubscribe deployed and `UNSUBSCRIBE_URL` set (`testUnsubscribeLink`); signing verified
- [ ] Sender identity (`SENDER_NAME`, `REPLY_TO_EMAIL`) configured
- [ ] Automation remains disabled until tests and previews pass; enable `AUTOMATION_ENABLED=TRUE` only at go-live

---

## Troubleshooting

### ��Sheet not found” errors
Create missing sheet tab using exact expected name.

### Emails not sending
Check:
- `AUTOMATION_ENABLED`
- `DAILY_LIMIT` not exhausted
- send window/day rules
- valid recipient emails
- Apps Script permissions and Gmail advanced service

### Follow-ups not sending
Check:
- lead has `threadId`
- lead status is one of follow-up source statuses
- `lastEmailDate` is valid
- required delay has elapsed

### Test mode confusion
When `TEST_MODE=TRUE`, all outgoing messages route to `TEST_EMAIL` (not the lead’s original address).

---

## Security and compliance notes

- Respect consent and local email regulations in your target region.
- Keep unsubscribe language in templates/config where appropriate.
- Do not send to purchased/unverified lists.
- Regularly clean invalid/bounced leads.
- Setup DKIM, SPF and DMARC for your domain for verified sending and increase inbox rates.


