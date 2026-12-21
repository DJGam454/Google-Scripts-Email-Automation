# Outreach Implementation Reference

This document describes the outreach layer added to the production private
deployment in December 2026. Wording changes belong in `OUTREACH_TEMPLATES` /
`OUTREACH_NICHE_SENTENCES` in `Outreach.js`; classification, rendering,
unsubscribe, scheduling and alerting stay centralized there.

No credentials, lead data, account email addresses, spreadsheet/script IDs,
deployment IDs or webhook URLs are included in this repository.

## Runtime flow

`runAutomation()` in `EmailEngine.js` runs:

1. optional personal-project bootstrap (`personalEnsureSetup_()`, when defined)
2. config/budget/cache init, `AUTOMATION_ENABLED` gate and schedule gate
3. `checkBounces()` - bounce classification, suppression and grouped alerts
4. `checkReplies()` (normally also on its own 5-minute trigger) - reply
   detection, `SendState=replied` and Chat alert
5. `processFollowUps()` - threaded follow-ups (outreach profile uses
   `FOLLOWUP_COUNT=0`)
6. `processEmails()` - `NEW` leads only. In outreach mode it sorts by
   `Rank`, requires `SendState=scheduled`, enforces the recipient-local
   window, sends the prepared subject/plain/HTML and writes `SendState`;
   non-outreach projects keep the legacy template/personalization path.
7. `outreachMaybeSendDailyDigest_()` - once per IST day after
   `OUTREACH_DIGEST_HOUR`.

All existing guards remain active: `AUTOMATION_ENABLED`, daily/hourly/per-domain
budgets, suppression, stop statuses, bounce checks, duplicate protection,
Gmail quota breaker and 3-4 second send pacing.

## Configuration keys

Set in each account's `Config` sheet (via `config.save`):

| Key | Reference value |
|---|---|
| `OUTREACH_ENABLED` | `TRUE` |
| `OUTREACH_MODE` | `automated` (`preview` / `manual_review` / `automated`) |
| `OUTREACH_QUEUE_ENABLED` | `TRUE` |
| `OUTREACH_START_DATE` | first sending date, e.g. `YYYY-MM-DD` (recipient-local date; handles sheet date cells and ISO timestamps) |
| `OUTREACH_SLOT_MINUTES` | `8` (60 slots fit 09:30-17:30 local) |
| `OUTREACH_ACCOUNT_OFFSET_MINUTES` | stagger per account, e.g. `0`, `2`, `4`, `6` |
| `OUTREACH_DIGEST_HOUR` | `21` (IST) |
| `BOOKING_URL` | `https://calendly.com/hi-sudiptidhawan/30min` |
| `DAILY_LIMIT` | `60` per account (counts all `EMAIL_1`, follow-ups and `MANUAL_SEND`) |
| `HOURLY_LIMIT` | `8` |
| `MAX_SENDS_PER_RUN` | `4` |
| `SEND_WINDOWS` | `0:00-23:59` (account-wide gate; per-recipient local gate applies) |
| `WORKING_DAYS` | `MON,TUE,WED,THU,FRI,SAT,SUN` (recipient-local Mon-Sat gate applies) |
| `FOLLOWUP_COUNT` | `0` |
| `HTML_ENABLED` | `TRUE` |

Reference production profile: four sender accounts at 60/day each (240/day
total), automated mode, local Mon-Sat 09:30-17:30 windows; unknown timezones
are held for review rather than guessed. The existing `AUTOMATION_ENABLED`
master switch still controls whether any automated send runs.

`OUTREACH_START_DATE` is normalised to an IST `yyyy-MM-dd` string by
`outreachStartDateStr_()` so a sheet date cell (returned as a `Date` object) or
an ISO timestamp compares correctly.

## Leads sheet columns

Columns A-AO are preserved. The outreach block is appended at AP-BV:

| Cols | Fields |
|---|---|
| AP-AQ | `Rank`, `Preference Score` |
| AR-AV | `BusinessShortName`, `Niche`, `Approach`, `TemplateId`, `ClassificationReason` |
| AW-AY | `RenderedSubject`, `RenderedBody` (plain), `RenderedHtml` |
| AZ-BA | `ScheduledAtRecipientLocal`, `ScheduledAtIST` |
| BB | `SendState` (`preview`, `scheduled`, `sent`, `bounced`, `replied`, `unsubscribed`, `suppressed`, `failed`) |
| BC-BD | `ApproachOverride`, `TemplateOverride` |
| BE-BF | `RecipientTimezone`, `TimezoneSource` |
| BG-BN | `Country`, `Phone`, `Category`, `Reviews`, `Rating`, `WebsiteGaps`, `GapCount`, `RecommendedPitch` |
| BO-BT | `ContactRaw`, `ContactTitle`, `DynamisersIndustry`, `FitTier`, `FitScore`, `SourceFlag` |
| BU-BV | `OutreachError`, `OutreachPreparedAt` |

`Leads.js` `LEADS_COL` and `buildLeadFromRow()` include all fields. Existing
columns `Website` (U), `City` (AG), `Segment` (AI), `Source` (AK) and
`Verification` (AF) continue to be used.

## Classification and cleanup

Implemented in `Outreach.js` in this order (first match wins):

1. **Manual override** - `TemplateOverride` or `ApproachOverride` on the row;
   unknown override values fail the row with `OutreachError`.
2. **Collaborative marketing** (`03_collaborative_marketing`) - agencies,
   partners, white-label, interior/architecture/design studios, events and
   similar audience/brand businesses. No Buy 1 Get 1.
3. **Branding and SEO (niche B2B)** (`04_branding_seo_b2b`) - industrial,
   manufacturing, exporter, machinery/equipment, textile/packaging and similar
   specialised B2B sellers.
4. **Visibility short** (`05_visibility_short`) - strong trust proof
   (rating >= 4.7, reviews >= 30), at least 5 website gaps, and a known city.
5. **Generic sales** (`01_generic_sales_pointer` for `B1G1 - Pointer`,
   `02_generic_sales_paragraph` for `B1G1 - Paragraph`) - everything else.

`BusinessShortName` drops legal suffixes and unmistakable descriptor tails only;
brand words such as `Designs`, `Holidays`, `Associates`, `Equipments`, `Events`
and `Textiles` are kept. Greeting is the generic spintax greeting; raw contact
names never drive the greeting. Missing reviews, rating, city or gaps are never
invented; template 05 is only selected when its required facts exist.

Every template subject is exactly `Where {{BusinessShortName}} is missing out`.
Every template includes Portfolio (`Our Work`), WhatsApp (`Chat with us`),
`Book a call` (Calendly) and the per-lead signed `Unsub` link. Spintax is
deterministic using a hash seed of sender/account + Lead ID + email, so
re-rendering is identical and retries do not re-randomise.

Rendering hard-fails a row if the recipient email is missing/invalid, sender
name is missing, any `{{Token}}` remains, a required link is missing, template
03 contains Buy 1 Get 1, the visibility template lacks reviews/rating/city, or
the unsubscribe link cannot be produced (signed link or plain fallback).

## Unsubscribe

Uses `buildSignedUnsubscribeLink(lead, config)` from `Unsubscribe.js`: account
`UNSUBSCRIBE_URL`, lead email + Lead ID + HMAC-SHA256 token (Script Property
`UNSUB_TOKEN_SECRET`). No secret enters code, templates, sheet cells, logs or
chat. If signing is unavailable, the plain `?email=...&id=...` fallback is used.
Every rendered lead gets its own link in the plain body, HTML body and
`List-Unsubscribe` header. Unsubscribe marks the lead `DO_NOT_CONTACT`, adds
suppression, updates `SendState=unsubscribed` and sends an immediate Chat alert.

## Scheduling

- Recipient timezone is inferred cautiously from country → known city →
  unambiguous phone country code → ccTLD. Unknown locations are held as
  `SendState=preview` with an `OutreachError` for review, not guessed.
- Local working window: Monday-Saturday, 09:30-17:30 in the recipient
  timezone. Sunday is never a working day.
- `_outreachNextSlotForLead_()` assigns slots at `OUTREACH_SLOT_MINUTES`
  spacing per account with account offsets, sorted by preference `Rank`.
  60 slots fit per local day within the local window.
- `processEmails()` sends only when `SendState=scheduled`, the recipient-local
  date is on/after `OUTREACH_START_DATE`, now is at/after `ScheduledAtIST`, the
  local day is Mon-Sat and local time is inside the window. Preference `Rank`
  is the primary sort order in outreach mode.
- Daily cap (`DAILY_LIMIT`, reference 60) is enforced by the existing
  `canSendEmail()` daily count (which includes `MANUAL_SEND` and follow-ups), so
  overflow rolls into the next local day. `HOURLY_LIMIT` and per-domain caps
  apply as before.
- Send state transitions: prepare sets `scheduled` (or `preview` when unknown
  timezone or non-automated mode); send success sets `sent` and status
  `EMAIL_1_SENT`; definite failures set `failed` with the error and are not
  retried blindly; reply/bounce/unsubscribe hooks set `replied`, `bounced` or
  `unsubscribed`.

## Alerts (Google Chat via `CHAT_WEBHOOK_URL` Script Property)

Implemented in `Outreach.js`; all alerts include the sender/account label and
are deduped with Script Properties where appropriate:

| Event | Style |
|---|---|
| New reply detected | Existing `notifyReplyDetected_` immediate alert + Approach/Niche |
| Positive reply needs human review | Immediate `outreachAlertHumanReview_` (no auto-reply) |
| Unsubscribe | Immediate `outreachAlertUnsubscribe_` |
| Quota breaker tripped | Immediate `outreachAlertQuotaBreaker_` once/day |
| Render failure | Immediate per-lead `outreachAlertRenderFailure_` |
| Unknown timezone / prepare failures | Immediate summary from `outreachPrepareAll_` |
| Daily cap reached | Immediate once/day `outreachAlertCapReached_` |
| Bounces | Grouped per bounce scan + bounce-rate warning if hard bounces >= 3 or > 5% after >= 20 sends |
| Daily digest | Once per IST day after `OUTREACH_DIGEST_HOUR`: sent/cap, bounces, replies, unsubscribes, failures, queue states |

Positive-reply triage runs only when `POSITIVE_REPLY_MODE` is not `off`;
unclear/pricing/compliance replies flag `outreachAlertHumanReview_`.

## API actions added

- `outreach.import` - bulk-write outreach metadata to existing Leads rows by
  email/Lead ID (`payload.rows`).
- `outreach.prepare` - classify, render, timezone-gate and schedule all `NEW`
  leads (with optional `force:true`); writes AP-BV.
- `outreach.status` - returns `SendState` counts for `NEW` leads and up to 10
  rendered samples.

Existing actions continue to work. `leads.update` allows the outreach fields as
editable fields, and `Leads.js` returns them in `buildLeadFromRow()`.

## Tests

`testOutreachAcceptance()` in `Outreach.js` (run from the Apps Script editor;
writes nothing) checks collaborative, B2B branding, visibility-short, generic
pointer and paragraph samples, exact subject, shared links, per-lead
unsubscribe, deterministic rendering, no leftover placeholders and underlined
HTML links.

The Node harness also verifies header/column alignment, renders every selected
lead, checks timezone holds and slot distribution, and checks date-only/ISO
`OUTREACH_START_DATE` handling. Run `node --check` on all changed `.js` files
before `clasp push`; after deployment run `outreach.import`, `outreach.prepare`
and inspect `outreach.status` before enabling `AUTOMATION_ENABLED`.
