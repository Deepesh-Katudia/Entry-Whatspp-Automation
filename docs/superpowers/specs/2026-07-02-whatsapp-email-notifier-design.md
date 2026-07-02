# WhatsApp Group Notifier for Labeled Gmail Emails — Design

**Date:** 2026-07-02
**Status:** Approved for planning

## Overview

Automatically send a WhatsApp group message whenever a new Gmail email is labeled (via a Gmail filter the user manages) as one that should be forwarded. The message content is extracted from the email — either from a PDF attachment (invoices, statements, forms) or from the plain-text body — using a set of known sender templates. Which labels are watched, and which sender templates exist, are managed through a small web dashboard instead of being hardcoded, so the user never has to edit code to add a new label or document type.

## Goals

- Zero manual intervention once set up: label an email in Gmail, get a WhatsApp message.
- Zero recurring cost: built entirely on Google Apps Script's free tier (no Zapier/Make subscription, no paid hosting).
- Extract structured fields (invoice #, amount, date, etc.) from known PDF/text formats, with a safe fallback when the sender is unrecognized.
- Let the user (single operator, not multi-tenant) manage watched labels and extraction templates via a web UI, without touching code.
- Fail loudly, not silently: retry transient failures, alert on persistent ones.

## Non-Goals

- Multi-tenant support (multiple independent clients/accounts) — this is single-user only.
- Managing WaSender API credentials or the target WhatsApp group ID via the dashboard — these remain in Script Properties, set once during setup.
- Managing the Gmail filter criteria (which emails get labeled) via the dashboard — the user manages Gmail filters directly in Gmail; the dashboard only manages *which label names* the automation watches.
- General-purpose/arbitrary PDF understanding — extraction is template-based (regex/keyword per known sender), not AI-based field inference.

## Architecture

A single Google Apps Script project provides two things:

1. **The automation** — a time-driven trigger (every 5 minutes) that scans Gmail for labeled threads, extracts content, matches a template, sends a WhatsApp message via WaSender, and labels the thread processed.
2. **The dashboard** — an Apps Script Web App (`doGet`/`google.script.run`) serving an HTML page where the user manages watched labels and sender templates. Configuration is stored in a Google Sheet that both the dashboard and the automation read/write.

```
Gmail (labeled emails)
        │
        ▼
[Time-driven trigger, every 5 min]
        │
        ├─ read watched labels ──────┐
        │                            │
        ▼                            │
 search: label:X OR label:Y          │
        -label:WA-Processed          │
        │                            │
        ▼                            │
 for each thread:                    │
   has PDF? ──yes──► OCR extract     │
   no ──► plain-text body            │
        │                            │
        ▼                            │
 match sender against templates ◄────┘ (Config Google Sheet: Labels + Templates tabs)
        │
   matched ──► extract fields via regex
   unmatched ──► raw text fallback (truncated)
        │
        ▼
 send via WaSender API (retry x3, backoff)
        │
   success ──► apply WA-Processed label
   failure ──► email alert, leave unlabeled (retried next run)


Dashboard (Apps Script Web App, "Only myself" access)
        │
        ▼
 Config Google Sheet (Labels tab, Templates tab)
        ▲
        │
 read by automation each run
```

## Components

| File | Responsibility |
|---|---|
| `Code.gs` | Main trigger handler (`checkAndSendEmails`): orchestrates the per-run flow described above. |
| `pdfExtractor.gs` | Converts a PDF attachment to text via Advanced Drive Service OCR (temp Google Doc, deleted after reading). |
| `templateMatcher.gs` | Given a sender address and the current template list (from the Sheet), finds the matching template, or reports no match. |
| `fieldExtractor.gs` | Given raw text and a matched template, runs the template's field/regex patterns and returns a field map. Handles the no-template raw-text fallback. |
| `wasenderClient.gs` | Wraps WaSender's HTTP API: builds the message, POSTs via `UrlFetchApp`, retries on failure (3 attempts, 2s/4s/8s backoff). |
| `sheetStore.gs` | Shared read/write helpers for the Config Google Sheet, used by both `Code.gs` and the dashboard backend. |
| `WebApp.gs` | `doGet()` serves `Dashboard.html`; exposes functions (via `google.script.run`) to list/add/edit/delete labels and templates. |
| `Dashboard.html` | Single-page UI: a Labels section (add/remove watched label names) and a Templates section (add/edit/delete sender templates and their field/regex rows). |

## Data Model — Config Google Sheet

**`Labels` tab**

| Column | Description |
|---|---|
| Label Name | Gmail label the automation should watch (e.g., `WhatsApp-Notify`). Multiple rows = multiple labels, combined with OR in the Gmail search. |

**`Templates` tab**

| Column | Description |
|---|---|
| Template ID | Groups rows belonging to the same sender template. |
| Sender Match | Substring/domain/address the "From" header is matched against (e.g., `billing@vendor.com`). |
| Field Name | Human-readable field label (e.g., `Invoice #`, `Amount`, `Due Date`). |
| Regex Pattern | Pattern applied to the raw extracted text to capture this field's value. |

The project ships with **one example Template ID** pre-filled to demonstrate the expected format; the user adds real sender templates via the dashboard as they're identified.

## Data Flow / Message Format

**Template matched:**
```
📄 New document from {sender}
Invoice #: {invoice_number}
Amount: {amount}
Due: {due_date}
```
(exact fields vary per template, as defined in the `Templates` tab)

**No template matched (fallback):**
```
📧 New email from {sender}
Subject: {subject}

{raw extracted text, truncated to ~3500 characters}
```

Truncation to ~3500 characters accounts for WhatsApp's practical message length limit.

## Error Handling

- **WaSender API call:** retried up to 3 times with exponential backoff (2s, 4s, 8s). If all attempts fail, `MailApp.sendEmail` sends an alert to the user containing the sender, subject, thread link, and error detail. The thread is left without the `WA-Processed` label so it's retried automatically on the next run.
- **Per-thread isolation:** each thread is processed in its own try/catch so one malformed PDF or unexpected error doesn't stop the rest of the batch.
- **PDF OCR failure:** treated as an extraction failure — falls back to a subject/sender-only message rather than crashing the run.
- **Credentials:** WaSender API key and target WhatsApp group ID are stored in `PropertiesService` (Script Properties), never hardcoded in source or exposed on the dashboard.

## Access Control

The dashboard is deployed as an Apps Script Web App with **"Execute as: Me"** and **"Who has access: Only myself"**. Since this is single-user, Google's own account-level access control on the `script.google.com` URL is sufficient — no separate login/password system is built.

## Testing / Validation Plan

- Manual test function run once against a sample labeled thread before enabling the time-driven trigger.
- Verify both extraction paths: a labeled email with a PDF attachment, and one with only a plain-text body.
- Verify the example template's field extraction produces the expected structured message.
- Verify the raw-text fallback: label an email from an unconfigured sender, confirm it sends truncated raw text instead of failing silently.
- Verify dedup: run the trigger twice back-to-back, confirm no duplicate WhatsApp message on the second run.
- Verify the dashboard round-trip: add a new label via the dashboard, confirm the next automation run picks it up without a code deploy; add/edit a template's fields, confirm extraction reflects the change on the next run; delete a template, confirm matching emails fall back to raw-text mode.
- Verify error handling: temporarily break the WaSender API key, confirm retries occur and the alert email fires.

## Documentation Plan

A `SETUP.md` will cover:
- Creating the Gmail filter(s) that apply the watched label(s)
- Enabling the Advanced Drive Service (required for PDF OCR extraction)
- Obtaining the WaSender API key and target WhatsApp group ID
- Setting Script Properties for WaSender credentials
- Deploying the Apps Script project as a Web App (dashboard) and setting the time-driven trigger (automation)
- How to add a new label via the dashboard
- How to add a new sender template (sender match + fields + regex) via the dashboard
- Basic troubleshooting (where to check logs, what the alert emails mean)

## Key Decisions Log

| Decision | Choice | Rationale |
|---|---|---|
| Automation layer | Google Apps Script | Free, no operation caps, native Gmail/Drive access, can host the dashboard in the same project. |
| Trigger mechanism | Gmail label applied by a user-managed Gmail filter | User keeps full control over *which* emails qualify without touching automation code. |
| PDF text extraction | Advanced Drive Service OCR (PDF → temp Google Doc → text) | Free, native to Apps Script, no third-party OCR dependency. |
| Field extraction | Per-sender regex templates (pluggable), not LLM-based | Sender/document set is known and fixed per template; avoids per-call LLM cost and an extra API dependency. |
| Unmatched sender behavior | Send raw extracted text as fallback | Nothing is silently dropped while templates are still being built out. |
| Error handling | Retry (3x, exponential backoff) then email alert | Balances resilience against transient failures with visibility into persistent ones. |
| Dashboard hosting | Apps Script Web App (same project) | Avoids a second free-tier service, keeps everything in one place, native access control. |
| Dashboard data store | Google Sheet (`Labels` + `Templates` tabs) | Human-inspectable/editable as a fallback if the dashboard UI has a bug; simple to read/write from Apps Script. |
| Dashboard editable scope | Watched labels + sender templates only | WaSender credentials stay in Script Properties, set once, not exposed in a UI. |
| Dashboard access control | Web App "Only myself" | Single-user project; no separate auth system needed. |
