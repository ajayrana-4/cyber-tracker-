# Session Memory — Cyber Complaint Tracker

This document exists so that a fresh Claude session (or a human developer)
picking this project up on a different system has full context, without
needing to reverse-engineer an 8,000+ line file from scratch. Read this
before making changes.

## What this is

A case-management tool built for a small Indian cyber-crime investigation
team (2–5 people). They receive fraud complaints (NCRP acknowledgements,
bank lien notices, WhatsApp screenshots, victim narratives) as PDFs, images,
or pasted text. The app uses Claude to read each document, pull out
structured fields, cross-check against the team's own registered bank
accounts/merchants, detect duplicate or linked cases, track bank account
freezes (liens) until they lapse, and route anything genuinely ambiguous to
a human for review — while saving everything else automatically.

It started as a single-file React artifact inside Claude.ai (using
Claude.ai's built-in `window.storage` persistence and a no-API-key Claude
API proxy that only works inside that sandbox). This session converted it
into a standalone, deployable web app. **That conversion is the most
important thing to understand about the current state** — see the next
section.

## The two things that HAD to change to run outside Claude.ai

The app will not function at all without both of these. If you're debugging
"nothing works," check these first.

### 1. `window.storage` → `localStorage` (src/storage-shim.js)

Claude.ai artifacts get a built-in `window.storage.get/set/delete/list` API
for persistence. It does not exist on a real website. `src/storage-shim.js`
recreates the exact same method signatures backed by `localStorage`, and is
imported (for its side effect of attaching `window.storage`) at the very top
of `src/main.jsx`, before `App.jsx` ever runs. This meant **zero changes**
were needed to the actual 8,000+ lines of app logic — every
`window.storage.get(...)` call throughout the app just works against the
shim without modification.

**The real limitation this introduces**: `localStorage` is per-browser,
per-device. Two team members on two different computers each get their own
disconnected copy of the data — this is NOT a shared team database. See
"Most important next step" below.

### 2. Claude API calls → a backend proxy (server/server.js)

Inside Claude.ai, `fetch('https://api.anthropic.com/v1/messages', ...)`
works with no API key because Claude.ai injects one and proxies the call.
Outside that sandbox, this call would fail with a 401, and even if you tried
to add a key directly in the frontend code, **that key would be visible to
anyone who views the page source** — a real, serious security problem, not
a hypothetical one.

Fixed by: the frontend now calls `/api/claude` (a relative path) instead of
Anthropic's API directly. `server/server.js` is a small Express app that
receives that call, adds the REAL API key (read from the
`ANTHROPIC_API_KEY` environment variable, never hardcoded), forwards to
Anthropic, and returns the response. The key only ever exists server-side.

**Two ways to run this in production** (both documented in `web.config` /
`server/web.config` with full comments):
- Run `node server.js` as a standalone always-on process (via NSSM or PM2 on
  Windows), with IIS reverse-proxying `/api/*` to it via URL Rewrite + ARR.
- Host `/server` as its own IIS application via the `iisnode` module, so IIS
  supervises the Node process directly.

**Simpler alternative to ARR**: if installing Application Request Routing
feels like overkill, you can skip the IIS-level proxy rule entirely. Just
change the one fetch call in `src/App.jsx` (search for `callClaudeRaw`) from
`fetch('/api/claude', ...)` to the backend's full address, e.g.
`fetch('http://your-server:8787/api/claude', ...)`, and add permissive CORS
on the backend for your frontend's domain (already scaffolded in
`server.js` via the `cors` package — currently wide open, tighten it to
your actual domain before going live). Rebuild the frontend after this change.

## Everything else in the app (verified working, unchanged)

All of the following was built and tested during the original Claude.ai
session, and the standalone build was verified to compile and run correctly
before handoff (see "Verification done" at the bottom). None of it needed
adaptation beyond the two items above.

### Data model — one case record

```
complaint_no, complaint_no_confidence ("high"/"low", Agent 1's own read-confidence),
complaint_date, authority, authority_type (LEA/MHA/Cyber Cell/Bank Notice/
  Income Tax Notice/Statutory Notice/Police Notice/Other — user-managed list),
category, utr, payment_id, account_no, mule_layer (money-trail hop number,
  e.g. NCRP's "Layer : 9"), amount (= "disputed amount" once a company/
  merchant match exists — see below), city, state, police_station,
  mobile_number, merchant_id, merchant_name, merchant_claimant (who's
  claiming the transaction), remarks
year, month (derived from complaint_date)
status: Pending / Investigation / Bank Follow-up / Lien Marked /
  NOC Received / Closed
archived (bool)
unique_id (sequential integer, 1/2/3/... — the PRIMARY key for the database/
  Excel purposes; complaint_no is the SECONDARY/human-facing identifier —
  see "Unique ID" section below)
lien_amount, lien_status (Active/Released), lien_id, notice_duration_days
  (default 90), lien_marked_at — collectively labeled "Merchant Lien" in the UI
approval_status: Not reviewed / Pending Checker review / Approved / Rejected
maker_name, checker_name, checker_score, checker_verdict, checker_auto_fixed[],
  checker_issues[], checker_summary
company_account_match ({id, label} | null)
merchant_match ({id, merchant_name, lien_status} | null)
files[] — see "File naming convention" below
history[] — full audit trail, many event types (see HistoryEvent in App.jsx)
created_at, updated_at
```

### The two AI agents

- **Agent 1 ("Maker")** — `buildExtractionPrompt()` in App.jsx. Reads one
  file/image/text and returns all case fields as JSON. Critically, this
  prompt is rebuilt fresh on every call with the team's CURRENT registered
  authority types, company names, and company account last-6-digit suffixes
  baked in — so it can actively look for the team's own accounts/companies
  in a document instead of extracting blindly. Also does its own
  self-assessment of how confidently it read the complaint number
  (`complaint_no_confidence`).
- **Agent 2 ("Checker")** — `callAgent2Checker()`. Audits Agent 1's
  extraction. Silently auto-fixes small formatting issues, surfaces at most
  3 genuine judgment calls to a human, and specifically re-verifies the
  complaint number, cross-checks disputed-amount-vs-total-amount
  consistency, and pays extra attention when a company account or merchant
  match is present.

### Auto-save vs. needs-a-human

Every new case goes through `evaluateForAutoSave()` (App.jsx). A case saves
itself automatically UNLESS any of these are true, in which case it stops
and shows the human a review screen:
- No complaint number (evidence-only / can't identify the case yet)
- Agent 1 wasn't confident it read the complaint number correctly
- Agent 2 didn't come back with a clean auto-approval
- It matches (or an AI reasoning pass confirms it's linked to) an existing case

This applies per-case even within a batch upload — a batch of 10 files can
auto-save 7 clean ones and only surface the 3 that need a decision.

### Company Accounts & Merchant registries

Two separate registries the team manages themselves (Registries / Company
Accounts pages):
- **Company Accounts** — the team's OWN bank accounts. Deliberately
  security-conscious: only the last 6 digits are ever stored (full number
  masked immediately on entry), matched against extracted account numbers by
  last-6-digit AND against a `company_name` field (fuzzy-matched — strips
  "Private/Pvt/Limited/Ltd" etc. before comparing, since the same company
  routinely appears worded differently across documents). Supports single
  entry, batch paste (`Label | Account | Company Name` format), and
  AI-extraction from an uploaded file. Fully editable (not just add/delete).
- **Merchants** — entities encountered IN cases (not the team's own money),
  so auto-tracking is lower-risk: the registry auto-updates itself (new
  merchant auto-registered, claimant name auto-updated) whenever a matching
  case is saved. The reverse direction also works: manually changing a
  merchant's lien status in the registry propagates to every case matching
  that merchant.

When either match is found, the case's `amount` field is deterministically
overridden to the disputed/lien amount (not the complaint's total fraud
figure, which can span huge multi-hop money trails) — this is enforced in
code (`buildNewRecord`/`performAttach`), not left to the AI's judgment alone.

### File naming convention (`renameFilesForCase()`)

Every file attached to a case gets renamed to
`{complaint_no}_{document_type}[_n].ext` — e.g. `32902260012534_evidence_1.pdf`,
with `_n` only appended when there's more than one file of the same
document type on that case. Re-runs on the FULL file list any time it
changes (attaching a new file, merging cases), since adding a second
evidence file means the first one now needs a "_1" it didn't have before.
The original uploaded filename is preserved under `original_name` and shown
as a tooltip wherever files are listed — never actually discarded.

### File byte persistence (`fileBlobStore`, `restoreBlobsFromStorage()`)

Files are stored in-memory (fast) AND persisted as base64 via
`window.storage` (survives a page reload), up to `BLOB_PERSIST_SIZE_LIMIT`
(~3.7MB per file — base64 inflates size ~33%, and the original
`window.storage` had a hard 5MB-per-key ceiling). On load, every file hash
referenced by any case gets checked against persisted storage and restored
into memory automatically. **Important for the localStorage version**:
`localStorage`'s real-world quota (5–10MB, TOTAL across the whole browser
origin, not per-key) is more restrictive than the per-key assumption baked
into `BLOB_PERSIST_SIZE_LIMIT` — a team with several large attached PDFs
will hit this ceiling faster than they would have inside Claude.ai. This is
the single clearest signal that file storage needs to move to a real
backend/disk soon (see "Most important next step").

### Exports

- **Excel** (`exportToExcel()`) — 4 sheets: Master Data (all fields
  including Unique ID as the first column, Merchant Lien fields, and a real
  clickable **hyperlink** in the Files column pointing to
  `data/files/Year/Month/ComplaintNo/` — this doesn't resolve to anything
  live yet since there's no real file server, but it's structured and ready
  for the moment one exists at that path), Archive, Audit Trail, Lien
  Tracker.
- **ZIP** (`exportAsZip()`) — a hand-built ZIP writer (no `jszip` dependency
  available in the original Claude.ai environment, so this implements the
  ZIP binary format — CRC32 + local/central-directory headers — from
  scratch; tested independently against the real `unzip` command during
  development and confirmed byte-correct). Organizes every case's actual
  attached files into `Year/Month/ComplaintNo/` folders, matching the Excel
  hyperlink's path convention exactly (both share `caseFolderPath()`).
  Files whose bytes aren't available this session (too large to have been
  persisted, or from before this persistence existed) are skipped and
  reported to the user afterward, not silently dropped.

### Everything else, briefly

Dashboard (KPI cards with real per-metric trend sparklines — four different
chart styles, not just four colors on the same shape — plus category and
authority-type breakdown charts, a case-volume bar chart), Master Data
(single continuous filterable/paginated table — not grouped into separate
tables per month), Checker Queue, Lien Tracker, Duplicate Records (AI
reasoning layer double-checks flagged matches before ever suggesting a
merge, specifically to avoid wrongly merging two different victims who
happen to share a mule account), Archive (parked/unidentified files, fully
openable with remarks, attach-to-existing-case, or promote-to-new-case),
Settings. Visual design deliberately reworked to match a specific reference
UI the user provided partway through (pastel KPI cards, dropdown-style
filters, dot-pill categories, dark sidebar) rather than a generic look.

## Known limitations / honest gaps (in priority order)

1. **Most important next step: this is single-browser, not multi-user.**
   `localStorage` means each team member's browser has its own disconnected
   data. A real team tool needs a real backend + database (Node/Express +
   SQLite or Postgres was the original plan, sketched early in this
   project — a REST API with roughly the same get/set/delete/list shape as
   `storage-shim.js` would let that swap happen without touching the 8,000+
   lines of `App.jsx` logic, only the shim). This is the single highest-
   value thing to build next if this becomes a real multi-person tool.
2. **File storage doesn't scale.** Base64-in-localStorage works for modest
   trial use but isn't a real file storage strategy. A real backend would
   write files to actual disk (or object storage) and serve them by URL —
   at which point the Excel hyperlink and the Files column stop being
   placeholders and just work.
3. `window.open()` is used nowhere critical, but a few code comments
   reference it being blocked "in this sandbox" (a Claude.ai-specific
   quirk) — outside Claude.ai it would actually work fine. Not broken, just
   an unnecessary workaround (an in-page viewer modal instead of a new
   tab) that's no longer strictly needed. Low priority to change since the
   current behavior is still fully functional.
4. The frontend build produces one large JS bundle (~1MB, ~315KB gzipped) —
   Vite warns about this. Not an error, just worth code-splitting later if
   load time on a slow connection matters (`recharts` and `xlsx` are the
   biggest contributors and are natural candidates for dynamic `import()`).

## Verification done before handoff

- `npm install` — frontend dependencies installed cleanly.
- `npm run build` — real Vite production build completed with zero errors,
  produced actual `dist/index.html` + working compiled CSS (confirming
  Tailwind's utility classes, which the app genuinely uses, compiled
  correctly) + bundled JS.
- `server/npm install` — zero vulnerabilities.
- `node --check server/server.js` — valid syntax.
- Started the server for real and confirmed it logs its expected startup
  messages (including correctly warning when `ANTHROPIC_API_KEY` isn't set).

**Not yet done**: an actual live IIS deployment (no Windows/IIS environment
available in the session this was built in) — the `web.config` files are
correct per Microsoft's documented ARR/iisnode configuration shape, but
haven't been tested against a real IIS instance. Test on a real server
before considering this production-ready, and expect to iterate on the
`web.config` rewrite rules if IIS's specific version/module setup behaves
differently than documented.
