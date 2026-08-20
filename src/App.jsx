import React, { useState, useEffect, useMemo, useRef } from 'react';
import * as XLSX from 'xlsx';
import {
  Upload, Search, X, FileText, ExternalLink, Loader2, ShieldCheck, AlertTriangle,
  Trash2, Paperclip, History, Edit3, GitMerge, FilePlus, ArrowRight, Info, Zap, ChevronDown, ChevronUp,
  LayoutDashboard, Database, Archive as ArchiveIcon, TrendingUp, Clock, IndianRupee, Plus, CircleDot,
  Copy, SlidersHorizontal, Download, RotateCcw, ToggleLeft, ToggleRight, Key, UserCheck, ArchiveRestore, Landmark, BookOpen,
  CheckCircle2, Filter, ChevronLeft, ChevronRight, Folder,
} from 'lucide-react';
import { PieChart, Pie, Cell, ResponsiveContainer, BarChart, Bar, XAxis, YAxis, Tooltip, CartesianGrid } from 'recharts';

// ============================================================================
// Palette + constants
// ============================================================================

const P = {
  paper: '#FBFAF7', ink: '#141210',
  officer50: '#F0F3F7', officer100: '#DBE2EB', officer200: '#B3C1D4',
  officer400: '#5B7AA0', officer600: '#2C4A70', officer700: '#1E3A5F',
  officer800: '#152B47', officer900: '#0D1B2E',
  alert: '#B45309', alertHover: '#92400E',
  danger: '#B91C1C', warn: '#B45309', subtle: '#EDE9DF',
  // Soft pastel accents — used for KPI cards and status pills, reference-matched
  lavender: { bg: '#EEF0FD', border: '#DCE0FB', text: '#4F46E5', line: '#6366F1' },
  peach:    { bg: '#FEF3E8', border: '#FCE4CB', text: '#B45309', line: '#F59E0B' },
  teal:     { bg: '#EAF7F7', border: '#D3EEED', text: '#0F766E', line: '#14B8A6' },
  mint:     { bg: '#E9F8F0', border: '#D1F0E0', text: '#047857', line: '#10B981' },
  rose:     { bg: '#FDEDF0', border: '#FBDCE3', text: '#BE123C', line: '#F43F5E' },
};

const MONO = 'ui-monospace, SFMono-Regular, Menlo, monospace';
const MONTHS = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];

const CATEGORIES = [
  'Financial Fraud', 'Stock Trading Scam', 'Phishing / Vishing', 'Investment Fraud',
  'Crypto Fraud', 'OTP Scam', 'Fake Loan App', 'Social Media Cyber Crime',
  'Identity Theft', 'Job Scam', 'Other',
];

const STATUSES = ['Pending', 'Investigation', 'Bank Follow-up', 'Lien Marked', 'NOC Received', 'Closed'];

// Authority TYPE is a user-managed classification (distinct from the free-text
// `authority` field, which names the specific institution e.g. "Cyber Crime PS
// BKC Mumbai"). These seed defaults; the team can add their own via the
// Registries page, and the extraction prompt is rebuilt with whatever's
// currently registered so Agent 1 classifies against the live list.
const DEFAULT_AUTHORITY_TYPES = ['LEA', 'MHA', 'Cyber Cell', 'Police Notice', 'Bank Notice', 'Income Tax Notice', 'Statutory Notice', 'Other'];

const MERCHANT_LIEN_STATUSES = ['None', 'Requested', 'Active', 'Released'];

const DEFAULT_NOTICE_DURATION_DAYS = 90;

// Maker/Checker — Agent 1 (Maker) proposes a record, Agent 2 (Checker) audits it
// before it counts as approved. Mirrors standard banking/compliance controls.
const APPROVAL_STATUSES = ['Not reviewed', 'Pending Checker review', 'Approved', 'Rejected'];
const MAKER_NAME = 'Agent 1 (Maker AI)';
const CHECKER_NAME = 'Agent 2 (Checker AI)';

// Per-FILE classification — a single case can have several files (original
// complaint, a later closure notice, evidence screenshots), each classified
// independently. This is deliberately file-level, not a case-level field.
const DOCUMENT_TYPE_STYLES = {
  'Complaint Copy':            { bg: '#DBEAFE', fg: '#1E40AF' },
  'Closure / Unfreeze Notice': { bg: '#D1FAE5', fg: '#065F46' },
  'Lien / Freeze Notice':      { bg: '#FEE2E2', fg: '#991B1B' },
  'NOC':                       { bg: '#E0E7FF', fg: '#3730A3' },
  'Bank Reply / Advisory':     { bg: '#FEF3C7', fg: '#92400E' },
  'Evidence':                  { bg: '#FCE7F3', fg: '#9F1239' },
  'Court Order':                { bg: '#EDE9FE', fg: '#5B21B6' },
  'Other Authority Notice':    { bg: '#F1F5F9', fg: '#334155' },
  'Unknown':                    { bg: '#F1F5F9', fg: '#64748B' },
};

// Fields that require the double-confirm on edit
const CRUCIAL_FIELDS = ['complaint_no', 'utr', 'payment_id', 'account_no'];

// Fields shown in the diff — matches EXTRACTED_FIELDS
const EXTRACTED_FIELDS = [
  'complaint_no', 'complaint_date', 'authority', 'authority_type', 'category', 'utr', 'payment_id',
  'account_no', 'mule_layer', 'amount', 'city', 'state', 'police_station', 'mobile_number',
  'merchant_id', 'merchant_name', 'merchant_claimant', 'remarks',
];

// Lien-specific fields — tracked separately from the core extracted fields,
// since a lien can be marked/released independently of the underlying complaint.
const LIEN_FIELDS = ['lien_amount', 'lien_status', 'lien_id', 'notice_duration_days', 'lien_marked_at'];

const FIELD_LABELS = {
  unique_id: 'Unique ID',
  complaint_no: 'Complaint no', complaint_date: 'Date', authority: 'Authority',
  authority_type: 'Authority type', complaint_no_confidence: 'Ack no. confidence',
  category: 'Category', utr: 'UTR', payment_id: 'Payment ID',
  account_no: 'Account no', mule_layer: 'Layer', amount: 'Disputed amount', city: 'City', state: 'State',
  police_station: 'Police station', mobile_number: 'Mobile',
  merchant_id: 'Merchant ID', merchant_name: 'Merchant name', merchant_claimant: 'Claimed by',
  remarks: 'Remarks', status: 'Status',
  lien_amount: 'Merchant lien amount', lien_status: 'Merchant lien status', lien_id: 'Merchant lien ID',
  notice_duration_days: 'Notice validity (days)', lien_marked_at: 'Merchant lien marked on',
  approval_status: 'Approval status', maker_name: 'Maker', checker_name: 'Checker',
};

// ============================================================================
// ORIGINAL — verbose extraction prompt. Kept for reference/revert; the
// compact version below carries the exact same rules with far fewer tokens.
// ============================================================================
// function buildExtractionPrompt(authorityTypes, companyNames, companyAccountSuffixes) {
//   const typesList = (authorityTypes && authorityTypes.length > 0 ? authorityTypes : DEFAULT_AUTHORITY_TYPES)
//     .map((t) => `"${t}"`).join(', ');
//   const companyList = (companyNames && companyNames.length > 0) ? companyNames.map((n) => `"${n}"`).join(', ') : null;
//   const suffixList = (companyAccountSuffixes && companyAccountSuffixes.length > 0) ? companyAccountSuffixes.map((s) => `"${s}"`).join(', ') : null;
//   const companySection = (companyList || suffixList)
//     ? `\n\nIMPORTANT — the team has registered these as THEIR OWN company accounts.${companyList ? ` Company names: ${companyList}.` : ''}${suffixList ? ` Account numbers are stored securely as only the LAST 6 DIGITS: ${suffixList}.` : ''} Before extracting account_no/amount/lien_amount, actively check the WHOLE document for either signal — do not stop after reading the main complaint/transaction section:
//   - Check every account number in the document — including in any long secondary table such as an "Action Taken by bank", transaction trail, or money-layering table that lists many accounts one after another — for one ending in a registered 6-digit suffix above. These tables can run to dozens or hundreds of rows with NO company name attached to most of them; a bare "Money Transfer to [Bank], account [number]" row with no name is exactly where this matters most, and is easy to miss if you stop scanning once you've extracted the primary/first-mentioned account.
//   - Separately, check whether any registered company name appears anywhere — as an account holder, a merchant, or a settlement party.
//   A document usually has several different parties with their own numbers (the victim's own source account, one or more mule/intermediary accounts in a money trail, and/or a merchant/company settlement) — these are NOT interchangeable. If EITHER signal above matches a specific row/account anywhere in the document, even far down a long trail table, extract account_no as THAT specific number (copy it exactly as printed) and set amount/lien_amount from that same row/context if given — not the victim's source account, and not a different, unrelated party's larger or earlier-appearing figure. If neither signal matches anywhere, extract account_no/amount/lien_amount for whichever account is most central to the fraud narrative, as usual.`
//     : '';
//   return `You are an expert extraction engine for Indian cyber crime complaint documents. You will be given a document, image, or text — typically an NCRP acknowledgement, cyber cell notice, bank lien notice under Section 91 CrPC / 94 BNSS, WhatsApp complaint screenshot, or victim narrative.${companySection}
//
// Extract the fields below and return ONLY a single valid JSON object with these keys (use null when a field is genuinely not present — do NOT invent values):
//
// - complaint_no (string)          — official acknowledgement / complaint / FIR number. This is the single most
//     important field in the whole document — a case can never be found or matched again if this is wrong. Read
//     it twice before answering. Copy every digit/character exactly as printed, in order, with nothing dropped
//     from either end (acknowledgement numbers are frequently long, and OCR/handwriting commonly drops a leading
//     or trailing digit — check specifically for that). If the number appears more than once in the document
//     (header, footer, subject line, a repeated reference), cross-check that all instances agree; if they don't,
//     extract the one that appears in the primary "Acknowledgement No." / "Complaint No." / "Ack. Number" field,
//     not an appended remark. If you are not confident you captured every character correctly, still extract
//     your best reading (do not return null just because it's hard) but mention the uncertainty in
//     complaint_no_confidence below.
// - complaint_no_confidence (string) — "high" if you clearly read every character once, cleanly. "low" if the
//     source was blurry/handwritten/low-resolution, the number was oddly formatted, or you had to infer any part
//     of it. null if complaint_no itself is null.
// - complaint_date (string)        — in strict YYYY-MM-DD format
// - authority (string)             — the SPECIFIC institution named, e.g. "MHA NCRP Portal", "Cyber Crime PS BKC Mumbai", "FIU-IND"
// - authority_type (string)        — classify the authority above into exactly one of the team's registered types: ${typesList}. Pick "Other" (or whichever catch-all is in the list) if none fit.
// - category (string)              — one of: "Financial Fraud", "Stock Trading Scam", "Phishing / Vishing", "Investment Fraud", "Crypto Fraud", "OTP Scam", "Fake Loan App", "Social Media Cyber Crime", "Identity Theft", "Job Scam", "Other"
// - utr (string)                   — UTR / bank transaction reference (typically 12 digits)
// - payment_id (string)            — UPI transaction ID / payment gateway ID
// - account_no (string)            — target/mule bank account number (10–18 digits)${companyList ? ' — see the registered-company note above; prioritize THAT party\'s account if named' : ''}
// - mule_layer (number)            — in NCRP fraudulent-transaction tables, mule accounts are often labeled
//     "Layer : N" (e.g. "Layer : 9") showing how many hops this account sits at in the money trail. Extract N as
//     a plain number if a "Layer" label appears anywhere near the account details. null if no layer is mentioned
//     — do NOT guess a layer number from context, only extract it if the document literally states one.
// - amount (number)                — amount in INR as a plain number (no commas, no ₹ symbol). This is treated as
//     the case's "disputed amount" in the app whenever it involves the team's own company/merchant — the
//     deterministic rule downstream sets it to whatever you extract as lien_amount in that situation, so extract
//     it as accurately as you can for that specific party.${companyList ? ' If a registered company name or account is involved anywhere in the document (see above), extract amount as that specific party\'s transaction figure, not a different party\'s.' : ''}
// - lien_amount (number)           — NCRP "Fraudulent Transaction Details" tables often show a "Disputed: X" value
//     against a specific transaction — this is the amount actually put on hold/frozen for that transaction, not
//     just the total fraud amount. Extract that disputed figure as lien_amount whenever a "Disputed" amount
//     appears. Cross-check against the "Action Taken" section if present — text like "Transaction put on hold",
//     "LIEN MARKED", or a lien ID confirms the same amount is genuinely frozen, not just claimed. null if no
//     disputed/held amount is shown anywhere — never invent one from the total fraud amount alone.${companyList ? ' If several disputed amounts appear for different parties, extract the one tied to the registered company\'s row specifically.' : ''}
// - lien_id (string)               — a specific lien/hold reference (e.g. "LIEN MARKED WITH LIEN ID BI33565862" →
//     extract "BI33565862"). null if no such reference ID is given, even if a lien/hold is otherwise mentioned.
// - lien_marked_at (string)        — YYYY-MM-DD date the lien/hold was recorded, from the Action Taken section's
//     own date (not the original complaint date), only if that section explicitly confirms the hold/lien. null
//     if you can't find a specific date tied to the lien action itself.
// - city (string)
// - state (string)                 — full Indian state name, no abbreviations
// - police_station (string)        — specific police station or cyber cell division
// - mobile_number (string)         — victim or fraud mobile if present
// - merchant_id (string)           — merchant / VPA identifier if present
// - merchant_name (string)         — the merchant's business name if given (e.g. remarks mentioning
//     "Merchant Name: QUICKSUN TECHNOLOGIES PRIVATE LIMITED"). null if no merchant name is stated.
// - merchant_claimant (string)     — the name of whoever is claiming/asserting this specific transaction as
//     legitimate (a merchant representative, business name, or named individual disputing the fraud claim) —
//     only if the document explicitly names a claimant. null if no such claim or claimant name appears.
// - remarks (string)               — 1–2 sentence summary of what happened
// - document_type (string)         — classify THIS SPECIFIC FILE (not the case as a whole) as exactly one of:
//     "Complaint Copy"            — the ORIGINAL document that OPENS the case: an NCRP acknowledgement or FIR,
//                                    filed BY or ON BEHALF OF the victim, that introduces a fresh complaint/ack
//                                    number, victim details, and (usually) a suspect/transaction table. If this
//                                    document is what gave the case its complaint_no for the first time, it's this.
//     "NOC"                       — a No Objection Certificate: a short, formal letter where an authority
//                                    explicitly states it has NO OBJECTION to something — releasing a hold,
//                                    closing an inquiry, clearing a party — usually contains the literal phrase
//                                    "No Objection" or "NOC", addressed to a specific bank/party, and issued AFTER
//                                    the original complaint, referencing its ack/complaint number rather than
//                                    introducing a new one.
//     "Closure / Unfreeze Notice" — similar timing/purpose to an NOC (issued after the original complaint, about
//                                    releasing a frozen account) but does NOT use "No Objection" language —
//                                    instead says things like "unfrozen", "release the hold", "no complicity",
//                                    "hence the said account shall be unfrozen". If it says "No Objection" or
//                                    "NOC" anywhere, prefer classifying it as NOC instead of this category.
//     "Lien / Freeze Notice"      — a notice marking/freezing an account under Section 91 CrPC / 94 BNSS
//     "Bank Reply / Advisory"     — general bank correspondence, transaction reports, or advisory replies
//     "Evidence"                  — WhatsApp/Telegram screenshots, chat logs, or other supporting evidence
//     "Court Order"               — a judicial or magistrate order
//     "Other Authority Notice"    — any other official notice that doesn't fit the above
//     "Unknown"                   — genuinely unclear from the content
// - document_type_reason (string)  — one short phrase citing the specific evidence for your document_type choice (e.g. "letter says account shall be unfrozen"); null if document_type is "Unknown"
//
// Return nothing but the JSON object. No prose. No markdown fencing.`;
// }

// ============================================================================
// NEW — compact extraction prompt. Same rules as the original above, rewritten
// densely to cut input tokens on every Agent 1 call (this prompt is sent with
// EVERY document, so its length is pure per-call overhead).
// ============================================================================
function buildExtractionPrompt(authorityTypes, companyNames, companyAccountSuffixes) {
  const typesList = (authorityTypes && authorityTypes.length > 0 ? authorityTypes : DEFAULT_AUTHORITY_TYPES)
    .map((t) => `"${t}"`).join(', ');
  const companyList = (companyNames && companyNames.length > 0) ? companyNames.map((n) => `"${n}"`).join(', ') : null;
  const suffixList = (companyAccountSuffixes && companyAccountSuffixes.length > 0) ? companyAccountSuffixes.map((s) => `"${s}"`).join(', ') : null;
  const companySection = (companyList || suffixList)
    ? `\n\nCOMPANY ACCOUNTS TO WATCH FOR:${companyList ? ` names: ${companyList}.` : ''}${suffixList ? ` last-6-digit suffixes: ${suffixList}.` : ''} Scan the WHOLE document — including long "Action Taken by bank" / money-trail tables with many unlabeled accounts — for either signal, not just the first/primary account mentioned. A document usually has several parties (victim's source account, mule/intermediary accounts, a merchant/company settlement) — these are NOT interchangeable. If either signal matches a specific row anywhere, extract account_no/amount/lien_amount from THAT row (exact digits, that row's figures) instead of the victim's account or an unrelated party's. Otherwise extract for the account most central to the fraud narrative.`
    : '';
  return `You are a transcription assistant for an authorized bank compliance and investigation unit. The team receives official law-enforcement correspondence (NCRP acknowledgements, cyber cell notices, Section 91 CrPC / 94 BNSS lien/freeze notices, bank replies, and photographs or screenshots of these) and must log the printed reference details into an internal case tracker.

Your task is strictly transcription of reference data already printed or written on the document — complaint numbers, transaction references, account numbers, dates, and the issuing authority. You are not identifying, profiling, or researching any person, and you must not infer anything not visibly present on the document. Source images are frequently informal: phone photos of monitors, handwritten notes, sticky notes, and screenshots. Transcribe these the same as formal letterheads.${companySection}

Return ONLY one JSON object with these keys. Use null when a field is genuinely absent — never invent values.

complaint_no (string) — the official acknowledgement / complaint / FIR number. CRITICAL: a case can't be found again if this is wrong. Copy every character exactly, in order, checking the start/end aren't dropped. If it appears more than once, values must agree — prefer the primary "Acknowledgement/Complaint No." field over a stray remark. Always give your best reading even if uncertain; never return null just because it's hard to read.
complaint_no_confidence ("high"|"low"|null) — "low" if the source was blurry/handwritten/oddly formatted or any part was inferred; null only if complaint_no itself is null.
complaint_date (YYYY-MM-DD)
authority (string) — the specific institution named, e.g. "MHA NCRP Portal", "Cyber Crime PS BKC Mumbai".
authority_type — exactly one of: ${typesList}. Use the catch-all/"Other" if none fit.
category — one of: Financial Fraud, Stock Trading Scam, Phishing / Vishing, Investment Fraud, Crypto Fraud, OTP Scam, Fake Loan App, Social Media Cyber Crime, Identity Theft, Job Scam, Other.
utr (string|null) — bank transaction reference, typically 12 digits.
payment_id (string|null) — UPI / payment gateway transaction ID.
account_no (string|null) — target/mule account, 10–18 digits.${companyList ? ' Prioritize the registered company\'s account if the note above applies.' : ''}
mule_layer (number|null) — only if the document literally shows "Layer : N" near the account details; never infer a hop count from context.
amount (number|null) — INR as a plain number, no commas/symbol. Drives the case's "disputed amount" whenever the registered company is involved.${companyList ? ' If the company/account note applies, use that party\'s figure.' : ''}
lien_amount (number|null) — the "Disputed: X" figure tied to a specific transaction in NCRP tables, not the total fraud amount. Cross-check against an "Action Taken" section (hold/lien language, lien ID) if present. null if no disputed/held figure is shown anywhere.${companyList ? ' If multiple parties have disputed amounts, use the one on the registered company\'s row.' : ''}
lien_id (string|null) — a specific lien/hold reference ID (e.g. "LIEN MARKED WITH LIEN ID BI33565862" → "BI33565862"); null if a lien/hold is mentioned with no ID.
lien_marked_at (YYYY-MM-DD|null) — date of the Action Taken section's own lien/hold entry (not the original complaint date); null if no such date is stated.
city (string|null), state (string|null, full name not abbreviated), police_station (string|null), mobile_number (string|null), merchant_id (string|null)
merchant_name (string|null) — business name if stated (e.g. "Merchant Name: QUICKSUN TECHNOLOGIES PRIVATE LIMITED").
merchant_claimant (string|null) — name of whoever explicitly disputes this specific transaction as legitimate.
remarks (string) — 1–2 sentence summary of what happened.
document_type — classify THIS FILE (not the case as a whole) as exactly one of:
  "Complaint Copy" — the original filing that opens the case (NCRP ack/FIR), introducing a fresh ack/complaint number plus victim/suspect details.
  "NOC" — formal letter explicitly using "No Objection"/"NOC" language, issued after the original complaint, referencing its number.
  "Closure / Unfreeze Notice" — same timing/purpose as NOC but without "No Objection" wording (e.g. "shall be unfrozen", "no complicity"). Prefer NOC if that phrase appears anywhere.
  "Lien / Freeze Notice" — marks/freezes an account under Section 91 CrPC / 94 BNSS.
  "Bank Reply / Advisory" — general bank correspondence, transaction reports, advisories.
  "Evidence" — chat screenshots/logs or other supporting evidence.
  "Court Order" — a judicial/magistrate order.
  "Other Authority Notice" — any other official notice that doesn't fit above.
  "Unknown" — genuinely unclear from the content.
document_type_reason (string|null) — one short phrase citing the evidence for document_type (e.g. "letter says account shall be unfrozen"); null if document_type is "Unknown".

Output: the JSON object only. No prose, no markdown fencing.`;
}

const EMPTY_FIELDS = Object.fromEntries(EXTRACTED_FIELDS.map((k) => [k, null]));

// ============================================================================
// Helpers
// ============================================================================

function fileToBase64(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result.split(',')[1]);
    reader.onerror = () => reject(new Error('Failed to read file'));
    reader.readAsDataURL(file);
  });
}

// ============================================================================
// PDF routing — decides HOW a PDF is delivered to the model
// ============================================================================
//
// Why this exists: a PDF cannot be sent to OpenAI inline, so it has to be
// uploaded to the Files API and referenced by file_id. OpenAI then re-renders
// each page into its own image at a resolution we don't control. For a scanned
// document that downscaling destroys long digit strings — a 14-digit
// acknowledgement number came back as a 16-digit invention, because once the
// pixels are gone the model can only produce a number of the right *shape*.
// The identical scan, sent through the image path instead, extracted perfectly.
//
// So: if the PDF carries its own usable text layer, keep the existing Files API
// route (the model reads real characters — nothing to misread). If it doesn't,
// render the pages here at a resolution WE choose and send them as images.
//
// Everything in this section is local browser work — no API calls, no tokens.

const PDF_RENDER_MAX_EDGE = 2200; // px on the long edge — enough for 300dpi A4 text
const PDF_RENDER_MAX_PAGES = 8;   // guard against a huge PDF becoming a huge request

// Loaded on first use only, so a text-layer PDF never pays to download the
// pdf.js worker bundle.
let pdfjsPromise = null;
function getPdfjs() {
  if (!pdfjsPromise) {
    pdfjsPromise = (async () => {
      const pdfjs = await import('pdfjs-dist');
      const workerUrl = (await import('pdfjs-dist/build/pdf.worker.min.mjs?url')).default;
      pdfjs.GlobalWorkerOptions.workerSrc = workerUrl;
      return pdfjs;
    })();
  }
  return pdfjsPromise;
}

async function loadPdf(file) {
  const pdfjs = await getPdfjs();
  const buf = await file.arrayBuffer();
  return pdfjs.getDocument({ data: buf }).promise;
}

/** Concatenates every page's embedded text. Empty string for a pure scan. */
async function extractPdfText(pdf) {
  let out = '';
  const pages = Math.min(pdf.numPages, PDF_RENDER_MAX_PAGES);
  for (let i = 1; i <= pages; i++) {
    const page = await pdf.getPage(i);
    const content = await page.getTextContent();
    out += content.items.map((it) => it.str).join(' ') + '\n';
  }
  return out;
}

// Characters that legitimately appear in these documents. Anything outside this
// set in quantity means the PDF's fonts have no usable ToUnicode map, so the
// "text" decodes to junk like `{:r}it$l;i6n!r tldi:rli*` — which several Indian
// government portal PDFs in this corpus do.
const PDF_TEXT_ALLOWED = /[A-Za-z0-9 .,:;/()#&@\-'"\n\r\t]/;
const PDF_TEXT_KEYWORDS = ['acknowledg', 'complaint', 'police', 'bank', 'account',
  'date', 'fraud', 'notice', 'station', 'amount', 'cyber', 'lien'];

/**
 * Three cheap checks, all must pass, before we trust a PDF's own text layer.
 * A plain "did we get any characters?" test is NOT enough — the garbled PDFs
 * return ~1100 characters of nonsense and would sail through it.
 */
function isUsableTextLayer(text) {
  if (text.replace(/\s/g, '').length < 200) return { usable: false, reason: 'no real text layer (scanned page)' };
  let junk = 0;
  for (const ch of text) if (!PDF_TEXT_ALLOWED.test(ch)) junk++;
  const ratio = junk / Math.max(text.length, 1);
  if (ratio > 0.15) return { usable: false, reason: `garbled font encoding (${Math.round(ratio * 100)}% unreadable characters)` };
  const hits = PDF_TEXT_KEYWORDS.filter((k) => text.toLowerCase().includes(k)).length;
  if (hits < 3) return { usable: false, reason: `text decodes to nonsense (only ${hits} recognisable words)` };
  return { usable: true, reason: `clean text layer (${hits} recognisable words)` };
}

/** Renders each page to a JPEG at a resolution we control. */
async function renderPdfToImages(pdf) {
  const images = [];
  const pages = Math.min(pdf.numPages, PDF_RENDER_MAX_PAGES);
  for (let i = 1; i <= pages; i++) {
    const page = await pdf.getPage(i);
    const base = page.getViewport({ scale: 1 });
    // A PDF page is measured in points (A4 ≈ 595×842), so this scales every
    // page to the same PDF_RENDER_MAX_EDGE on its long edge regardless of
    // page size — a predictable payload rather than one that varies per file.
    const viewport = page.getViewport({ scale: PDF_RENDER_MAX_EDGE / Math.max(base.width, base.height) });
    const canvas = document.createElement('canvas');
    canvas.width = Math.round(viewport.width);
    canvas.height = Math.round(viewport.height);
    const ctx = canvas.getContext('2d');
    // PDF pages have a transparent background; JPEG has no alpha, so without
    // this the page would flatten to black and swallow the text.
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    // `canvas` (not `canvasContext`) is the supported parameter in pdf.js v6.
    await page.render({ canvas, viewport, background: '#FFFFFF' }).promise;
    images.push({
      media_type: 'image/jpeg',
      data: canvas.toDataURL('image/jpeg', 0.92).split(',')[1],
      width: canvas.width,
      height: canvas.height,
    });
    canvas.width = 0; canvas.height = 0; // release the backing store early
  }
  return images;
}

/**
 * Single entry point used by both extraction paths. Returns the content blocks
 * for a PDF, choosing the route per the rules above.
 *
 * Falls back to the original Files API route on any pdf.js failure — a broken
 * PDF should degrade to the old behaviour, never break the upload.
 */
async function buildPdfContent(file, promptText) {
  const LABEL = `PDF ROUTE · ${file.name}`;
  const b64 = await fileToBase64(file);
  const filesApiRoute = [
    { type: 'document', source: { type: 'base64', media_type: 'application/pdf', data: b64 } },
    { type: 'text', text: promptText },
  ];

  try {
    const pdf = await loadPdf(file);
    const text = await extractPdfText(pdf);
    const verdict = isUsableTextLayer(text);

    if (verdict.usable) {
      log(LABEL, '📄 Using the PDF text layer (Files API route — unchanged behaviour)', {
        'why': verdict.reason,
        'characters of real text': text.replace(/\s/g, '').length,
        'cost': 'no extra work — this is the original route',
      });
      // textLayer rides along so the caller can verify the extracted complaint
      // number really appears in the document (see verifyAgainstTextLayer).
      return { content: filesApiRoute, route: 'text-layer', textLayer: text };
    }

    const images = await renderPdfToImages(pdf);
    if (images.length === 0) return { content: filesApiRoute, route: 'files-api-fallback', textLayer: null };

    log(LABEL, '🖼️  Rendering pages as images instead (accuracy route)', {
      'why': verdict.reason,
      'what this avoids': "OpenAI's PDF pipeline re-renders pages at its own, lower resolution — that is what corrupted long digit strings.",
      'pages rendered': images.length,
      'resolution': images.map((im) => `${im.width}×${im.height}`).join(', '),
    });

    return {
      content: [
        ...images.map((im) => ({ type: 'image', source: { type: 'base64', media_type: im.media_type, data: im.data } })),
        { type: 'text', text: promptText },
      ],
      route: 'rendered-images',
      textLayer: null,
    };
  } catch (e) {
    log(LABEL, '⚠️  Could not inspect the PDF — falling back to the original Files API route', {
      error: String(e),
      'why this is safe': 'This is exactly the behaviour the app had before this routing was added.',
    });
    return { content: filesApiRoute, route: 'files-api-fallback', textLayer: null };
  }
}

/**
 * Confirms a number the model returned actually occurs in the PDF's own text.
 * Normalises the font quirks seen in this corpus — one document renders its
 * acknowledgement number as `2I 903240020 I 33`, where every 1 is a capital I,
 * so a raw string compare would wrongly report a mismatch.
 *
 * Returns null when there's nothing to check against (no text layer, or no
 * value extracted), so callers can treat null as "not applicable".
 */
function verifyAgainstTextLayer(value, textLayer) {
  if (!value || !textLayer) return null;
  const norm = (s) => String(s).toUpperCase()
    .replace(/I|L/g, '1').replace(/O/g, '0').replace(/S/g, '5').replace(/B/g, '8').replace(/Z/g, '2')
    .replace(/[^0-9]/g, '');
  const needle = norm(value);
  if (needle.length < 6) return null;
  return norm(textLayer).includes(needle);
}

function parseJsonLoose(raw) {
  const cleaned = stripJsonFence(raw);
  try {
    const parsed = JSON.parse(cleaned);
    if (typeof parsed.amount === 'string') {
      const n = Number(parsed.amount.replace(/[^\d.-]/g, ''));
      parsed.amount = Number.isFinite(n) ? n : null;
    }
    return { ...EMPTY_FIELDS, ...parsed };
  } catch { return { ...EMPTY_FIELDS }; }
}

// ORIGINAL — Anthropic (Claude) version. Commented out while trying OpenAI.
// To revert: delete the OpenAI callClaudeRaw/toOpenAIContent below and
// uncomment this.
// async function callClaudeRaw(system, content, maxTokens = 1500) {
//   const response = await fetch('/api/claude', {
//     method: 'POST',
//     headers: { 'Content-Type': 'application/json' },
//     body: JSON.stringify({
//       model: 'claude-sonnet-4-6', max_tokens: maxTokens, system,
//       messages: [{ role: 'user', content }],
//     }),
//   });
//   if (!response.ok) {
//     const errText = await response.text().catch(() => '');
//     throw new Error(`Claude call failed (${response.status}): ${errText.slice(0, 200)}`);
//   }
//   const data = await response.json();
//   const textBlock = data.content.find((b) => b.type === 'text');
//   if (!textBlock) throw new Error('Empty response from Claude');
//   return textBlock.text;
// }

// ============================================================================
// Logging helper — every AI call and every decision the app makes around it
// prints a grouped, readable block to the browser console (F12 → Console).
// The matching terminal-side logs (API call, tokens, cost) come from
// server/server.js. Set AI_LOG to false to silence all of this at once.
// ============================================================================
const AI_LOG = true;

function log(section, title, details) {
  if (!AI_LOG) return;
  console.groupCollapsed(`%c[${section}]%c ${title}`, 'color:#7c3aed;font-weight:bold', 'color:inherit');
  for (const [key, value] of Object.entries(details || {})) console.log(`${key}:`, value);
  console.groupEnd();
}

// Summarizes what's actually being sent to the model, without dumping
// megabytes of base64 into the console.
function describeContent(content) {
  return content.map((b) => {
    if (b.type === 'text') return { type: 'text', chars: b.text.length, preview: b.text.slice(0, 300) + (b.text.length > 300 ? '…' : '') };
    if (b.type === 'image') return { type: 'image', media_type: b.source.media_type, approx_kb: Math.round(b.source.data.length * 0.75 / 1024) };
    if (b.type === 'document') return { type: 'document (PDF)', media_type: b.source.media_type, approx_kb: Math.round(b.source.data.length * 0.75 / 1024) };
    return { type: b.type };
  });
}

// NEW — OpenAI version. Converts the Claude-style content blocks used
// throughout this file (image / document / text) into OpenAI's Chat
// Completions shape. PDFs must be uploaded via OpenAI's Files API first
// (Claude accepts inline base64 PDFs directly; OpenAI does not), so this is
// async per block.
async function toOpenAIContent(content, label) {
  const parts = [];
  for (const block of content) {
    if (block.type === 'text') {
      parts.push({ type: 'text', text: block.text });
    } else if (block.type === 'image') {
      // OLD — no `detail`, so OpenAI picked its own (often reduced) resolution:
      // parts.push({ type: 'image_url', image_url: { url: `data:${block.source.media_type};base64,${block.source.data}` } });
      // NEW — 'high' keeps full tiling, which is the whole point of rendering
      // pages at 2200px: there is no gain in sending detail we then discard.
      parts.push({ type: 'image_url', image_url: { url: `data:${block.source.media_type};base64,${block.source.data}`, detail: 'high' } });
    } else if (block.type === 'document') {
      log(label, 'Uploading PDF to OpenAI Files API (required before it can be read)', {
        'API called': 'POST /api/openai/files → https://api.openai.com/v1/files',
        'media type': block.source.media_type,
        'approx size': `${Math.round(block.source.data.length * 0.75 / 1024)} KB`,
      });
      const uploadRes = await fetch('/api/openai/files', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ media_type: block.source.media_type, data: block.source.data }),
      });
      if (!uploadRes.ok) {
        const errText = await uploadRes.text().catch(() => '');
        log(label, '❌ PDF upload FAILED', { status: uploadRes.status, error: errText.slice(0, 300) });
        throw new Error(`OpenAI file upload failed (${uploadRes.status}): ${errText.slice(0, 200)}`);
      }
      const { file_id } = await uploadRes.json();
      log(label, '✅ PDF uploaded', { 'file_id returned': file_id });
      parts.push({ type: 'file', file: { file_id } });
    }
  }
  return parts;
}

// gpt-4o. Pricing per 1M tokens: $2.50 input / $10.00 output.
// Every AI call in this file (Agent 1, Agent 2, Case Matcher, Account
// Extractor) routes through callClaudeRaw, so this one line switches all four.
const MODEL = 'gpt-4o';

// gpt-4o-mini — used for an earlier accuracy/cost comparison run.
// Pricing per 1M tokens: $0.15 input / $0.60 output — roughly 94% cheaper.
// Uncomment this (and comment the gpt-4o line above) to switch back.
// const MODEL = 'gpt-4o-mini';

async function callClaudeRaw(system, content, maxTokens = 1500, label = 'LLM') {
  const startedAt = performance.now();

  log(label, '➡️  INPUT being sent to the model', {
    model: MODEL,
    'max output tokens': maxTokens,
    'system prompt (the instructions)': `${system.length} chars`,
    'system prompt preview': system.slice(0, 500) + (system.length > 500 ? '…' : ''),
    'user content blocks': describeContent(content),
    'full system prompt': system,
  });

  // Uploaded once, outside the retry loop — a PDF must not be re-uploaded to
  // the Files API on a retry (that would cost an extra upload per attempt).
  const openaiContent = await toOpenAIContent(content, label);

  // OLD — single attempt; a refusal killed the whole document:
  // const response = await fetch('/api/openai/chat', { ... });
  //
  // NEW — retry once on refusal. gpt-4o's safety classifier intermittently
  // declines benign documents (handwritten notes, casual phone photos of
  // official notices) with a fast, near-empty response. These are false
  // positives and usually clear on a second attempt. Only refusals are
  // retried — real API/network errors still fail immediately.
  const MAX_ATTEMPTS = 2;
  let lastRefusal = null;

  for (let attempt = 1; attempt <= MAX_ATTEMPTS; attempt++) {
    const response = await fetch('/api/openai/chat', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        model: MODEL,
        max_tokens: maxTokens,
        response_format: { type: 'json_object' },
        messages: [
          { role: 'system', content: system },
          { role: 'user', content: openaiContent },
        ],
        // Sent purely so the SERVER terminal log can say which agent this was.
        // OpenAI ignores unknown fields; server.js strips it before forwarding.
        _label: attempt > 1 ? `${label} · RETRY ${attempt}` : label,
      }),
    });
    if (!response.ok) {
      const errText = await response.text().catch(() => '');
      log(label, '❌ LLM call FAILED', { status: response.status, error: errText.slice(0, 300) });
      throw new Error(`OpenAI call failed (${response.status}): ${errText.slice(0, 200)}`);
    }
    const data = await response.json();
    const text = data.choices?.[0]?.message?.content;
    // OpenAI puts a declined-to-answer response in `message.refusal`, not
    // `message.content` — without checking it, a refusal looks like a silent
    // empty response with no explanation of why.
    const refusal = data.choices?.[0]?.message?.refusal;
    const ms = Math.round(performance.now() - startedAt);

    log(label, '⬅️  OUTPUT returned by the model', {
      'attempt': `${attempt} of ${MAX_ATTEMPTS}`,
      'took': `${ms} ms`,
      'finish reason': data.choices?.[0]?.finish_reason,
      'input tokens': data.usage?.prompt_tokens,
      'output tokens': data.usage?.completion_tokens,
      'total tokens': data.usage?.total_tokens,
      'raw text returned': text,
      ...(refusal ? { '⚠️ MODEL REFUSED': refusal } : {}),
    });

    if (text) return text;

    lastRefusal = refusal;
    if (attempt < MAX_ATTEMPTS) {
      log(label, '🔄 Empty/refused — retrying once', {
        reason: refusal || '(empty response, no refusal text)',
        note: 'gpt-4o refusals on benign documents are intermittent and usually clear on retry',
      });
    }
  }

  if (lastRefusal) throw new Error(`OpenAI declined to process this document: ${lastRefusal}`);
  throw new Error('Empty response from OpenAI');
}

function stripJsonFence(raw) {
  let cleaned = raw.trim();
  const fence = cleaned.match(/```(?:json)?\s*([\s\S]*?)```/);
  return fence ? fence[1].trim() : cleaned;
}

// Agent 1 (Maker) — extraction call. Wraps the generic raw call with the
// extraction system prompt and merges the result onto EMPTY_FIELDS.
// OLD signature (no file name — impossible to tell which call in the logs
// belonged to which uploaded document):
// async function callClaude(content, authorityTypes, companyNames, companyAccountSuffixes) {
// NEW — `fileName` is purely cosmetic (tags the console/terminal log lines)
// so you can find every call for ONE document and add up its cost.
async function callClaude(content, authorityTypes, companyNames, companyAccountSuffixes, fileName = null) {
  const LABEL = fileName ? `AGENT 1 · EXTRACT · ${fileName}` : 'AGENT 1 · EXTRACT';
  log(LABEL, '🔍 Starting field extraction from the document', {
    'what it does': 'Reads the document and pulls out ~22 structured fields (complaint no, account, amount, category…)',
    'your registered authority types (injected into the prompt)': authorityTypes,
    'your registered company names (used to pick the RIGHT account row)': companyNames,
    'your registered account suffixes (last 6 digits)': companyAccountSuffixes,
  });
  const text = await callClaudeRaw(buildExtractionPrompt(authorityTypes, companyNames, companyAccountSuffixes), content, 1500, LABEL);
  // OLD: const fields = parseJsonLoose(text);
  // NEW — normalise the date to ISO right where it arrives, so every consumer
  // downstream (review screen, folder path, MySQL date column) sees one format
  // even when the model ignores the requested YYYY-MM-DD.
  const fields = normalizeFieldsDate(parseJsonLoose(text));
  log(LABEL, '📋 Fields extracted', {
    'complaint_no': fields.complaint_no,
    'confidence in complaint_no': fields.complaint_no_confidence,
    'category (fraud type it decided)': fields.category,
    'account_no (the row it picked)': fields.account_no,
    'amount': fields.amount,
    'lien_amount': fields.lien_amount,
    'document_type': fields.document_type,
    'why that document_type': fields.document_type_reason,
    'ALL fields': fields,
  });
  return fields;
}

// ============================================================================
// Agent 2 (Checker) — audits Agent 1's extraction before it's approved
// ============================================================================

const CHECKER_SYSTEM_PROMPT = `You are "Agent 2: Checker" — a quality auditor for cyber complaint records in an Indian cyber-crime investigation tracker. Agent 1 ("Maker") has already extracted structured fields from a source document. You audit the extracted JSON for plausibility and internal consistency — you do NOT re-read the source document.

TOP PRIORITY — RE-VERIFY THE COMPLAINT/ACKNOWLEDGEMENT NUMBER. This is the single field everything else depends on: get it wrong and the case can never be found or matched again. Agent 1 already extracted it once and reports its own confidence in "complaint_no_confidence". Independently re-check it now:
- If complaint_no_confidence is "low", scrutinize the number harder than anything else in this document — check the digit count is internally consistent (no obviously missing or duplicated digit), that it doesn't look truncated at either end, and that it isn't visibly garbled. If you can confidently reconstruct the correct number from context (e.g. it's repeated correctly elsewhere in the same fields, or a stray character clearly doesn't belong), fix it yourself and explain why in "autoFixed". If you cannot resolve it confidently, this MUST be one of your flagged issues — phrased plainly, e.g. "The acknowledgement number looks incomplete or misread — worth checking the original document again."
- Even if complaint_no_confidence is "high", still sanity-check the number is a plausible shape (not obviously too short, not containing letters where a number is expected, no repeated-digit patterns that suggest a scanning error) before moving on.

Your job otherwise has two very different halves. Do not blur them together.

HALF 1 — FIX IT YOURSELF. For anything you can confidently correct without needing to see the original document again, just fix it. Examples: stray whitespace or punctuation in an otherwise-clear field; an obviously mis-cased category (e.g. "financial fraud" → "Financial Fraud"); a date in the wrong format but an unambiguous value; a state name abbreviated when it should be spelled out; a clearly truncated word you can complete with certainty (e.g. "Maharasht" → "Maharashtra"); an amount with stray currency symbols or commas left in. Put every one of these in "autoFixed" with the corrected value already applied. Be generous here — silently handling small, obvious problems is the whole point of having you review this. A human should never have to deal with a typo you could have fixed yourself.

HALF 2 — ASK A HUMAN, RARELY AND BRIEFLY. Only flag something if you genuinely cannot resolve it yourself and it could actually matter to the investigation — e.g. the category doesn't match what the remarks describe at all, a required identifier (complaint no, UTR, account, or amount) is missing entirely, or the numbers look implausible in a way that might indicate a real misread (not just a formatting quirk). Cap this at 3 items, maximum. Write each one as a short, plain, everyday sentence a non-technical person would understand immediately — no jargon, no field-name-only fragments. Say "The complaint number is missing, so this case can't be found later" not "complaint_no: null". If everything looks fine, return an empty array — do not manufacture minor items just to have something to say.

Checks to consider (fix silently if possible, only surface per Half 2's bar): format plausibility of complaint_no/UTR/account_no/amount/complaint_date; whether category matches the remarks; whether city/state/police_station look like they belong together; whether the authority name reads like a real institution and not OCR garbage; whether core identifying fields are missing.

If both "amount" (total fraud/transaction amount) and "lien_amount" (the disputed/frozen amount) are present, verify they're consistent — lien_amount represents money held for ONE transaction and should never exceed the total amount by an implausible margin. If lien_amount is larger than amount, or the two seem unrelated rather than the disputed figure being a portion of the total, that's worth a flagged issue, phrased plainly, e.g. "The frozen amount is larger than the total fraud amount — worth checking whether one of these numbers was misread."

If "merchant_name" and "merchant_claimant" are both present, check they're not contradictory (e.g. the claimant is a completely different, unrelated business name from the merchant itself with no plausible connection) — if they don't seem to fit together, mention it plainly as one of your flagged issues.

If the fields include a "document_type" of "Complaint Copy" or "NOC", give the complaint_no re-verification above even more weight — a Complaint Copy is what gives the case its identity in the first place, and an NOC is worthless as a formal clearance if it's filed under the wrong ack number.

If the fields include a "company_account_match" that is not null, the account number in this case matches one of the team's own registered bank accounts (matched on the last 6 digits, so a full-number typo is possible). Pay extra attention to amount and UTR consistency in this case — a mismatch here has direct financial consequence for the team, not just the investigation record. If the amount or UTR look internally inconsistent (e.g. the disputed amount in a bank reply doesn't add up against amounts mentioned elsewhere in the remarks), this is worth surfacing as one of your (max 3) flagged issues, phrased plainly, e.g. "This involves one of your own accounts, and the disputed amount doesn't match what's mentioned elsewhere — worth double-checking against your bank records."

You do NOT check for duplicates against other records — a separate system handles that.

Return ONLY a JSON object with this exact shape, no prose, no markdown fencing:
{
  "score": <number 0-100, overall confidence the (now-corrected) extraction is accurate and usable>,
  "verdict": "PASSED" | "FLAGGED_WARNINGS" | "FAILED_AUDIT",
  "autoFixed": [ { "field": "<field name>", "from": "<original value>", "to": "<corrected value>", "reason": "<short plain phrase>" } ],
  "flaggedIssues": [ "<plain sentence>", ... — AT MOST 3, only genuine judgment calls a human must make ],
  "recommendation": "AUTOMATIC_APPROVAL_RECOMMENDED" | "MANUAL_CHECKER_REVIEW_REQUIRED" | "REJECT_INVALID_FILE",
  "summary": "<1 short, plain sentence — what you did, not a technical report>"
}`;

// ============================================================================
// What Agent 2 is NOT allowed to silently rewrite.
// ============================================================================
// Agent 2 never sees the source document — it only receives Agent 1's JSON.
// That makes it competent at cosmetic fixes ("Maharasht" → "Maharashtra") and
// incompetent at anything requiring the original to be re-read.
//
// This is not theoretical. On a real case it rewrote a correctly-extracted
// acknowledgement number:
//     from "20248230024986"  to "20230828024986"
//     reason: "The complaint date suggests the year should be 2023, not 2024."
// It had spliced the complaint DATE into the middle of the acknowledgement
// NUMBER, scored itself 95/100, and auto-approved the result. Agent 1 had read
// it correctly, and the true number is printed verbatim on the document.
//
// So: identity and money fields are off-limits. If Agent 2 believes one of
// these is wrong it must say so as a flagged issue for a human, which is what
// filterCheckerAutoFixes converts its attempt into.
// complaint_date and mobile_number were added after Agent 2 damaged both in
// real cases: it rewrote "2024-08-14" as "14-08-2024" ("to match expected
// DD-MM-YYYY format" — a format this app never uses), which mis-filed that
// case under Unknown year/Unknown month; it changed another case's year from
// 2024 to 2023 outright; and it "OCR-corrected" a hallucinated mobile number
// into a plausible-looking one for a document that contains no phone number
// at all. None of these are verifiable without the document Agent 2 cannot see.
const CHECKER_PROTECTED_FIELDS = [
  'complaint_no', 'utr', 'account_no', 'payment_id', 'amount', 'lien_amount',
  'complaint_date', 'mobile_number',
];

/**
 * Splits Agent 2's proposed auto-fixes into the ones it may apply silently and
 * the ones it may only raise. Returns the allowed fixes plus a flagged-issue
 * sentence for each rejected one, so a blocked change is surfaced to the
 * reviewer rather than discarded — the human still learns Agent 2 was unhappy,
 * they just make the call themselves.
 */
function filterCheckerAutoFixes(autoFixed) {
  const allowed = [];
  const blockedIssues = [];
  for (const fix of autoFixed || []) {
    if (CHECKER_PROTECTED_FIELDS.includes(fix.field)) {
      blockedIssues.push(
        `Agent 2 thought the ${FIELD_LABELS[fix.field] || fix.field} should be "${fix.to}" instead of "${fix.from}" — it cannot see the document, so please check the original before changing it.`
      );
    } else {
      allowed.push(fix);
    }
  }
  return { allowed, blockedIssues };
}

// OLD signature (no file name — see the matching note on callClaude above):
// async function callAgent2Checker(fields) {
// NEW — optional `fileName` just tags the log lines so an Agent 2 call can
// be matched back to the Agent 1 call for the same document.
async function callAgent2Checker(fields, fileName = null) {
  const LABEL = fileName ? `AGENT 2 · CHECK · ${fileName}` : 'AGENT 2 · CHECK';
  log(LABEL, '🔎 Auditing what Agent 1 extracted', {
    'what it does': 'Re-checks the fields for plausibility. Silently fixes small errors, flags (max 3) things a human must judge. Does NOT re-read the document.',
    'fields being audited': fields,
  });
  const payload = `Audit these fields extracted by Agent 1 (Maker). Fix anything you can confidently fix yourself and apply it directly in "autoFixed" — only ask about the few things you genuinely can't resolve:\n\n${JSON.stringify(fields, null, 2)}`;
  const text = await callClaudeRaw(CHECKER_SYSTEM_PROMPT, [{ type: 'text', text: payload }], 900, LABEL);
  const cleaned = stripJsonFence(text);
  try {
    const parsed = JSON.parse(cleaned);
    // OLD — every proposed fix was accepted and applied silently:
    // const autoFixed = Array.isArray(parsed.autoFixed)
    //   ? parsed.autoFixed.filter((f) => f && f.field && f.to !== undefined)
    //   : [];
    // NEW — identity/money fields are filtered out here, at the single point
    // every caller flows through, so all three apply-sites are covered without
    // each needing its own guard. See CHECKER_PROTECTED_FIELDS above.
    const proposed = Array.isArray(parsed.autoFixed)
      ? parsed.autoFixed.filter((f) => f && f.field && f.to !== undefined)
      : [];
    const { allowed: autoFixed, blockedIssues } = filterCheckerAutoFixes(proposed);

    const modelIssues = Array.isArray(parsed.flaggedIssues) ? parsed.flaggedIssues : [];
    const result = {
      score: typeof parsed.score === 'number' ? parsed.score : null,
      verdict: parsed.verdict || 'FLAGGED_WARNINGS',
      autoFixed,
      // Hard cap at 3 regardless of what the model returns — keeps this a
      // short, skimmable list, never a technical audit dump. Blocked-fix
      // notices come first so they are never the ones dropped by the cap.
      flaggedIssues: [...blockedIssues, ...modelIssues.slice(0, Math.max(0, 3 - blockedIssues.length))],
      // A blocked fix means Agent 2 wanted to change an identifier it cannot
      // verify — that always needs a human, so it can never auto-approve.
      recommendation: blockedIssues.length > 0
        ? 'MANUAL_CHECKER_REVIEW_REQUIRED'
        : (parsed.recommendation || 'MANUAL_CHECKER_REVIEW_REQUIRED'),
      summary: parsed.summary || '',
    };
    if (blockedIssues.length > 0) {
      log(LABEL, '🛡️  Blocked Agent 2 from rewriting a protected field', {
        'blocked': proposed.filter((f) => CHECKER_PROTECTED_FIELDS.includes(f.field)),
        'why': 'Agent 2 never sees the document, so it cannot verify identifiers or amounts. Raised for a human instead of applied.',
        'effect': 'This case now requires manual review rather than auto-approval.',
      });
    }
    log(LABEL, `⚖️  Verdict: ${result.verdict} → ${result.recommendation}`, {
      'score (0-100 confidence)': result.score,
      'summary': result.summary,
      'auto-fixed silently (no human needed)': result.autoFixed.length ? result.autoFixed : '(none)',
      'flagged for a human': result.flaggedIssues.length ? result.flaggedIssues : '(none)',
      'what this means': result.recommendation === 'AUTOMATIC_APPROVAL_RECOMMENDED'
        ? 'Clean — can be auto-saved without human review'
        : 'Goes to the Checker queue for a human to review',
    });
    return result;
  } catch {
    // If Agent 2 fails to return parseable JSON, don't block the save —
    // just mark it as needing a human look.
    log(LABEL, '⚠️  Could not parse the audit response — defaulting to MANUAL REVIEW (fail-safe)', {
      'raw text that failed to parse': cleaned,
      'why this is safe': 'Rather than blocking the save or trusting bad data, the record is sent to a human.',
    });
    return {
      score: null, verdict: 'FLAGGED_WARNINGS', autoFixed: [],
      flaggedIssues: ['Checker could not finish its review — take a quick look yourself.'],
      recommendation: 'MANUAL_CHECKER_REVIEW_REQUIRED', summary: 'Agent 2 audit failed to return a valid result.',
    };
  }
}

// ============================================================================
// Case Matcher — real reasoning about whether a flagged pair is genuinely the
// same case, a separate-but-linked case, or an unrelated coincidence.
// ============================================================================
//
// The fast, deterministic pre-filter (compareRecords, below) only checks
// whether specific fields are literally equal — same account, same mobile,
// same city+date+amount window. That catches candidates cheaply, but it
// cannot tell "same fraud, different victim who happened to send to the same
// mule account" apart from "actually the same incident." Two cases can share
// every field EXCEPT the victim and still be completely different frauds —
// or share nothing but a coincidental amount and still be the same case with
// a typo. This function is only called on candidates the pre-filter already
// found (never on the full database — that would be too many AI calls), and
// makes the actual judgment call by reading the full context of both cases:
// victim identity, fraud modality/narrative, and whether the transaction
// details plausibly describe the same real-world event.

const CASE_MATCHER_SYSTEM_PROMPT = `You are comparing two Indian cyber-fraud complaint records that a fast, mechanical pre-filter flagged as possibly related because some fields overlap (shown to you as "why flagged"). Your job is to apply real judgment about whether that overlap is meaningful or coincidental — do not just re-check the same fields, actually reason about the two cases as stories.

Consider:
- Victim: does the mobile number match, or does anything in the remarks suggest the same person/victim?
- Fraud modality: do the category and remarks describe the same TYPE and MECHANISM of fraud — the same scam pattern, the same kind of platform or approach — or fundamentally different kinds of incidents (e.g. one is a stock-trading group scam, the other is an OTP phishing call; one describes a cyber/online fraud, the other describes something that reads like a physical/in-person cash handover)?
- Narrative: read both remarks as short stories. Do they describe the same underlying event, or two separate events that happen to route through the same bank account, UPI ID, or phone number? A mule account or merchant VPA is commonly reused across many unrelated victims — shared financial infrastructure alone does NOT mean shared case.
- Transaction specifics: if UTR or account matches but amount/date/category differ sharply, that usually means same infrastructure, different incident — not the same case.

Return ONLY a JSON object, no prose, no markdown fencing:
{
  "verdict": "SAME_CASE" | "LINKED_CASE" | "UNRELATED",
  "confidence": <0-100>,
  "reasoning": "<1-2 plain, everyday sentences explaining your judgment — mention the specific thing that decided it, e.g. different victim, different fraud type, or matching narrative>"
}

- SAME_CASE: this is genuinely one complaint, likely a duplicate submission or an update/follow-up document for the same incident.
- LINKED_CASE: different, separate complaints — but worth cross-referencing because they share real fraud infrastructure (same mule account/VPA/number reused against different victims).
- UNRELATED: the overlap is coincidental or the fraud type/narrative/victim clearly differ enough that these should not be connected at all.`;

async function callCaseMatcher(newCase, existingCase, whyFlagged) {
  const trim = (c) => ({
    complaint_no: c.complaint_no, category: c.category, amount: c.amount,
    complaint_date: c.complaint_date, city: c.city, state: c.state,
    authority: c.authority, mobile_number: c.mobile_number, account_no: c.account_no,
    utr: c.utr, payment_id: c.payment_id, merchant_id: c.merchant_id, remarks: c.remarks,
  });
  const LABEL = 'CASE MATCHER';
  log(LABEL, '🔗 Comparing two cases the rule-based pre-filter flagged as possibly related', {
    'what it does': 'Reads both cases as stories and judges whether the overlap is real or coincidental.',
    'why the pre-filter flagged them (mechanical field matches)': whyFlagged,
    'CASE A (the new one)': trim(newCase),
    'CASE B (already saved)': trim(existingCase),
  });
  const payload = `Why the pre-filter flagged these: ${whyFlagged.join('; ')}\n\nCASE A (new):\n${JSON.stringify(trim(newCase), null, 2)}\n\nCASE B (existing):\n${JSON.stringify(trim(existingCase), null, 2)}`;
  try {
    const text = await callClaudeRaw(CASE_MATCHER_SYSTEM_PROMPT, [{ type: 'text', text: payload }], 400, LABEL);
    const parsed = JSON.parse(stripJsonFence(text));
    const result = {
      verdict: ['SAME_CASE', 'LINKED_CASE', 'UNRELATED'].includes(parsed.verdict) ? parsed.verdict : 'LINKED_CASE',
      confidence: typeof parsed.confidence === 'number' ? parsed.confidence : null,
      reasoning: parsed.reasoning || '',
    };
    log(LABEL, `⚖️  Verdict: ${result.verdict}`, {
      'confidence': result.confidence,
      'reasoning': result.reasoning,
      'what this means': result.verdict === 'SAME_CASE' ? 'Duplicate — should be attached to the existing case'
        : result.verdict === 'LINKED_CASE' ? 'Different cases, but share fraud infrastructure — worth cross-referencing'
        : 'Coincidental overlap — treat as completely unrelated',
    });
    return result;
  } catch {
    // If the reasoning call fails, fall back to trusting the deterministic
    // pre-filter's tier rather than silently dropping a possible match.
    log(LABEL, '⚠️  Comparison failed — defaulting to LINKED_CASE (fail-safe)', {
      'why this is safe': 'Better to surface a possible match for a human than silently drop a real duplicate.',
    });
    return { verdict: 'LINKED_CASE', confidence: null, reasoning: 'AI comparison unavailable — showing the mechanical match as a precaution.' };
  }
}

// ============================================================================
// Company account extraction — for "add from file" (e.g. a scanned list of
// account numbers, an internal register, a bank letter listing several
// accounts). Only ever returns full numbers transiently in memory — the
// caller masks every entry to last-6-digits before it's ever stored.
// ============================================================================

const ACCOUNT_EXTRACTOR_SYSTEM_PROMPT = `You are extracting a list of bank account numbers from a document, for a team registering their OWN organization's accounts (not suspect/victim accounts from a fraud case). The document might be a bank statement, an internal register, a letter, or a screenshot listing one or more accounts.

For each distinct account number found, extract:
- account_no: the full account number, digits only (no spaces/dashes)
- label: a short descriptive label if the document gives one (e.g. an account holder name, branch, or purpose) — null if nothing suitable is present
- company_name: the legal entity/company name the account belongs to, if the document states one (e.g. "QUICKSUN TECHNOLOGIES PRIVATE LIMITED") — null if no company name is given. This is distinct from label — label is an informal description, company_name is the actual registered business name.
- bank_name: the bank name if shown, else null
- ifsc: the IFSC code if shown, else null

Return ONLY a JSON object, no prose, no markdown fencing:
{
  "accounts": [ { "account_no": "...", "label": "...", "company_name": "...", "bank_name": "...", "ifsc": "..." } ]
}

If no account numbers are found, return {"accounts": []}.`;

async function extractAccountsFromFile(file) {
  const lower = file.name.toLowerCase();
  let content;
  if (file.type === 'application/pdf' || lower.endsWith('.pdf')) {
    // OLD — same Files API-only route as extractFile had; see the note there:
    // const b64 = await fileToBase64(file);
    // content = [
    //   { type: 'document', source: { type: 'base64', media_type: 'application/pdf', data: b64 } },
    //   { type: 'text', text: 'Extract every bank account number in this document. Return only the JSON object.' },
    // ];
    // NEW — account numbers are long digit strings too, so this path gets the
    // same routing fix.
    content = (await buildPdfContent(file, 'Extract every bank account number in this document. Return only the JSON object.')).content;
  } else if (file.type.startsWith('image/')) {
    const b64 = await fileToBase64(file);
    content = [
      { type: 'image', source: { type: 'base64', media_type: file.type, data: b64 } },
      { type: 'text', text: 'Extract every bank account number in this image. Return only the JSON object.' },
    ];
  } else {
    const raw = await file.text();
    content = [{ type: 'text', text: `Extract every bank account number in this text. Return only the JSON object.\n\n---\n${raw}` }];
  }
  const LABEL = 'ACCOUNT EXTRACT';
  log(LABEL, '🏦 Extracting your own company bank accounts from a file', {
    'what it does': 'Finds every bank account number in the document (for registering YOUR accounts, not fraud accounts).',
    'file': file.name,
    'file type': file.type || '(unknown)',
    'sent as': content[0].type,
  });
  const text = await callClaudeRaw(ACCOUNT_EXTRACTOR_SYSTEM_PROMPT, content, 1200, LABEL);
  const parsed = JSON.parse(stripJsonFence(text));
  const accounts = Array.isArray(parsed.accounts) ? parsed.accounts : [];
  log(LABEL, `🏦 Found ${accounts.length} account(s)`, {
    accounts,
    note: 'Full numbers exist only in memory — the caller masks each to last-6-digits before storing.',
  });
  return accounts;
}

/**
 * Takes the deterministic pre-filter's matches ({strong, linked, weak}) and
 * re-judges candidates with actual reasoning about case content.
 *
 * Strong-tier matches (identical complaint_no/UTR/payment_id) are normally
 * left as-is, since those identifiers are unique by definition between two
 * properly-identified complaints. BUT that assumption breaks down when the
 * new upload has no complaint_no of its own — a bare transaction log or
 * evidence file can legitimately list a UTR that also appears in an unrelated
 * complaint; a matching transaction reference there is not the same thing as
 * a matching case identity. Pass `includeStrong: true` (the caller does this
 * whenever the new fields lack a complaint_no) to also re-check those.
 *
 * Runs one AI call per unique candidate record, not per pair in the whole
 * database, so cost stays bounded to what was already flagged.
 */
async function refineMatchesWithReasoning(newFields, matches, { includeStrong = false } = {}) {
  const LABEL = 'DUPLICATE CHECK';
  const toCheck = [
    ...(includeStrong ? matches.strong : []),
    ...matches.linked,
    ...matches.weak,
  ];

  log(LABEL, `STEP 1 — Rule-based pre-filter (no AI, runs against ALL saved cases)`, {
    'what it does': 'Cheap field-equality checks: same account / mobile / UTR / city+date+amount window.',
    'strong candidates (exact ID match)': matches.strong.length,
    'linked candidates': matches.linked.length,
    'weak candidates': matches.weak.length,
    'will be sent to AI for judgement': toCheck.length,
    'note': 'AI runs once per candidate — never against the whole database, so cost stays bounded.',
  });

  if (toCheck.length === 0) {
    log(LABEL, '✅ No candidates — skipping AI comparison entirely (0 extra cost)', {});
    return matches;
  }

  const results = await Promise.all(
    toCheck.map(async ({ record, reasons }) => {
      const verdict = await callCaseMatcher(newFields, record, reasons);
      return { record, reasons, verdict };
    })
  );

  const strong = includeStrong ? [] : [...matches.strong];
  const linked = [];
  const weak = [];
  let dropped = 0;
  for (const { record, reasons, verdict } of results) {
    if (verdict.verdict === 'SAME_CASE') {
      strong.push({ record, reasons: [...reasons, `AI: ${verdict.reasoning}`] });
    } else if (verdict.verdict === 'LINKED_CASE') {
      linked.push({ record, reasons: [...reasons, `AI: ${verdict.reasoning}`] });
    } else {
      dropped++;
    }
    // UNRELATED → dropped entirely, not shown as a match at all
  }

  log(LABEL, 'STEP 2 — AI judgement complete', {
    'confirmed duplicates (SAME_CASE)': strong.length,
    'related but separate (LINKED_CASE)': linked.length,
    'dismissed as coincidence (UNRELATED, hidden from you)': dropped,
    'value added by AI': `${dropped} false match(es) the rule-based filter would have shown you were filtered out.`,
  });
  return { strong, linked, weak };
}

async function extractFile(file, authorityTypes, companyNames, companyAccountSuffixes) {
  const lower = file.name.toLowerCase();
  let content;
  let textLayer = null;
  if (file.type === 'application/pdf' || lower.endsWith('.pdf')) {
    // OLD — always went through OpenAI's Files API, which re-rendered scanned
    // pages at its own lower resolution and corrupted long digit strings:
    // const b64 = await fileToBase64(file);
    // content = [
    //   { type: 'document', source: { type: 'base64', media_type: 'application/pdf', data: b64 } },
    //   { type: 'text', text: 'Extract the cyber complaint fields. Return only the JSON object.' },
    // ];
    // NEW — buildPdfContent keeps that exact route when the PDF has a usable
    // text layer, and renders pages as images at a controlled resolution when
    // it doesn't. See the PDF routing section above.
    const routed = await buildPdfContent(file, 'Extract the cyber complaint fields. Return only the JSON object.');
    content = routed.content;
    textLayer = routed.textLayer;
  } else if (file.type.startsWith('image/')) {
    const b64 = await fileToBase64(file);
    content = [
      { type: 'image', source: { type: 'base64', media_type: file.type, data: b64 } },
      { type: 'text', text: 'Extract the cyber complaint fields. Return only the JSON object.' },
    ];
  } else {
    const raw = await file.text();
    content = [{ type: 'text', text: `Extract from this text. Return only the JSON object.\n\n---\n${raw}` }];
  }
  // OLD: return callClaude(content, authorityTypes, companyNames, companyAccountSuffixes);
  // NEW — pass the file name through so the log lines are taggable per-file.
  const fields = await callClaude(content, authorityTypes, companyNames, companyAccountSuffixes, file.name);

  // Log-only cross-check (no tokens, no behaviour change): when the PDF had a
  // real text layer, confirm the complaint number the model returned actually
  // appears in it. A "MISMATCH" here in the console means the number was not
  // read off the page — worth checking that record by hand.
  const verified = verifyAgainstTextLayer(fields.complaint_no, textLayer);
  if (verified !== null) {
    log(`PDF ROUTE · ${file.name}`, verified
      ? '✅ Complaint number confirmed against the PDF text'
      : '⚠️  MISMATCH — complaint number does NOT appear in the PDF text', {
      'extracted': fields.complaint_no,
      'note': 'Compared after normalising font quirks (I/l→1, O→0, S→5). Informational only — nothing is blocked or changed.',
    });
  }
  return fields;
}

function newId() {
  return 'CC-' + Date.now().toString(36).toUpperCase() + '-' +
    Math.random().toString(36).slice(2, 6).toUpperCase();
}

/**
 * Content hash used as a file's identity key — for the in-memory blob store,
 * duplicate detection, and the localStorage blob cache. It is an identity key,
 * NOT a security primitive, so a non-cryptographic fallback is perfectly fine.
 *
 * WHY THE FALLBACK EXISTS
 * crypto.subtle only exists in a "secure context" — HTTPS, or localhost /
 * 127.0.0.1. Served over plain HTTP on a LAN address (which is exactly how
 * teammates reach a self-hosted copy), crypto.subtle is undefined. The old
 * version caught that and returned null, which silently cascaded:
 *   null hash -> storeBlob() returns early -> no bytes kept
 *             -> persistFilesToServer() skips the file
 *             -> document never written to disk, with no error shown
 * A real batch of 5 documents was lost that way. Returning a usable hash in
 * every context is what stops that whole chain.
 */
async function computeFileHash(file) {
  const buf = await file.arrayBuffer();

  // Preferred path — unchanged behaviour wherever crypto.subtle is available,
  // so hashes stay identical to those computed before this fallback existed.
  if (globalThis.crypto?.subtle?.digest) {
    try {
      const hash = await crypto.subtle.digest('SHA-256', buf);
      return Array.from(new Uint8Array(hash))
        .map((b) => b.toString(16).padStart(2, '0')).join('').slice(0, 32);
    } catch (e) {
      // Fall through to the JS hash rather than returning null — see above.
      console.warn('crypto.subtle.digest failed, using fallback hash', e);
    }
  }

  // FNV-1a over four interleaved lanes, plus the byte length. Four lanes
  // because a single 32-bit FNV collides too readily across large documents;
  // combined with the length this gives a 32-hex-char key with ample spread
  // for the handful of files a case ever holds.
  const bytes = new Uint8Array(buf);
  const lanes = [0x811c9dc5, 0x01000193, 0x811c9dc5, 0x01000193];
  for (let i = 0; i < bytes.length; i++) {
    const l = i & 3;
    lanes[l] = Math.imul(lanes[l] ^ bytes[i], 0x01000193) >>> 0;
  }
  const hex = lanes.map((h) => h.toString(16).padStart(8, '0')).join('');
  const lenHex = (bytes.length >>> 0).toString(16).padStart(8, '0');
  return (hex + lenHex).slice(0, 32);
}

// In-memory file blob store — keyed by hash. Persists for the session only.
// Files uploaded in a previous session (before a page refresh) won't be viewable
// because window.storage only holds metadata, not file bytes.
const fileBlobStore = new Map();

// Files only ever lived in this in-memory Map before — which meant a page
// reload (or the artifact remounting for any reason) silently wiped every
// uploaded file's actual bytes, even though the case metadata survived fine
// via window.storage. That's very likely why ZIP export was coming back
// empty: by the time Export was clicked, fileBlobStore had nothing left in
// it. window.storage only holds text/JSON (no raw file uploads) and caps at
// 5MB per key, so full byte-for-byte persistence isn't possible for large
// files — but base64-encoding a file's bytes turns them into a plain string,
// which DOES fit within that limit for anything reasonably sized (a ~3.7MB
// original file end up ~5MB encoded, right at the ceiling). Above that, the
// file still works fine for the rest of the current session, it just won't
// survive a reload — same tradeoff as before, just for far fewer files.
const BLOB_PERSIST_SIZE_LIMIT = 3_700_000; // leaves headroom under the 5MB/key cap after base64 inflation

function blobToBase64(blob) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result); // data: URL — includes the mime prefix, easiest to round-trip
    reader.onerror = reject;
    reader.readAsDataURL(blob);
  });
}

function base64ToBlob(dataUrl, name) {
  const [header, b64] = dataUrl.split(',');
  const mimeMatch = header.match(/data:(.*?);base64/);
  const mime = mimeMatch ? mimeMatch[1] : '';
  const binary = atob(b64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
  const blob = new Blob([bytes], { type: mime });
  if (name) Object.defineProperty(blob, 'name', { value: name, writable: false });
  return blob;
}

function storeBlob(hash, file) {
  if (!hash || !file) return;
  fileBlobStore.set(hash, file);
  // Fire-and-forget persistence — doesn't block the upload flow, and a
  // failure here (quota, oversized file) just means this file behaves like
  // it always did: fine for this session, gone after a reload.
  if (file.size <= BLOB_PERSIST_SIZE_LIMIT) {
    blobToBase64(file)
      .then((dataUrl) => window.storage.set(`file-blob:${hash}`, JSON.stringify({ data: dataUrl, name: file.name })))
      .catch(() => {});
  }
}

/**
 * Re-populates fileBlobStore from persisted storage for every hash a
 * loaded case/archive-item references — run once, right after records load,
 * so by the time the user clicks View or Export, previously-uploaded files
 * from an earlier session are already back in memory and the existing
 * synchronous hasBlob/getBlob/viewBlob code just works unchanged.
 */
async function restoreBlobsFromStorage(hashes) {
  const missing = [...new Set(hashes)].filter((h) => h && !fileBlobStore.has(h));
  await Promise.all(missing.map(async (hash) => {
    try {
      const result = await window.storage.get(`file-blob:${hash}`);
      if (!result || !result.value) return;
      const { data, name } = JSON.parse(result.value);
      fileBlobStore.set(hash, base64ToBlob(data, name));
    } catch (e) {
      // not persisted (too large, or predates this feature) — leaves the
      // file unavailable this session, same as it always was before
    }
  }));
}

function hasBlob(hash) {
  return !!hash && fileBlobStore.has(hash);
}

function getBlob(hash) {
  return fileBlobStore.get(hash) || null;
}

function viewBlob(hash) {
  const blob = fileBlobStore.get(hash);
  if (!blob) return;
  const url = URL.createObjectURL(blob);
  // window.open() is silently blocked in this sandboxed environment, same as
  // confirm()/alert() — no new tab appears and no error is thrown. Instead,
  // dispatch an event that the top-level App listens for and renders an
  // in-page viewer modal with. This never leaves the current document, so it
  // can't be blocked the way a popup can.
  window.dispatchEvent(new CustomEvent('ct-view-file', {
    detail: { url, type: blob.type || '', name: blob.name || 'document' },
  }));
}

// ============================================================================
// Dependency-free ZIP writer — no jszip or similar library is available in
// this environment, so this hand-builds a valid ZIP file (STORE / no
// compression) using only CRC32 + the standard ZIP local/central-directory
// format. Verified against the real `unzip` tool during development.
// ============================================================================

const CRC_TABLE = (() => {
  const table = [];
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
    table[n] = c;
  }
  return table;
})();

function crc32(bytes) {
  let crc = 0xFFFFFFFF;
  for (let i = 0; i < bytes.length; i++) crc = CRC_TABLE[(crc ^ bytes[i]) & 0xFF] ^ (crc >>> 8);
  return (crc ^ 0xFFFFFFFF) >>> 0;
}

function dosDateTime(d) {
  const time = (d.getHours() << 11) | (d.getMinutes() << 5) | Math.floor(d.getSeconds() / 2);
  const date = (((d.getFullYear() - 1980) & 0x7F) << 9) | ((d.getMonth() + 1) << 5) | d.getDate();
  return { time, date };
}

function w32(arr, o, v) { arr[o] = v & 0xFF; arr[o + 1] = (v >>> 8) & 0xFF; arr[o + 2] = (v >>> 16) & 0xFF; arr[o + 3] = (v >>> 24) & 0xFF; }
function w16(arr, o, v) { arr[o] = v & 0xFF; arr[o + 1] = (v >>> 8) & 0xFF; }

/**
 * Builds a valid ZIP file (uncompressed/STORE) from a flat list of
 * { path, data } entries. `path` may include "/" to create folders — ZIP
 * readers create the directory structure automatically from the path, no
 * explicit folder entries needed.
 */
function createZip(files) {
  const encoder = new TextEncoder();
  const localParts = [];
  const centralParts = [];
  let offset = 0;
  const { time, date } = dosDateTime(new Date());

  for (const file of files) {
    const nameBytes = encoder.encode(file.path);
    const data = file.data;
    const crc = crc32(data);
    const size = data.length;

    const localHeader = new Uint8Array(30 + nameBytes.length);
    w32(localHeader, 0, 0x04034b50);
    w16(localHeader, 4, 20);
    w16(localHeader, 6, 0);
    w16(localHeader, 8, 0); // STORE, no compression
    w16(localHeader, 10, time);
    w16(localHeader, 12, date);
    w32(localHeader, 14, crc);
    w32(localHeader, 18, size);
    w32(localHeader, 22, size);
    w16(localHeader, 26, nameBytes.length);
    w16(localHeader, 28, 0);
    localHeader.set(nameBytes, 30);
    localParts.push(localHeader, data);

    const centralHeader = new Uint8Array(46 + nameBytes.length);
    w32(centralHeader, 0, 0x02014b50);
    w16(centralHeader, 4, 20);
    w16(centralHeader, 6, 20);
    w16(centralHeader, 8, 0);
    w16(centralHeader, 10, 0);
    w16(centralHeader, 12, time);
    w16(centralHeader, 14, date);
    w32(centralHeader, 16, crc);
    w32(centralHeader, 20, size);
    w32(centralHeader, 24, size);
    w16(centralHeader, 28, nameBytes.length);
    w32(centralHeader, 42, offset);
    centralHeader.set(nameBytes, 46);
    centralParts.push(centralHeader);

    offset += localHeader.length + data.length;
  }

  const centralSize = centralParts.reduce((s, p) => s + p.length, 0);
  const centralOffset = offset;
  const eocd = new Uint8Array(22);
  w32(eocd, 0, 0x06054b50);
  w16(eocd, 8, files.length);
  w16(eocd, 10, files.length);
  w32(eocd, 12, centralSize);
  w32(eocd, 16, centralOffset);

  const allParts = [...localParts, ...centralParts, eocd];
  const total = allParts.reduce((s, p) => s + p.length, 0);
  const result = new Uint8Array(total);
  let pos = 0;
  for (const part of allParts) { result.set(part, pos); pos += part.length; }
  return result;
}

/**
 * Sanitizes a string for use as a ZIP path segment — strips characters that
 * are invalid or awkward in folder/file names across OSes.
 */
function safePathSegment(s) {
  return (s || 'unknown').toString().replace(/[\\/:*?"<>|]/g, '-').trim() || 'unknown';
}

/**
 * Builds the Year → Month → Complaint folder structure and packs every
 * attached file whose bytes are still available this session. Files
 * uploaded in an earlier session (bytes not retained, per the in-memory
 * blob store's session-only nature) are skipped and counted, not silently
 * dropped — the caller reports that count to the user.
 */
/**
 * The Year/Month/Complaint-No folder path for a case — the single source of
 * truth for this convention, used identically by the ZIP export (where the
 * folder genuinely exists inside the zip) and the Excel export's file
 * hyperlinks (where it's a placeholder path for a server that doesn't exist
 * yet, but will use this same structure once it does). Returns the bare
 * Year/Month/ComplaintNo path with no prefix — callers add whatever prefix
 * fits their own context (a zip has none; a future server path gets one).
 */
/**
 * Year and month from a complaint_date, or null if the date isn't a real
 * YYYY-MM-DD.
 *
 * The four call sites used to slice fixed character positions out of the
 * string, which produces silent nonsense the moment the format differs. A
 * real case was filed under "Unknown year/unknown/" because Agent 2 rewrote
 * "2024-08-14" as "14-08-2024", and slicing that gave year NaN and month -2
 * (from "-2") — a negative month that still passed the truthy checks below.
 */
// Accepts a plain YYYY-MM-DD and also a full ISO timestamp (which the old
// slice-based code handled), but nothing else — a trailing T or end-of-string
// is required so "14-08-2024" and other reorderings can never match.
const ISO_DATE_RE = /^(\d{4})-(\d{2})-(\d{2})(?:[T\s].*)?$/;

// ============================================================================
// Flexible date parsing — accept whatever format a document uses, store ISO.
// ============================================================================
// Agent 1 is asked for YYYY-MM-DD but doesn't always comply, and a human can
// type anything into the Date field. Rather than rejecting those into
// "Unknown year/Unknown month", parse them here and normalise to ISO, so the
// folder path, the indexed MySQL complaint_date column and the UI all agree.

const MONTH_NAME_TO_NUM = {
  jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6,
  jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12,
};

// Rejects impossible dates (31 Feb) and implausible years, so a misparse
// surfaces as "unparseable" rather than as a wrong-but-valid-looking date.
function buildIsoDate(year, month, day, ambiguous) {
  if (!(year >= 1990 && year <= 2100)) return null;
  if (!(month >= 1 && month <= 12)) return null;
  if (!(day >= 1 && day <= 31)) return null;
  const dt = new Date(Date.UTC(year, month - 1, day));
  if (dt.getUTCFullYear() !== year || dt.getUTCMonth() !== month - 1 || dt.getUTCDate() !== day) return null;
  return { iso: `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`, ambiguous };
}

/**
 * Parses the date formats these documents actually use and returns
 * { iso, ambiguous } — or null if it genuinely cannot be read.
 *
 * `ambiguous` is true only for a numeric date where BOTH the first and second
 * parts are 12 or less (e.g. 01/05/2026 — 1 May or 5 January?). Nothing in the
 * string can resolve that, so it assumes DD/MM (the convention every document
 * in this corpus uses) and marks it for a human to confirm. Where either part
 * exceeds 12 the order is certain and no flag is raised.
 */
function parseAnyDate(raw) {
  if (raw == null) return null;
  const s = String(raw).trim();
  if (!s) return null;
  let m;

  // YYYY-MM-DD, optionally with a time suffix
  if ((m = /^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T\s].*)?$/.exec(s))) {
    return buildIsoDate(+m[1], +m[2], +m[3], false);
  }
  // YYYY/MM/DD or YYYY.MM.DD
  if ((m = /^(\d{4})[/.](\d{1,2})[/.](\d{1,2})$/.exec(s))) {
    return buildIsoDate(+m[1], +m[2], +m[3], false);
  }
  // Numeric day/month/year in either order — the interesting case
  if ((m = /^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{4})$/.exec(s))) {
    const a = +m[1], b = +m[2], year = +m[3];
    if (a > 12 && b > 12) return null;              // neither can be a month
    if (a > 12) return buildIsoDate(year, b, a, false); // first must be the day
    if (b > 12) return buildIsoDate(year, a, b, false); // second must be the day
    return buildIsoDate(year, b, a, true);          // both plausible — assume DD/MM
  }
  // 14 Aug 2024 / 14-August-2024
  if ((m = /^(\d{1,2})[\s\-]([A-Za-z]{3,9})[\s\-,]+(\d{4})$/.exec(s))) {
    const mo = MONTH_NAME_TO_NUM[m[2].slice(0, 3).toLowerCase()];
    if (mo) return buildIsoDate(+m[3], mo, +m[1], false);
  }
  // Aug 14, 2024
  if ((m = /^([A-Za-z]{3,9})[\s\-](\d{1,2})[\s\-,]+(\d{4})$/.exec(s))) {
    const mo = MONTH_NAME_TO_NUM[m[1].slice(0, 3).toLowerCase()];
    if (mo) return buildIsoDate(+m[3], mo, +m[2], false);
  }
  // 8 digits, no separators: YYYYMMDD or DDMMYYYY. Only accepted when exactly
  // one of the two readings is a real date; if both are, it's unresolvable.
  if (/^\d{8}$/.test(s)) {
    const asYmd = buildIsoDate(+s.slice(0, 4), +s.slice(4, 6), +s.slice(6, 8), false);
    const asDmy = buildIsoDate(+s.slice(4, 8), +s.slice(2, 4), +s.slice(0, 2), false);
    if (asYmd && !asDmy) return asYmd;
    if (asDmy && !asYmd) return asDmy;
    if (asYmd && asDmy) return { ...asYmd, ambiguous: true };
  }
  return null;
}

/**
 * Normalises a fields object's complaint_date to ISO in place-ish (returns a
 * copy), tagging complaint_date_ambiguous when the order had to be assumed.
 * Unparseable dates are left exactly as they were, so nothing is destroyed and
 * the case simply falls back to Unknown year/Unknown month.
 */
function normalizeFieldsDate(fields) {
  if (!fields?.complaint_date) return fields;
  const parsed = parseAnyDate(fields.complaint_date);
  if (!parsed) return fields;
  return { ...fields, complaint_date: parsed.iso, complaint_date_ambiguous: parsed.ambiguous || false };
}

function yearMonthFromDate(dateStr) {
  const m = ISO_DATE_RE.exec(String(dateStr || ''));
  if (!m) return null;
  const year = Number(m[1]);
  const month = Number(m[2]);
  if (month < 1 || month > 12) return null;
  return { year, month };
}

function caseFolderPath(record) {
  const year = record.year ? String(record.year) : 'Unknown year';
  // MONTHS[record.month - 1] is undefined for any month outside 1-12, which
  // previously fell through to safePathSegment(undefined) and produced a
  // lowercase 'unknown' folder. Named explicitly now.
  const monthName = (record.month && MONTHS[record.month - 1]) || 'Unknown month';
  const caseFolder = safePathSegment(record.complaint_no || record.id);
  return `${safePathSegment(year)}/${safePathSegment(monthName)}/${caseFolder}`;
}

/**
 * OLD — a relative `data/files/...` string that pointed nowhere, left over
 * from before real file storage existed:
 *   return `data/files/${caseFolderPath(record)}/`;
 *
 * NEW — a real, clickable link for the Excel export's Files column. It opens
 * the app's Documents tab already drilled into this case's folder, so it works
 * for anyone with access to the app, from any machine, with no Windows file
 * share to set up.
 *
 * Built from window.location.origin, so the link carries whatever address the
 * person exporting was using. Exporting from the server's own browser would
 * therefore produce a `localhost` link that only works there — export from a
 * normal workstation (or over the server's network address) for links that
 * work for everyone.
 */
function serverFolderLink(record) {
  const origin = (typeof window !== 'undefined' && window.location?.origin) || '';
  return `${origin}/?documents=${encodeURIComponent(caseFolderPath(record))}`;
}

/**
 * Mirrors a saved case's attached files onto disk via the backend
 * (POST /api/files/save), into the Year/Month/ComplaintNo folder given by
 * caseFolderPath() — the same convention already used by the ZIP export and
 * Excel hyperlink, so all three agree on where a case's files live.
 *
 * Fire-and-forget per file, same tradeoff as the existing blob→localStorage
 * persistence above: a disk-write failure (server not running, disk full)
 * never blocks or rolls back the case metadata, which is already saved via
 * persist() by the time this runs. Files whose bytes aren't in fileBlobStore
 * this session (too large to have been kept in memory) are silently skipped,
 * same gap the ZIP export already has and reports.
 */
/**
 * Sends only what changed between two versions of the records array — the
 * per-case half of the lost-update fix described on persist().
 *
 * Deletes run before upserts so a case that was replaced by one with a new id
 * (a merge, for instance) never briefly co-exists with its replacement.
 * Throws on the first failure so persist() can surface the storage error,
 * exactly as the previous single-write version did.
 */
async function saveRecordsDiff(prev, next, versions) {
  const prevById = new Map((prev || []).map((r) => [r.id, r]));
  const nextById = new Map((next || []).map((r) => [r.id, r]));
  const conflicts = [];

  for (const id of prevById.keys()) {
    if (!nextById.has(id)) {
      const res = await fetch(`/api/cases/${encodeURIComponent(id)}`, { method: 'DELETE' });
      if (!res.ok) throw new Error(`Failed to delete case ${id}`);
      versions.delete(id);
    }
  }

  for (const [id, record] of nextById) {
    const before = prevById.get(id);
    // Unchanged cases are skipped entirely — a one-field edit writes one row,
    // not the whole table.
    if (before && JSON.stringify(before) === JSON.stringify(record)) continue;

    const res = await fetch(`/api/cases/${encodeURIComponent(id)}`, {
      method: 'PUT',
      headers: { 'Content-Type': 'application/json' },
      // No known version = a case this browser has never loaded, i.e. new.
      body: JSON.stringify({ record, version: versions.get(id) ?? null }),
    });

    // 409 = someone else saved this case first. Collected rather than thrown,
    // so one conflict doesn't abandon the remaining saves in this batch.
    if (res.status === 409) {
      const body = await res.json();
      conflicts.push({ id, mine: record, theirs: body.current, theirVersion: body.version });
      if (body.version != null) versions.set(id, body.version);
      continue;
    }
    if (!res.ok) throw new Error(`Failed to save case ${id}`);
    const body = await res.json();
    if (body.version != null) versions.set(id, body.version);
  }

  return conflicts;
}

/**
 * Fields that genuinely differ between two versions of the same case —
 * what the conflict modal asks the user to choose between. Bookkeeping
 * fields are excluded: they always differ and are never a real decision.
 */
const CONFLICT_IGNORED_FIELDS = ['updated_at', 'history'];

function diffRecordFields(mine, theirs) {
  const fields = new Set([...Object.keys(mine || {}), ...Object.keys(theirs || {})]);
  const out = [];
  for (const field of fields) {
    if (CONFLICT_IGNORED_FIELDS.includes(field)) continue;
    if (JSON.stringify(mine?.[field]) !== JSON.stringify(theirs?.[field])) {
      out.push({ field, mine: mine?.[field], theirs: theirs?.[field] });
    }
  }
  return out;
}

async function persistFilesToServer(record) {
  const folderPath = caseFolderPath(record);
  const saved = [];
  const failed = [];
  for (const f of record.files || []) {
    const blob = getBlob(f.hash);
    // OLD: if (!blob) continue;   — skipped silently, which is how 5 real
    // documents were lost without any indication. Still not fatal (the case
    // metadata is already saved), but it must be visible.
    if (!blob) {
      failed.push({ name: f.name, reason: f.hash ? 'file bytes not in memory this session' : 'no hash — file was never stored' });
      continue;
    }
    try {
      const dataUrl = await blobToBase64(blob);
      const res = await fetch('/api/files/save', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ folderPath, filename: f.name, data: dataUrl.split(',')[1] }),
      });
      // OLD: the response was never checked, so a 400/500 from the server
      // counted as success.
      if (!res.ok) {
        failed.push({ name: f.name, reason: `server responded ${res.status}` });
      } else {
        saved.push(f.name);
      }
    } catch (e) {
      failed.push({ name: f.name, reason: String(e) });
    }
  }

  const LABEL = `FILE SAVE · ${record.complaint_no || record.id}`;
  if (failed.length > 0) {
    log(LABEL, `⚠️  ${failed.length} document(s) NOT saved to disk`, {
      folder: folderPath,
      'saved ok': saved.length ? saved : '(none)',
      'not saved': failed,
      'what this means': 'The case record was saved, but these documents are not on the server and will not appear in the Documents tab.',
    });
  } else if (saved.length > 0) {
    log(LABEL, `💾 ${saved.length} document(s) saved to disk`, { folder: folderPath, files: saved });
  }
  return { saved: saved.length, failed: failed.length };
}

async function exportAsZip(records, archive) {
  // Guarantees every restorable file is back in memory before checking
  // availability below — the mount-time restore runs in the background and
  // usually finishes well before anyone clicks Export, but this makes it
  // correct even if someone exports within moments of the page loading.
  await restoreBlobsFromStorage([
    ...records.flatMap((r) => (r.files || []).map((f) => f.hash)),
    ...(archive || []).map((a) => a.hash),
  ]);

  const entries = [];
  let skipped = 0;
  let included = 0;

  for (const r of records) {
    const basePath = caseFolderPath(r);

    for (const f of (r.files || [])) {
      const blob = getBlob(f.hash);
      if (!blob) { skipped++; continue; }
      const bytes = new Uint8Array(await blob.arrayBuffer());
      entries.push({ path: `${basePath}/${safePathSegment(f.name)}`, data: bytes });
      included++;
    }
  }

  // Orphan/unfiled evidence goes in its own top-level folder — it doesn't
  // have a complaint/year/month to file it under yet.
  for (const a of (archive || [])) {
    const blob = getBlob(a.hash);
    if (!blob) { skipped++; continue; }
    const bytes = new Uint8Array(await blob.arrayBuffer());
    entries.push({ path: `_Unfiled evidence/${safePathSegment(a.filename)}`, data: bytes });
    included++;
  }

  if (entries.length === 0) {
    return { ok: false, included: 0, skipped };
  }

  const zipBytes = createZip(entries);
  const blob = new Blob([zipBytes], { type: 'application/zip' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `cyber-tracker-documents-${new Date().toISOString().slice(0, 10)}.zip`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 30000);

  return { ok: true, included, skipped };
}

/**
 * Export the entire dataset to a multi-sheet .xlsx workbook:
 *   Sheet 1 · Master Data — one row per case with every field
 *   Sheet 2 · Archive — orphan files parked for later
 *   Sheet 3 · Audit Trail — every change event across every case
 */
function exportToExcel(records, archive) {
  const wb = XLSX.utils.book_new();

  // ---- Sheet 1: Master Data ----
  const masterRows = records.map((r) => ({
    'Unique ID':       r.unique_id ?? '',
    'Complaint No':    r.complaint_no || '',
    'Date':            r.complaint_date || '',
    'Year':            r.year || '',
    'Month':           r.month || '',
    'Category':        r.category || '',
    'Authority':       r.authority || '',
    'UTR':             r.utr || '',
    'Payment ID':      r.payment_id || '',
    'Account No':      r.account_no || '',
    'Layer':           r.mule_layer ?? '',
    'Disputed Amount (INR)': r.amount || '',
    'City':            r.city || '',
    'State':           r.state || '',
    'Police Station':  r.police_station || '',
    'Mobile':          r.mobile_number || '',
    'Merchant ID':     r.merchant_id || '',
    'Merchant Name':   r.merchant_name || '',
    'Claimed By':      r.merchant_claimant || '',
    'Remarks':         r.remarks || '',
    'Status':          r.status || 'Pending',
    'Merchant Lien Amount (INR)': r.lien_amount || '',
    'Merchant Lien Status':       r.lien_status || '',
    'Merchant Lien ID':           r.lien_id || '',
    'Merchant Lien Marked On':    r.lien_marked_at || '',
    'Notice Validity (days)': r.notice_duration_days || '',
    'Approval Status':      r.approval_status || 'Not reviewed',
    'Maker':                r.maker_name || '',
    'Checker':              r.checker_name || '',
    'Checker Score':        r.checker_score ?? '',
    'Checker Verdict':      r.checker_verdict || '',
    'Company Account Match': r.company_account_match?.label || '',
    'Merchant Registry Match': r.merchant_match?.merchant_name || '',
    'Files':           serverFolderLink(r),
    'File Count':      (r.files || []).length,
    'Created':         r.created_at || '',
    'Last Updated':    r.updated_at || '',
    'Internal ID':     r.id,
  }));
  const wsm = XLSX.utils.json_to_sheet(masterRows);
  // Set some column widths
  wsm['!cols'] = [
    { wch: 10 },
    { wch: 18 }, { wch: 12 }, { wch: 6 }, { wch: 6 }, { wch: 22 }, { wch: 26 },
    { wch: 18 }, { wch: 18 }, { wch: 18 }, { wch: 14 }, { wch: 14 }, { wch: 16 },
    { wch: 24 }, { wch: 14 }, { wch: 18 }, { wch: 40 }, { wch: 14 },
    { wch: 16 }, { wch: 12 }, { wch: 16 }, { wch: 18 },
    { wch: 20 }, { wch: 20 }, { wch: 20 }, { wch: 12 }, { wch: 22 },
    { wch: 30 }, { wch: 8 }, { wch: 22 }, { wch: 22 }, { wch: 20 },
  ];
  // Turn the Files column into real hyperlinks pointing to where each case's
  // folder will live once a real backend/server is connected — same
  // Year/Month/Complaint-No structure the ZIP export already uses. Not a
  // live link today (nothing is hosting these paths yet), but structured in
  // advance so it starts working the moment a real server exists at this path.
  // Column position is found by name rather than hardcoded, so it never goes
  // stale if columns are added/removed later.
  const filesColIndex = Object.keys(masterRows[0] || {}).indexOf('Files');
  if (filesColIndex !== -1) {
    records.forEach((r, i) => {
      const cellAddr = XLSX.utils.encode_cell({ r: i + 1, c: filesColIndex }); // +1 skips the header row
      const link = serverFolderLink(r);
      wsm[cellAddr] = {
        // Shows the readable folder path in the cell, but clicks through to
        // the Documents tab — a bare URL in every row would be unreadable.
        t: 's', v: caseFolderPath(r),
        l: { Target: link, Tooltip: `Open this case's documents: ${caseFolderPath(r)}` },
      };
    });
  }
  XLSX.utils.book_append_sheet(wb, wsm, 'Master Data');

  // ---- Sheet 2: Archive ----
  if (archive.length > 0) {
    const archiveRows = archive.map((a) => ({
      'Filename':       a.filename || '',
      'Archived At':    a.archived_at || '',
      'Complaint No':   a.fields?.complaint_no || '',
      'UTR':            a.fields?.utr || '',
      'Account No':     a.fields?.account_no || '',
      'Amount (INR)':   a.fields?.amount || '',
      'City':           a.fields?.city || '',
      'State':          a.fields?.state || '',
      'Mobile':         a.fields?.mobile_number || '',
      'Merchant':       a.fields?.merchant_id || '',
      'Source':         a.source || '',
      'Archive ID':     a.id,
    }));
    const wsa = XLSX.utils.json_to_sheet(archiveRows);
    wsa['!cols'] = [
      { wch: 36 }, { wch: 22 }, { wch: 18 }, { wch: 18 }, { wch: 18 }, { wch: 14 },
      { wch: 14 }, { wch: 16 }, { wch: 14 }, { wch: 18 }, { wch: 14 }, { wch: 20 },
    ];
    XLSX.utils.book_append_sheet(wb, wsa, 'Archive');
  }

  // ---- Sheet 3: Audit Trail ----
  const historyRows = [];
  for (const r of records) {
    for (const ev of (r.history || [])) {
      let details = '';
      if (ev.type === 'created') {
        details = ev.source === 'file'
          ? `Created from file: ${(ev.filenames || [ev.filename]).filter(Boolean).join(', ')}`
          : 'Created from pasted text';
      } else if (ev.type === 'field_edit') {
        details = (ev.changes || []).map((c) => `${FIELD_LABELS[c.field] || c.field}: ${c.from || '—'} → ${c.to || '—'}`).join(' · ');
      } else if (ev.type === 'attached_update') {
        const fnames = (ev.filenames || []).join(', ');
        const chg = (ev.changes || []).length;
        details = `Attached ${fnames}${chg > 0 ? ` (${chg} field change${chg === 1 ? '' : 's'})` : ''}`;
      } else if (ev.type === 'manual_attach') {
        details = `Attached ${ev.filename} manually — AI verdict: ${ev.aiVerdict || 'none'}`;
      }
      historyRows.push({
        'Case':      r.complaint_no || r.id,
        'Timestamp': ev.at,
        'Event':     ev.type,
        'Details':   details,
      });
    }
  }
  // Sort by timestamp descending
  historyRows.sort((a, b) => (b.Timestamp || '').localeCompare(a.Timestamp || ''));
  const wsh = XLSX.utils.json_to_sheet(historyRows);
  wsh['!cols'] = [{ wch: 20 }, { wch: 22 }, { wch: 18 }, { wch: 80 }];
  XLSX.utils.book_append_sheet(wb, wsh, 'Audit Trail');

  // ---- Sheet 4: Lien Tracker ----
  const lienRecords = records.filter((r) => computeLienInfo(r) != null);
  if (lienRecords.length > 0) {
    const lienRows = lienRecords.map((r) => {
      const info = computeLienInfo(r);
      return {
        'Complaint No':   r.complaint_no || '',
        'Bank Account':   r.account_no || '',
        'Merchant Lien Amount (INR)': r.lien_amount || '',
        'Marked On':      info.markedAt || '',
        'Notice Validity (days)': info.duration,
        'Days Elapsed':   info.daysElapsed ?? '',
        'Days Remaining': info.daysRemaining ?? '',
        'Merchant Lien Status': info.released ? 'Released' : info.isExpired ? 'Expired' : 'Active',
        'Case Status':    r.status || '',
      };
    });
    const wsl = XLSX.utils.json_to_sheet(lienRows);
    wsl['!cols'] = [
      { wch: 18 }, { wch: 20 }, { wch: 16 }, { wch: 14 }, { wch: 16 },
      { wch: 14 }, { wch: 14 }, { wch: 14 }, { wch: 16 },
    ];
    XLSX.utils.book_append_sheet(wb, wsl, 'Lien Tracker');
  }

  // Trigger download
  const today = new Date().toISOString().slice(0, 10);
  XLSX.writeFile(wb, `cyber-tracker-${today}.xlsx`);
}

function computeAttachConflicts(existingRecord, newFields) {
  const conflicts = [];
  for (const k of EXTRACTED_FIELDS) {
    const newV = newFields[k];
    if (newV == null || newV === '') continue;
    const oldV = existingRecord[k];
    if (oldV != null && oldV !== '' && String(oldV) !== String(newV)) {
      conflicts.push({ field: k, existing: oldV, new: newV });
    }
  }
  return conflicts;
}

/**
 * A differing complaint number is not an ordinary field conflict — it means
 * the file being attached almost certainly belongs to a DIFFERENT CASE, not
 * an update to this one, even if other fields (account, city, remarks) happen
 * to overlap. This gets its own check and its own, stronger warning so it
 * never gets buried as "just another field to resolve."
 */
function detectCaseIdentityMismatch(existingRecord, newFields) {
  const oldNo = existingRecord.complaint_no;
  const newNo = newFields.complaint_no;
  if (!oldNo || !newNo) return null; // can't compare — not enough info to say for sure
  if (normalizeStr(oldNo) === normalizeStr(newNo)) return null; // same case, no mismatch
  return { existingComplaintNo: oldNo, newComplaintNo: newNo };
}

function findDuplicateContentFiles(existingRecord, newFiles) {
  const dupes = [];
  const existingByHash = new Map();
  for (const f of existingRecord.files || []) {
    if (f.hash) existingByHash.set(f.hash, f);
  }
  for (const f of newFiles || []) {
    if (f.hash && existingByHash.has(f.hash)) {
      dupes.push({ newFile: f, existingFile: existingByHash.get(f.hash) });
    }
  }
  return dupes;
}

function formatDate(iso) {
  try { return new Date(iso).toLocaleString('en-IN', { dateStyle: 'medium', timeStyle: 'short' }); }
  catch { return iso; }
}

// "14 May 2024" — used anywhere a complaint_date (YYYY-MM-DD) needs to read
// like a human wrote it, matching the reference design's date columns.
function formatDateReadable(ymd) {
  if (!ymd) return '—';
  try {
    const d = new Date(ymd + 'T00:00:00');
    if (isNaN(d)) return ymd;
    return d.toLocaleDateString('en-IN', { day: '2-digit', month: 'short', year: 'numeric' });
  } catch { return ymd; }
}

function formatValue(field, v) {
  if (v == null || v === '') return '—';
  if (field === 'amount' || field === 'lien_amount') return `₹${Number(v).toLocaleString('en-IN')}`;
  return String(v);
}

/**
 * Compute lien timing info for a record.
 * Returns null if the record has no active lien to track.
 */
function computeLienInfo(record) {
  const hasLien = (record.lien_amount && record.lien_amount > 0) || record.status === 'Lien Marked';
  const released = record.lien_status === 'Released' || record.status === 'NOC Received' || record.status === 'Closed';
  if (!hasLien) return null;

  const markedAt = record.lien_marked_at || record.complaint_date || record.created_at?.slice(0, 10);
  const lienId = record.lien_id || null;
  const mule_layer = record.mule_layer ?? null;
  if (!markedAt) return { hasLien: true, released, daysElapsed: null, daysRemaining: null, percent: 0, duration: record.notice_duration_days || DEFAULT_NOTICE_DURATION_DAYS, lienId, mule_layer };

  const duration = record.notice_duration_days || DEFAULT_NOTICE_DURATION_DAYS;
  const marked = new Date(markedAt);
  const now = new Date();
  const daysElapsed = Math.floor((now - marked) / (1000 * 60 * 60 * 24));
  const daysRemaining = duration - daysElapsed;
  const percent = Math.max(0, Math.min(100, Math.round((daysElapsed / duration) * 100)));
  const isExpired = !released && daysRemaining <= 0;

  return { hasLien: true, released, isExpired, daysElapsed, daysRemaining, percent, duration, markedAt, lienId, mule_layer };
}

// Migrate old records to new schema (files array + history array)
function migrate(record) {
  const next = { ...record };
  if (!Array.isArray(next.files)) {
    next.files = record.original_filename
      ? [{ name: record.original_filename, added_at: record.created_at, source: 'auto' }]
      : [];
  }
  if (!Array.isArray(next.history)) {
    next.history = [{
      type: 'created', at: record.created_at,
      source: record.original_filename ? 'file' : 'text',
      filename: record.original_filename || null,
    }];
  }
  // Backfill lien fields for records created before lien tracking existed
  if (next.lien_amount === undefined) next.lien_amount = null;
  if (next.notice_duration_days === undefined) next.notice_duration_days = DEFAULT_NOTICE_DURATION_DAYS;
  if (next.lien_marked_at === undefined) next.lien_marked_at = null;
  if (next.lien_status === undefined) next.lien_status = null;
  if (next.lien_id === undefined) next.lien_id = null;
  // Backfill Maker/Checker fields for records created before this workflow existed
  if (next.approval_status === undefined) next.approval_status = 'Not reviewed';
  if (next.maker_name === undefined) next.maker_name = null;
  if (next.checker_name === undefined) next.checker_name = null;
  if (next.checker_score === undefined) next.checker_score = null;
  if (next.checker_verdict === undefined) next.checker_verdict = null;
  if (next.checker_issues === undefined) next.checker_issues = [];
  if (next.checker_auto_fixed === undefined) next.checker_auto_fixed = [];
  if (next.checker_summary === undefined) next.checker_summary = null;
  // Backfill archived flag — cases archived by the user, distinct from the
  // orphan-file archive. Excluded from active views (Master Data, Lien
  // Tracker, Duplicate Records, linked-case checks) but fully recoverable.
  if (next.archived === undefined) next.archived = false;
  if (next.company_account_match === undefined) next.company_account_match = null;
  if (next.merchant_match === undefined) next.merchant_match = null;
  return next;
}

/**
 * Runs migrate() over every loaded record, then backfills a sequential
 * "Unique ID" (1, 2, 3...) for any record that doesn't have one yet — the
 * app's actual primary key, distinct from complaint_no (which is now a
 * secondary/matching key, not the record's core identity). Backfilled in
 * creation order so older cases get lower numbers, like a real sequence
 * would have assigned if this had existed from the start.
 */
function migrateAll(rawRecords) {
  const migrated = rawRecords.map(migrate);
  const withIds = migrated.filter((r) => r.unique_id != null);
  const withoutIds = migrated
    .filter((r) => r.unique_id == null)
    .sort((a, b) => (a.created_at || '').localeCompare(b.created_at || ''));
  let next = withIds.length > 0 ? Math.max(...withIds.map((r) => r.unique_id)) + 1 : 1;
  for (const r of withoutIds) r.unique_id = next++;
  return migrated;
}

// ============================================================================
// Duplicate detection — Loose mode per user preference
// ============================================================================

function normalizeStr(s) { return (s || '').toString().trim().toLowerCase().replace(/\s+/g, ''); }

function last4(s) { const t = normalizeStr(s); return t.length >= 4 ? t.slice(-4) : ''; }
function last6(s) { const t = normalizeStr(s); return t.length >= 6 ? t.slice(-6) : t; }

/**
 * Security requirement: the team's own company account numbers are never
 * stored in full — only the last 6 digits are kept, with everything before
 * that replaced by 'x'. This runs once, at the moment an account is added
 * (single entry, batch paste, or extracted from a file) — the full number
 * never touches window.storage at all, only this masked form does.
 */
function maskAccountNumber(accountNo) {
  const clean = (accountNo || '').replace(/\s+/g, '');
  if (clean.length <= 6) return clean; // too short to meaningfully mask
  return 'x'.repeat(clean.length - 6) + clean.slice(-6);
}

/**
/**
 * Normalizes a company name for fuzzy matching — strips common corporate
 * suffix words (which get abbreviated inconsistently across documents:
 * "Private Limited" vs "Pvt Ltd" vs "Pvt. Ltd." are all the same company)
 * and all punctuation/spacing, leaving just the core name tokens to compare.
 */
function normalizeCompanyName(s) {
  return (s || '')
    .toString()
    .toLowerCase()
    .replace(/\b(private|pvt|limited|ltd|llp|inc|incorporated|corporation|corp|company|co)\b\.?/g, '')
    .replace(/[^a-z0-9]/g, '')
    .trim();
}

/**
 * Checks a case against the team's registered company bank accounts two
 * ways: by last-6-digit account match (OCR-tolerant, doesn't need the full
 * number), and by company name against merchant_name — useful when a
 * document clearly names the company but the account number attached to it
 * wasn't cleanly extracted or isn't the one on file. Name matching uses
 * substring containment after stripping corporate suffixes (LTD/PVT/LIMITED
 * etc.), since the same company routinely appears differently worded across
 * documents — e.g. "QUICKSUN TECHNOLOGIES PRIVATE LIMITED GURGAON" in one
 * place and "QUICKSUN TECHNOLOGIES PVT LTD" in another are the same company,
 * and an exact-string match would wrongly treat them as different.
 * Account-number match is checked first since it's the more precise signal.
 */
function matchCompanyAccount(fields, companyAccounts) {
  if (!companyAccounts || companyAccounts.length === 0) return null;

  const acctNeedle = last6(fields.account_no);
  if (acctNeedle) {
    const acctMatch = companyAccounts.find((ca) => last6(ca.account_no) === acctNeedle);
    if (acctMatch) return acctMatch;
  }

  const nameNeedle = normalizeCompanyName(fields.merchant_name);
  if (nameNeedle && nameNeedle.length >= 3) {
    const nameMatch = companyAccounts.find((ca) => {
      const registered = normalizeCompanyName(ca.company_name);
      if (!registered || registered.length < 3) return false;
      return nameNeedle.includes(registered) || registered.includes(nameNeedle);
    });
    if (nameMatch) return nameMatch;
  }

  return null;
}

/**
 * Matches an extracted merchant_id against the team's Merchant registry —
 * exact match on the normalized ID (a VPA/merchant ID isn't a sensitive bank
 * secret the way an account number is, so no partial-digit masking needed
 * here, unlike matchCompanyAccount above).
 */
function matchMerchant(merchantId, merchants) {
  const needle = normalizeStr(merchantId);
  if (!needle || !merchants || merchants.length === 0) return null;
  return merchants.find((m) => normalizeStr(m.merchant_id) === needle) || null;
}

/**
 * Pure builder — constructs a new case record object with no side effects
 * (no state writes, no persistence). Used by both the manual "Save to master
 * data" path and the automatic-save path, so a case looks identical whether
 * a human clicked Save or the system decided it was clean enough to skip that.
 */
/**
 * True if any of a case's files were classified by Agent 1 as an NOC or a
 * Closure/Unfreeze Notice — both mean the same practical thing (the hold on
 * the account is being released), just worded differently. Drives automatic
 * status/lien updates so a human doesn't have to notice and change these by
 * hand every time one of these documents comes in.
 */
function hasClosureDocument(files) {
  return (files || []).some((f) => f.document_type === 'NOC' || f.document_type === 'Closure / Unfreeze Notice');
}

const DOC_TYPE_SLUGS = {
  'Complaint Copy': 'complaint_copy',
  'NOC': 'noc',
  'Closure / Unfreeze Notice': 'closure_notice',
  'Lien / Freeze Notice': 'lien_notice',
  'Bank Reply / Advisory': 'bank_reply',
  'Evidence': 'evidence',
  'Court Order': 'court_order',
  'Other Authority Notice': 'other_notice',
};

function docTypeSlug(docType) {
  return DOC_TYPE_SLUGS[docType] || 'document';
}

function getFileExtension(filename) {
  const m = (filename || '').match(/\.([a-zA-Z0-9]+)$/);
  return m ? m[1].toLowerCase() : '';
}

/**
 * Renames every file attached to a case to complaint_no_documenttype[_n].ext
 * — e.g. "32902260012534_evidence_1.pdf" — the sequence number only appears
 * when there's more than one file of that SAME document type on the case.
 * Original filenames are preserved under original_name (never discarded —
 * shown as a tooltip wherever the file is listed) so nothing is actually
 * lost, only the "official" name changes. Re-run on the FULL file list any
 * time it changes (not just newly added files), since adding a second
 * evidence file means the first one now needs a "_1" it didn't have before.
 */
function renameFilesForCase(complaintNo, files) {
  const base = complaintNo ? safePathSegment(complaintNo) : 'unfiled';
  const typeCounts = {};
  for (const f of (files || [])) {
    const slug = docTypeSlug(f.document_type);
    typeCounts[slug] = (typeCounts[slug] || 0) + 1;
  }
  const seenSoFar = {};
  return (files || []).map((f) => {
    const slug = docTypeSlug(f.document_type);
    const ext = getFileExtension(f.name);
    let seq = null;
    if (typeCounts[slug] > 1) {
      seenSoFar[slug] = (seenSoFar[slug] || 0) + 1;
      seq = seenSoFar[slug];
    }
    const newName = `${base}_${slug}${seq != null ? '_' + seq : ''}${ext ? '.' + ext : ''}`;
    return { ...f, original_name: f.original_name || f.name, name: newName };
  });
}

/** The app's actual primary key — next sequential integer after whatever's currently in use. */
function nextUniqueId(records) {
  return records.length > 0 ? Math.max(0, ...records.map((r) => r.unique_id || 0)) + 1 : 1;
}

function buildNewRecord(rawFields, files, checker, companyAccounts, autoSaved, merchants, uniqueId) {
  // Safety net for dates that didn't come from extraction — e.g. typed by hand
  // into the review screen's Date field, which accepts free text.
  const fields = normalizeFieldsDate(rawFields);
  const id = newId();
  const now = new Date().toISOString();

  let approval_status = 'Not reviewed';
  if (checker) {
    if (checker.recommendation === 'AUTOMATIC_APPROVAL_RECOMMENDED') approval_status = 'Approved';
    else if (checker.recommendation === 'REJECT_INVALID_FILE') approval_status = 'Rejected';
    else approval_status = 'Pending Checker review';
  }

  const companyMatch = matchCompanyAccount(fields, companyAccounts);
  const merchantMatch = matchMerchant(fields.merchant_id, merchants);
  const hasConfirmedLien = fields.lien_amount != null;
  // If the file itself is an NOC or closure notice, that's the LATEST state —
  // it takes priority over a lien-marked signal even if the same document
  // mentions an earlier freeze, since a closure supersedes it.
  const isClosure = hasClosureDocument(files);

  // When this case matches one of the team's own company accounts or a
  // registered merchant, the amount that actually matters to them is the
  // disputed/held figure for THEIR specific transaction — not the
  // complaint's total fraud amount, which may span many unrelated hops in
  // a long money trail. Deterministic, not left to extraction alone, since
  // this is a rule we can enforce reliably in code.
  const hasOrgMatch = !!(companyMatch || merchantMatch);
  const effectiveAmount = (hasOrgMatch && fields.lien_amount != null) ? fields.lien_amount : fields.amount;

  // Lien status priority: a closure/NOC document is the most authoritative,
  // most-recent signal and always wins. Otherwise, if this case matches a
  // registered merchant whose OWN registry entry already has a real lien
  // status (Active/Released — not the default "None"/"Requested"), that's
  // the team's own record of this merchant's standing and takes priority
  // over guessing from this one document. Falls back to the ordinary
  // lien_amount-implies-Active rule if neither applies.
  const merchantLienStatus = (merchantMatch && ['Active', 'Released'].includes(merchantMatch.lien_status)) ? merchantMatch.lien_status : null;
  const effectiveLienStatus = isClosure ? 'Released' : (merchantLienStatus || (hasConfirmedLien ? 'Active' : null));
  const effectiveCaseStatus = isClosure ? 'NOC Received' : (effectiveLienStatus === 'Active' ? 'Lien Marked' : 'Pending');

  return {
    ...fields,
    id,
    unique_id: uniqueId,
    // OLD — sliced fixed positions, so a non-ISO date produced NaN / negative
    // months and a mis-filed folder:
    //   year: fields.complaint_date ? Number(fields.complaint_date.slice(0, 4)) : new Date().getFullYear(),
    //   month: fields.complaint_date ? Number(fields.complaint_date.slice(5, 7)) : new Date().getMonth() + 1,
    // NEW — validated. No date at all still falls back to today (unchanged);
    // a date that isn't real ISO now yields null, so the case lands in
    // "Unknown year/Unknown month" where it is visible, rather than being
    // silently filed somewhere wrong.
    year: fields.complaint_date
      ? (yearMonthFromDate(fields.complaint_date)?.year ?? null)
      : new Date().getFullYear(),
    month: fields.complaint_date
      ? (yearMonthFromDate(fields.complaint_date)?.month ?? null)
      : new Date().getMonth() + 1,
    amount: effectiveAmount,
    status: effectiveCaseStatus,
    archived: false,
    company_account_match: companyMatch ? { id: companyMatch.id, label: companyMatch.label } : null,
    merchant_match: merchantMatch ? { id: merchantMatch.id, merchant_name: merchantMatch.merchant_name, lien_status: merchantMatch.lien_status } : null,
    lien_amount: fields.lien_amount ?? null,
    lien_status: effectiveLienStatus,
    lien_id: fields.lien_id ?? null,
    notice_duration_days: DEFAULT_NOTICE_DURATION_DAYS,
    lien_marked_at: fields.lien_marked_at ?? null,
    approval_status,
    maker_name: MAKER_NAME,
    checker_name: checker ? CHECKER_NAME : null,
    checker_score: checker?.score ?? null,
    checker_verdict: checker?.verdict ?? null,
    checker_issues: checker?.flaggedIssues ?? [],
    checker_auto_fixed: checker?.autoFixed ?? [],
    checker_summary: checker?.summary ?? null,
    files: renameFilesForCase(fields.complaint_no, (files || []).map((f) => ({ name: f.name, size: f.size, type: f.type, hash: f.hash, document_type: f.document_type || null, document_type_reason: f.document_type_reason || null, added_at: now, source: 'auto' }))),
    history: [
      {
        type: 'created', at: now,
        source: files && files.length ? 'file' : 'text',
        filenames: (files || []).map((f) => f.name),
      },
      ...(checker ? [{
        type: 'checker_audit', at: now,
        verdict: checker.verdict, score: checker.score,
        recommendation: checker.recommendation, summary: checker.summary,
      }] : []),
      ...(autoSaved ? [{ type: 'auto_saved', at: now }] : []),
    ],
    created_at: now,
    updated_at: now,
  };
}

function daysBetween(a, b) {
  if (!a || !b) return Infinity;
  const da = new Date(a); const db = new Date(b);
  if (isNaN(da) || isNaN(db)) return Infinity;
  return Math.abs((da - db) / (1000 * 60 * 60 * 24));
}

/**
 * Compare a candidate record (from fields) against an existing record.
 * Returns { strength: 'strong' | 'linked' | 'weak' | null, reasons: [] }
 *
 * - 'strong'  = definitely same case (same complaint no / UTR / payment ID)
 * - 'linked'  = different case, shared suspect infrastructure (same account / mobile / merchant
 *              but different complaint no) — a mule account reused across cases
 * - 'weak'    = possibly related, softer signals
 *
 * `sensitivity` controls how aggressively the WEAK tier flags things:
 *   'strict'   — weak tier disabled entirely; only strong/linked signals flag
 *   'balanced' — moderate thresholds (14-day window, 1.2x amount ratio)
 *   'loose'    — wide thresholds (30-day window, 1.5x amount ratio) — default
 */
const SENSITIVITY_PRESETS = {
  strict:   { enabled: false, dateWindow: 0,  amountRatio: 1 },
  balanced: { enabled: true,  dateWindow: 14, amountRatio: 1.2 },
  loose:    { enabled: true,  dateWindow: 30, amountRatio: 1.5 },
};

function compareRecords(a, b, sensitivity = 'loose') {
  const preset = SENSITIVITY_PRESETS[sensitivity] || SENSITIVITY_PRESETS.loose;
  const reasons = [];
  const strongReasons = [];

  // Strong signals — unique to a specific fraud/transaction
  if (a.complaint_no && b.complaint_no && normalizeStr(a.complaint_no) === normalizeStr(b.complaint_no)) {
    strongReasons.push('Same complaint no');
  }
  if (a.utr && b.utr && normalizeStr(a.utr) === normalizeStr(b.utr)) {
    strongReasons.push('Same UTR');
  }
  if (a.payment_id && b.payment_id && normalizeStr(a.payment_id) === normalizeStr(b.payment_id)) {
    strongReasons.push('Same payment ID');
  }

  if (strongReasons.length > 0) {
    return { strength: 'strong', reasons: strongReasons };
  }

  // If both have complaint_no and they DIFFER, they are definitely different cases —
  // even if they share a suspect account. Downgrade any overlap to 'linked'.
  const differentComplaintNos = a.complaint_no && b.complaint_no
    && normalizeStr(a.complaint_no) !== normalizeStr(b.complaint_no);

  // Linked signals — shared fraud infrastructure across different cases
  // (always checked regardless of sensitivity — this is identity, not fuzziness)
  const linkedReasons = [];
  if (a.account_no && b.account_no && normalizeStr(a.account_no) === normalizeStr(b.account_no)) {
    linkedReasons.push(`Same suspect account (${a.account_no})`);
  }
  if (a.mobile_number && b.mobile_number && normalizeStr(a.mobile_number) === normalizeStr(b.mobile_number)) {
    linkedReasons.push('Same mobile number');
  }
  if (a.merchant_id && b.merchant_id && normalizeStr(a.merchant_id) === normalizeStr(b.merchant_id)) {
    linkedReasons.push('Same merchant / VPA');
  }

  if (linkedReasons.length > 0) {
    return { strength: 'linked', reasons: linkedReasons };
  }

  if (!preset.enabled) {
    return { strength: null, reasons: [] };
  }

  // Weak signals — softer heuristics, thresholds scale with sensitivity
  if (a.account_no && b.account_no && last4(a.account_no) && last4(a.account_no) === last4(b.account_no)) {
    reasons.push('Last 4 digits of account match');
  }
  // Same city+state, close date, close amount
  const sameLoc = a.city && b.city && normalizeStr(a.city) === normalizeStr(b.city)
    && a.state && b.state && normalizeStr(a.state) === normalizeStr(b.state);
  const closeDate = daysBetween(a.complaint_date, b.complaint_date) <= preset.dateWindow;
  const closeAmount = a.amount && b.amount &&
    Math.max(a.amount, b.amount) / Math.min(a.amount, b.amount) <= preset.amountRatio;
  if (sameLoc && closeDate && closeAmount) {
    reasons.push('Same city+state, similar date and amount');
  }
  if (sameLoc && a.authority && b.authority && normalizeStr(a.authority) === normalizeStr(b.authority) && closeDate) {
    reasons.push('Same authority and location, close in time');
  }

  return reasons.length > 0 ? { strength: 'weak', reasons } : { strength: null, reasons: [] };
}

function findMatches(newFields, existingRecords, sensitivity = 'loose') {
  const strong = [], linked = [], weak = [];
  for (const r of existingRecords) {
    const cmp = compareRecords(newFields, r, sensitivity);
    if (cmp.strength === 'strong') strong.push({ record: r, reasons: cmp.reasons });
    else if (cmp.strength === 'linked') linked.push({ record: r, reasons: cmp.reasons });
    else if (cmp.strength === 'weak') weak.push({ record: r, reasons: cmp.reasons });
  }
  return { strong, linked, weak };
}

/**
 * For a given record, find all OTHER records in the master data that are LINKED —
 * i.e., different cases that share suspect infrastructure (account / mobile / merchant).
 */
function findLinkedRecords(record, allRecords, sensitivity = 'loose') {
  const linked = [];
  for (const r of allRecords) {
    if (r.id === record.id) continue;
    const cmp = compareRecords(record, r, sensitivity);
    if (cmp.strength === 'linked') linked.push({ record: r, reasons: cmp.reasons });
  }
  return linked;
}

// ============================================================================
// Diff + merge logic
// ============================================================================

function computeDiff(oldRecord, newFields) {
  const changes = [];
  // Include status separately.
  //
  // LIEN_FIELDS belongs here too. The Merchant Lien inputs in RecordDetail set
  // `dirty`, which enables the Save changes button — but this diff decides
  // whether anything is actually saved, and it used to look at EXTRACTED_FIELDS
  // only. Two consequences, both silent:
  //   - A lien-only edit produced an empty diff, so requestUpdate() returned at
  //     `changes.length === 0`: no confirm modal, no PUT, no console error. The
  //     click simply did nothing.
  //   - A lien edit bundled with, say, a Remarks edit did save the Remarks, but
  //     doUpdate() applies `changes` and nothing else, so the lien values were
  //     dropped on the floor.
  const keys = [...EXTRACTED_FIELDS, ...LIEN_FIELDS, 'status'];
  for (const k of keys) {
    const oldV = oldRecord[k];
    const newV = newFields[k];
    const oldNorm = oldV == null ? '' : String(oldV);
    const newNorm = newV == null ? '' : String(newV);
    if (oldNorm !== newNorm) changes.push({ field: k, from: oldV, to: newV });
  }
  return changes;
}

function isCrucialChange(change) {
  if (CRUCIAL_FIELDS.includes(change.field)) return true;
  if (change.field === 'amount') {
    const a = Number(change.from) || 0;
    const b = Number(change.to) || 0;
    if (a === 0 || b === 0) return true;
    const ratio = Math.max(a, b) / Math.min(a, b);
    return ratio >= 5;
  }
  if (change.field === 'complaint_date') {
    return daysBetween(change.from, change.to) > 90;
  }
  return false;
}

// ============================================================================
// Multi-file smart clustering
// ============================================================================

/**
 * Groups a batch of extracted files into clusters that share any strong identifier
 * (complaint_no, UTR, payment_id, account_no). Uses union-find so transitively
 * linked files (A shares complaint_no with B, B shares UTR with C) all end up together.
 *
 * Returns:
 *   clusters — arrays of file indices that belong together, each with an AI-remark
 *              explaining WHY they were grouped
 *   ungrouped — indices of files with no identifier at all (need human decision)
 */
function clusterResults(results) {
  // Same-case identifiers (unique per fraud/transaction)
  const SAME_CASE_KEYS = ['complaint_no', 'utr', 'payment_id'];
  // Linked-case identifiers (shared suspect infrastructure across cases)
  const LINK_KEYS = ['account_no', 'mobile_number', 'merchant_id'];

  // Union-find
  const parent = results.map((_, i) => i);
  function find(x) {
    while (parent[x] !== x) { parent[x] = parent[parent[x]]; x = parent[x]; }
    return x;
  }
  function union(a, b) { parent[find(a)] = find(b); }

  // Pass 1: union on definite same-case identifiers
  for (let i = 0; i < results.length; i++) {
    for (let j = i + 1; j < results.length; j++) {
      for (const k of SAME_CASE_KEYS) {
        const vi = normalizeStr(results[i].fields[k]);
        const vj = normalizeStr(results[j].fields[k]);
        if (vi && vj && vi === vj) { union(i, j); break; }
      }
    }
  }

  // Pass 2: union on account_no BUT only when complaint_no doesn't disprove it
  // (if both have a complaint_no and they differ, they're different cases regardless)
  for (let i = 0; i < results.length; i++) {
    for (let j = i + 1; j < results.length; j++) {
      const cniA = normalizeStr(results[i].fields.complaint_no);
      const cniB = normalizeStr(results[j].fields.complaint_no);
      if (cniA && cniB && cniA !== cniB) continue; // definitely different cases

      const aA = normalizeStr(results[i].fields.account_no);
      const aB = normalizeStr(results[j].fields.account_no);
      if (aA && aB && aA === aB) union(i, j);
    }
  }

  // Group indices by their root
  const groupMap = new Map();
  for (let i = 0; i < results.length; i++) {
    const root = find(i);
    if (!groupMap.has(root)) groupMap.set(root, []);
    groupMap.get(root).push(i);
  }

  const clusters = [];
  const ungrouped = [];

  const ALL_ID_KEYS = [...SAME_CASE_KEYS, ...LINK_KEYS];

  for (const indices of groupMap.values()) {
    // Does this group have ANY identifier?
    const hasAnyId = indices.some((i) => ALL_ID_KEYS.some((k) => results[i].fields[k]));

    if (indices.length === 1 && !hasAnyId) {
      ungrouped.push(indices[0]);
      continue;
    }

    // Figure out what identifier the group shares (for the AI remark)
    let sharedKey = null, sharedValue = null;
    for (const k of ALL_ID_KEYS) {
      const vals = indices.map((i) => normalizeStr(results[i].fields[k])).filter(Boolean);
      if (vals.length >= 2 && vals.every((v) => v === vals[0])) {
        sharedKey = k;
        sharedValue = results[indices.find((i) => normalizeStr(results[i].fields[k]))].fields[k];
        break;
      }
    }
    // Fallback — single file with an ID
    if (!sharedKey && indices.length === 1) {
      for (const k of ALL_ID_KEYS) {
        if (results[indices[0]].fields[k]) {
          sharedKey = k;
          sharedValue = results[indices[0]].fields[k];
          break;
        }
      }
    }

    let remark;
    if (indices.length === 1) {
      remark = sharedKey
        ? `Only file with ${FIELD_LABELS[sharedKey]} ${sharedValue} — save as its own case.`
        : 'Single file — save as its own case.';
    } else if (sharedKey) {
      remark = `These ${indices.length} files share ${FIELD_LABELS[sharedKey]} ${sharedValue} — very likely the same case.`;
    } else {
      remark = `${indices.length} files transitively linked by shared identifiers — likely the same case.`;
    }

    clusters.push({ indices, sharedKey, sharedValue, remark });
  }

  // Compute cross-cluster links — different cases that share suspect infrastructure
  const clusterLinks = [];
  for (let ci = 0; ci < clusters.length; ci++) {
    for (let cj = ci + 1; cj < clusters.length; cj++) {
      const reasons = [];
      for (const key of LINK_KEYS) {
        const iVals = new Set();
        for (const idx of clusters[ci].indices) {
          const v = normalizeStr(results[idx].fields[key]);
          if (v) iVals.add(v);
        }
        for (const idx of clusters[cj].indices) {
          const v = normalizeStr(results[idx].fields[key]);
          if (v && iVals.has(v)) {
            reasons.push({ key, value: results[idx].fields[key] });
            break;
          }
        }
      }
      if (reasons.length > 0) clusterLinks.push({ from: ci, to: cj, reasons });
    }
  }

  return { clusters, ungrouped, clusterLinks };
}

function mergeExtractions(results) {
  // Merge non-null values, prefer first non-null. Combine remarks.
  const merged = { ...EMPTY_FIELDS };
  for (const k of EXTRACTED_FIELDS) {
    for (const r of results) {
      if (r.fields[k] != null && r.fields[k] !== '' && merged[k] == null) {
        merged[k] = r.fields[k];
      }
    }
  }
  const allRemarks = results.map((r) => r.fields.remarks).filter(Boolean);
  if (allRemarks.length > 1) merged.remarks = allRemarks.join(' · ');
  return merged;
}

// ============================================================================
// Main App
// ============================================================================

export default function App() {
  // A `?documents=2023/Aug/12345` query param (produced by the Excel export's
  // Files column) opens the Documents tab already drilled into that folder.
  // Read once at mount — plain state, no router needed for a single link.
  const documentsDeepLink = useMemo(() => {
    if (typeof window === 'undefined') return [];
    const p = new URLSearchParams(window.location.search).get('documents');
    return p ? p.split('/').filter(Boolean) : [];
  }, []);
  const [view, setView] = useState(documentsDeepLink.length > 0 ? 'documents' : 'dashboard'); // 'dashboard' | 'master' | 'archive'
  const [pendingQueue, setPendingQueue] = useState([]); // items being reviewed
  const [selected, setSelected] = useState(null);
  const [recentlyOpened, setRecentlyOpened] = useState([]); // record IDs, most-recent first (in-memory only)
  const [records, setRecords] = useState([]);
  const [archive, setArchive] = useState([]);           // orphan files with no clear identifier
  const [duplicateSensitivity, setDuplicateSensitivity] = useState('loose'); // 'strict' | 'balanced' | 'loose'
  const [companyAccounts, setCompanyAccounts] = useState([]); // registered organization bank accounts, for last-6-digit cross-checks
  // Names only (never full account numbers) — safe to hand to Agent 1 so it
  // can actively look for the team's own company in a document, rather than
  // extracting blindly and hoping whichever account it picks happens to match.
  const companyNames = useMemo(() => companyAccounts.map((ca) => ca.company_name).filter(Boolean), [companyAccounts]);
  // Last-6-digit suffixes only — the full account number is never stored
  // anywhere (masked at the moment it's added), so this is genuinely all
  // there is to hand Agent 1 for scanning a document's account numbers.
  const companyAccountSuffixes = useMemo(() => companyAccounts.map((ca) => (ca.account_no || '').slice(-6)).filter((s) => s.length === 6), [companyAccounts]);
  const [authorityTypes, setAuthorityTypes] = useState(DEFAULT_AUTHORITY_TYPES); // user-managed classification list
  const [merchants, setMerchants] = useState([]); // registered merchants — id, register no, lien status, claimant
  const [loading, setLoading] = useState(true);
  const [blobsRestoredTick, setBlobsRestoredTick] = useState(0); // bumped after background blob restore finishes, purely to force a re-render — fileBlobStore is a plain Map, not React state, so hasBlob()-driven UI (View buttons etc.) wouldn't otherwise notice restored files becoming available
  const [storageError, setStorageError] = useState(null);
  // Last successfully-saved snapshot of `records`, used by persist() to work
  // out which individual cases changed. A ref, not state, because updating it
  // must never trigger a re-render.
  const prevRecordsRef = useRef([]);
  // Server version per case id, for optimistic locking. A ref (not state) and
  // kept outside the records themselves so a version bump never makes a record
  // look changed to the save-diff above.
  const versionsRef = useRef(new Map());
  const [versionConflicts, setVersionConflicts] = useState(null); // [{id, mine, theirs, theirVersion}]
  // Mirrored into a ref so the polling loop can read it without the interval
  // needing to be torn down and recreated on every change.
  const versionConflictsRef = useRef(null);
  versionConflictsRef.current = versionConflicts;
  const [uploadError, setUploadError] = useState(null); // shows a visible banner instead of a blocked browser alert()
  const [exportNotice, setExportNotice] = useState(null); // informational banner after a ZIP export completes
  const [autoSaveNotice, setAutoSaveNotice] = useState(null); // informational banner after case(s) save automatically
  const [viewingFile, setViewingFile] = useState(null); // {url, type, name} — in-page file viewer, since window.open() is blocked here

  // Modals — only one open at a time
  const [batchReview, setBatchReview] = useState(null);             // {clusters, ungrouped, results}
  const [duplicateCheck, setDuplicateCheck] = useState(null);       // {pending, strong: [], weak: []}
  const [editConfirm, setEditConfirm] = useState(null);             // {changes, hasCrucial, onConfirm}
  const [attachReview, setAttachReview] = useState(null);           // {existingRecord, newFields, files, conflicts, dupFiles, source}
  const [caseMismatchReview, setCaseMismatchReview] = useState(null); // {existingRecord, newFields, files, checker, source, mismatch}
  const [mergePicker, setMergePicker] = useState(null);              // the source record while picking a merge target
  const [caseMergeReview, setCaseMergeReview] = useState(null);      // {source, target, conflicts, dupFiles, mismatch}
  const [archiveItemDetail, setArchiveItemDetail] = useState(null); // the archive item currently opened in its detail modal
  const [archiveMergePicker, setArchiveMergePicker] = useState(null); // the archive item currently picking a case to attach into
  const [busy, setBusy] = useState(null);                           // string status while running long ops
  const [confirmDialog, setConfirmDialog] = useState(null);         // { title, message, confirmLabel, danger, onConfirm }

  function askConfirm(opts) {
    setConfirmDialog({
      ...opts,
      onConfirm: async () => {
        await opts.onConfirm();
        setConfirmDialog(null);
      },
    });
  }

  function openRecord(record) {
    setSelected(record);
    setView('master');
    setRecentlyOpened((prev) => {
      const withoutDupe = prev.filter((id) => id !== record.id);
      return [record.id, ...withoutDupe].slice(0, 10);
    });
  }

  useEffect(() => {
    (async () => {
      let loadedRecords = [];
      let loadedArchive = [];
      // OLD — one blob holding every case:
      //   const result = await window.storage.get('complaints-all');
      //   if (result && result.value) { ...JSON.parse(result.value)... }
      // NEW — one row per case. The server migrates any existing blob into
      // the cases table automatically on first start, so nothing is lost.
      try {
        const res = await fetch('/api/cases');
        if (res.ok) {
          const data = await res.json();
          loadedRecords = migrateAll(data.records || []);
          setRecords(loadedRecords);
          // Baseline for the diff in persist() — without this, the first save
          // of the session would re-send every loaded case as if it were new.
          prevRecordsRef.current = loadedRecords;
          versionsRef.current = new Map(Object.entries(data.versions || {}));
          // Starting point for the live-sync poll. From the server's clock, so
          // a browser whose time is off can't miss changes.
          lastSyncRef.current = data.now || null;
        }
      } catch (e) {}
      try {
        const arch = await window.storage.get('archive-all');
        if (arch && arch.value) { loadedArchive = JSON.parse(arch.value); setArchive(loadedArchive); }
      } catch (e) {}
      try {
        const sens = await window.storage.get('settings-sensitivity');
        if (sens && sens.value) setDuplicateSensitivity(sens.value);
      } catch (e) {}
      try {
        const accts = await window.storage.get('company-accounts');
        if (accts && accts.value) setCompanyAccounts(JSON.parse(accts.value));
      } catch (e) {}
      try {
        const at = await window.storage.get('authority-types');
        if (at && at.value) setAuthorityTypes(JSON.parse(at.value));
      } catch (e) {}
      try {
        const merch = await window.storage.get('merchants-all');
        if (merch && merch.value) setMerchants(JSON.parse(merch.value));
      } catch (e) {}
      setLoading(false);

      // Runs after the UI is already usable — re-populates fileBlobStore
      // for every file hash referenced by a loaded case or archive item, so
      // View/Export work on files from an earlier session without the user
      // having to do anything. Not awaited: files finish restoring in the
      // background while the person is already looking at their data.
      const allHashes = [
        ...loadedRecords.flatMap((r) => (r.files || []).map((f) => f.hash)),
        ...loadedArchive.map((a) => a.hash),
      ];
      restoreBlobsFromStorage(allHashes).then(() => setBlobsRestoredTick((t) => t + 1));
    })();
  }, []);

  async function persistArchive(next) {
    setArchive(next);
    try { await window.storage.set('archive-all', JSON.stringify(next)); } catch (e) {}
  }

  async function updateSensitivity(level) {
    setDuplicateSensitivity(level);
    try { await window.storage.set('settings-sensitivity', level); } catch (e) {}
  }

  // ---- Authority types registry ----
  async function addAuthorityType(name) {
    const trimmed = name.trim();
    if (!trimmed || authorityTypes.includes(trimmed)) return;
    const next = [...authorityTypes, trimmed];
    setAuthorityTypes(next);
    try { await window.storage.set('authority-types', JSON.stringify(next)); } catch (e) {}
  }
  async function deleteAuthorityType(name) {
    const next = authorityTypes.filter((t) => t !== name);
    setAuthorityTypes(next);
    try { await window.storage.set('authority-types', JSON.stringify(next)); } catch (e) {}
  }

  // ---- Merchant registry ----
  async function addMerchant(merchant) {
    const next = [...merchants, {
      id: 'MER-' + Date.now().toString(36).toUpperCase() + '-' + Math.random().toString(36).slice(2, 6).toUpperCase(),
      merchant_name: merchant.merchant_name,
      merchant_id: merchant.merchant_id,
      register_number: merchant.register_number || null,
      lien_status: merchant.lien_status || 'None',
      claimant_name: merchant.claimant_name || null,
      added_at: new Date().toISOString(),
      updated_at: new Date().toISOString(),
    }];
    setMerchants(next);
    try { await window.storage.set('merchants-all', JSON.stringify(next)); } catch (e) {}
  }
  async function updateMerchant(id, patch) {
    const next = merchants.map((m) => m.id === id ? { ...m, ...patch, updated_at: new Date().toISOString() } : m);
    setMerchants(next);
    try { await window.storage.set('merchants-all', JSON.stringify(next)); } catch (e) {}

    // If the lien status itself changed, this merchant's standing is now
    // different from what any matching case currently shows — reflect it
    // there too, rather than leaving cases with a stale lien status the
    // human has to notice and fix one by one.
    if (patch.lien_status && ['Active', 'Released'].includes(patch.lien_status)) {
      const now = new Date().toISOString();
      const impliedStatus = patch.lien_status === 'Released' ? 'NOC Received' : 'Lien Marked';
      let anyChanged = false;
      const updatedRecords = records.map((r) => {
        if (r.archived || !r.merchant_match || r.merchant_match.id !== id) return r;
        if (r.status === 'Closed') return r; // never downgrade a fully closed case
        if (r.lien_status === patch.lien_status) return r; // already in sync
        anyChanged = true;
        return {
          ...r,
          lien_status: patch.lien_status,
          status: r.status === 'Pending' ? impliedStatus : r.status,
          merchant_match: { ...r.merchant_match, lien_status: patch.lien_status },
          updated_at: now,
          history: [...r.history, {
            type: 'merchant_lien_sync', at: now,
            from: r.lien_status, to: patch.lien_status,
            merchantName: r.merchant_match.merchant_name,
          }],
        };
      });
      if (anyChanged) await persist(updatedRecords);
    }
  }

  // Keeps the Merchant registry in sync with whatever merchant details show
  // up in cases — updates an existing entry's claimant if a case reveals a
  // new one, or registers a merchant we've never seen before. Distinct from
  // Company Accounts (which the team curates deliberately, since those are
  // their own money) — merchants are entities encountered in cases, so
  // auto-tracking them here is lower-risk and saves manual bookkeeping.
  async function syncMerchantRegistry(fields) {
    if (!fields.merchant_id) return;
    const existing = matchMerchant(fields.merchant_id, merchants);
    if (existing) {
      const patch = {};
      if (fields.merchant_name && fields.merchant_name !== existing.merchant_name) patch.merchant_name = fields.merchant_name;
      if (fields.merchant_claimant && fields.merchant_claimant !== existing.claimant_name) patch.claimant_name = fields.merchant_claimant;
      if (Object.keys(patch).length > 0) await updateMerchant(existing.id, patch);
    } else if (fields.merchant_name) {
      await addMerchant({
        merchant_name: fields.merchant_name,
        merchant_id: fields.merchant_id,
        register_number: null,
        lien_status: 'None',
        claimant_name: fields.merchant_claimant || null,
      });
    }
  }

  async function deleteMerchant(id) {
    const next = merchants.filter((m) => m.id !== id);
    setMerchants(next);
    try { await window.storage.set('merchants-all', JSON.stringify(next)); } catch (e) {}
  }

  async function addCompanyAccount(account) {
    // Security requirement: never store the full account number — only the
    // last 6 digits, masked, from the moment it's added. The full number
    // exists in memory just long enough to compute this and is then discarded.
    const next = [...companyAccounts, {
      id: 'ACCT-' + Date.now().toString(36).toUpperCase() + '-' + Math.random().toString(36).slice(2, 6).toUpperCase(),
      label: account.label,
      company_name: account.company_name || null,
      account_no: maskAccountNumber(account.account_no),
      bank_name: account.bank_name || null,
      ifsc: account.ifsc || null,
      added_at: new Date().toISOString(),
    }];
    setCompanyAccounts(next);
    try { await window.storage.set('company-accounts', JSON.stringify(next)); } catch (e) {}
  }

  // Batch add — from pasted text (one account per line) or extracted from a
  // file. Every entry gets masked the same way as a single manual add.
  async function addCompanyAccountsBatch(accountList) {
    const now = new Date().toISOString();
    const newEntries = accountList
      .filter((a) => a.account_no)
      .map((a, i) => ({
        id: 'ACCT-' + Date.now().toString(36).toUpperCase() + '-' + i + '-' + Math.random().toString(36).slice(2, 6).toUpperCase(),
        label: a.label || `Company account ${companyAccounts.length + i + 1}`,
        company_name: a.company_name || null,
        account_no: maskAccountNumber(a.account_no),
        bank_name: a.bank_name || null,
        ifsc: a.ifsc || null,
        added_at: now,
      }));
    const next = [...companyAccounts, ...newEntries];
    setCompanyAccounts(next);
    try { await window.storage.set('company-accounts', JSON.stringify(next)); } catch (e) {}
    return newEntries.length;
  }

  async function deleteCompanyAccount(id) {
    const next = companyAccounts.filter((a) => a.id !== id);
    setCompanyAccounts(next);
    try { await window.storage.set('company-accounts', JSON.stringify(next)); } catch (e) {}
  }

  // Lets an existing entry actually be edited (label, company name, bank
  // details, and/or the account number itself) instead of only being
  // deletable-and-re-added — re-masks the account number the same way a
  // fresh add would, if a new one is provided.
  async function updateCompanyAccount(id, patch) {
    const next = companyAccounts.map((a) => {
      if (a.id !== id) return a;
      const updated = { ...a, ...patch };
      if (patch.account_no) updated.account_no = maskAccountNumber(patch.account_no);
      return updated;
    });
    setCompanyAccounts(next);
    try { await window.storage.set('company-accounts', JSON.stringify(next)); } catch (e) {}
  }

  useEffect(() => {
    if (selected || pendingQueue.length > 0) window.scrollTo({ top: 0, behavior: 'smooth' });
  }, [selected, pendingQueue.length]);

  // Listen for view-file requests dispatched by viewBlob() — see comment there
  // on why this can't just be window.open().
  useEffect(() => {
    function handleViewFile(e) {
      // Revoke any previously open object URL before replacing it
      setViewingFile((prev) => {
        if (prev?.url) URL.revokeObjectURL(prev.url);
        return e.detail;
      });
    }
    window.addEventListener('ct-view-file', handleViewFile);
    return () => window.removeEventListener('ct-view-file', handleViewFile);
  }, []);

  function closeFileViewer() {
    if (viewingFile?.url) URL.revokeObjectURL(viewingFile.url);
    setViewingFile(null);
  }

  // OLD — rewrote EVERY case on every save:
  //   await window.storage.set('complaints-all', JSON.stringify(next));
  // Because the whole array was written from whatever this browser happened
  // to hold in memory, a second tab or a second user saving from state loaded
  // earlier silently wiped the other's cases.
  //
  // NEW — same signature, so all 15 call sites are unchanged. Internally it
  // now diffs against the last-saved snapshot and sends only the cases that
  // actually changed, each to its own row (PUT/DELETE /api/cases/:id).
  // A save touching case A can no longer overwrite case B.
  async function persist(next) {
    setRecords(next);
    try {
      const conflicts = await saveRecordsDiff(prevRecordsRef.current, next, versionsRef.current);
      // The baseline must reflect what is actually stored on the server, so a
      // conflicted case keeps THEIR value here — not the local edit that was
      // rejected. Otherwise the next save would see "no change" and quietly
      // drop the user's work.
      prevRecordsRef.current = conflicts.length === 0
        ? next
        : next.map((r) => {
            const c = conflicts.find((x) => x.id === r.id);
            return c && c.theirs ? c.theirs : r;
          });
      setStorageError(null);
      if (conflicts.length > 0) setVersionConflicts(conflicts);
    } catch (e) {
      setStorageError('Could not save to persistent storage.');
    }
  }

  // ---- Live sync: pick up other people's changes ------------------------
  //
  // Each browser only read the database once, at page load, so a case saved by
  // one person stayed invisible to everyone else until they refreshed. This
  // polls for changes since the last sync and merges them in.
  //
  // TWO RECORDS ARE DELIBERATELY NEVER OVERWRITTEN:
  //  1. The case currently open in the detail view. RecordDetail keeps its own
  //     copy of the fields and resets it whenever record.updated_at changes,
  //     so merging over an open case would silently discard whatever the user
  //     had typed. Optimistic locking still protects them when they save.
  //  2. Nothing at all while the conflict modal is open — the user is midway
  //     through a decision about specific values.
  const lastSyncRef = useRef(null);
  const selectedIdRef = useRef(null);
  selectedIdRef.current = selected?.id ?? null;

  async function syncFromServer() {
    if (!lastSyncRef.current) return;          // initial load hasn't finished
    if (versionConflictsRef.current) return;   // mid-decision, leave state alone
    try {
      const res = await fetch(`/api/cases?since=${encodeURIComponent(lastSyncRef.current)}`);
      if (!res.ok) return;
      const data = await res.json();
      lastSyncRef.current = data.now || lastSyncRef.current;

      const incoming = (data.records || []).filter((r) => r.id !== selectedIdRef.current);
      const deleted = new Set((data.deletedIds || []).filter((id) => id !== selectedIdRef.current));
      if (incoming.length === 0 && deleted.size === 0) return;

      for (const [id, v] of Object.entries(data.versions || {})) {
        if (id !== selectedIdRef.current) versionsRef.current.set(id, v);
      }

      const merge = (list) => {
        const byId = new Map(migrateAll(incoming).map((r) => [r.id, r]));
        const merged = list
          .filter((r) => !deleted.has(r.id))
          .map((r) => byId.get(r.id) || r);
        // Anything incoming that wasn't already present is a new case from
        // someone else — prepend so it is visible without scrolling.
        const existing = new Set(merged.map((r) => r.id));
        const added = [...byId.values()].filter((r) => !existing.has(r.id));
        return [...added, ...merged];
      };

      setRecords((rs) => {
        const next = merge(rs);
        // The save-diff baseline must move too, otherwise the next save would
        // treat every synced record as a local change and re-send it.
        prevRecordsRef.current = merge(prevRecordsRef.current);
        return next;
      });
    } catch {
      // Offline or server restarting — the next tick tries again.
    }
  }

  useEffect(() => {
    const POLL_MS = 20000;
    const timer = setInterval(syncFromServer, POLL_MS);
    // Catches the common case of a tab left open for hours: checking on focus
    // is far more useful than any polling interval.
    const onFocus = () => syncFromServer();
    window.addEventListener('focus', onFocus);
    return () => { clearInterval(timer); window.removeEventListener('focus', onFocus); };
  }, []);

  /**
   * Applies the user's per-field choices from the conflict modal and saves
   * again — this time against the version the server actually holds, so the
   * write succeeds.
   */
  async function resolveVersionConflicts(resolved) {
    const byId = new Map(resolved.map((r) => [r.id, r]));
    const next = records.map((r) => byId.get(r.id) || r);
    setVersionConflicts(null);
    await persist(next);
  }

  // ---- Upload handlers ----

  async function handleFiles(files) {
    if (files.length === 0) return;
    setUploadError(null);
    setBusy(`Reading ${files.length} file${files.length > 1 ? 's' : ''} with Claude…`);
    try {
      const results = [];
      for (const file of files) {
        const [extracted, hash] = await Promise.all([extractFile(file, authorityTypes, companyNames, companyAccountSuffixes), computeFileHash(file)]);
        storeBlob(hash, file);
        // document_type/reason describe THIS FILE, not the case — pull them off
        // the case-level fields and attach to the file's own metadata instead.
        const { document_type, document_type_reason, ...fields } = extracted;
        results.push({
          fields,
          file: { name: file.name, size: file.size, type: file.type, hash, document_type: document_type || null, document_type_reason: document_type_reason || null },
        });
      }
      setBusy(null);

      if (results.length === 1) {
        setBusy('Checking the extraction…');
        const result = await evaluateForAutoSave(results[0].fields, [results[0].file], records.filter((r) => !r.archived));
        setBusy(null);
        if (result.autoSave) {
          await persist([result.record, ...records]);
          await persistFilesToServer(result.record);
          await syncMerchantRegistry(result.record);
          setAutoSaveNotice(`Saved "${result.record.complaint_no || result.record.id}" automatically — the extraction looked clean. Check the Checker queue whenever you'd like to review it.`);
        } else {
          // OLD: pushToReviewQueue(result.fields, result.files);
          // NEW — pass Agent 2's result through so ExtractReview doesn't re-run it.
          pushToReviewQueue(result.fields, result.files, result.checker);
        }
        return;
      }

      // Multi-file: cluster by shared identifiers
      const { clusters, ungrouped, clusterLinks } = clusterResults(results);

      // Always show the batch review modal for 2+ files — even when everything
      // clusters cleanly. Silently auto-merging risked hiding a wrongful merge
      // whenever Agent 1's extraction was slightly inconsistent between calls
      // (e.g. a complaint_no fails to extract on one file, so the "different
      // complaint_no" safety check can't fire, and a shared account number
      // pulls unrelated cases together without you ever seeing it happen).
      setBatchReview({ clusters, ungrouped, clusterLinks, results });
    } catch (e) {
      setBusy(null);
      setUploadError(e.message);
    }
  }

  async function handleText(text) {
    if (!text.trim()) return;
    setUploadError(null);
    setBusy('Reading with Claude…');
    try {
      const fields = await callClaude([
        { type: 'text', text: `Extract from this text. Return only the JSON object.\n\n---\n${text}` },
      ], authorityTypes, companyNames, companyAccountSuffixes);
      setBusy('Checking the extraction…');
      const result = await evaluateForAutoSave(fields, [], records.filter((r) => !r.archived));
      setBusy(null);
      if (result.autoSave) {
        await persist([result.record, ...records]);
        await persistFilesToServer(result.record);
        await syncMerchantRegistry(result.record);
        setAutoSaveNotice(`Saved "${result.record.complaint_no || result.record.id}" automatically — the extraction looked clean. Check the Checker queue whenever you'd like to review it.`);
      } else {
        // OLD: pushToReviewQueue(result.fields, result.files);
        // NEW — pass Agent 2's result through so ExtractReview doesn't re-run it.
        pushToReviewQueue(result.fields, result.files, result.checker);
      }
    } catch (e) {
      setBusy(null);
      setUploadError(e.message);
    }
  }

  // ---- Batch review resolution ----

  async function commitBatch(decisions) {
    // decisions = {
    //   clusterActions: Map<clusterIndex, 'merge' | 'split'>,
    //   ungroupedActions: Map<origIndex, 'alone' | 'discard' | { attachToClusterIndex: n }>,
    // }
    const { clusters, ungrouped, results } = batchReview;
    const batches = [];

    clusters.forEach((cluster, ci) => {
      const action = decisions.clusterActions.get(ci) || 'merge';
      const clusterResArr = cluster.indices.map((i) => results[i]);

      // Any ungrouped files attached to this cluster?
      const attached = [];
      for (const ui of ungrouped) {
        const decision = decisions.ungroupedActions.get(ui);
        if (decision && typeof decision === 'object' && decision.attachToClusterIndex === ci) {
          attached.push(results[ui]);
        }
      }

      if (action === 'merge') {
        const combined = [...clusterResArr, ...attached];
        batches.push({
          fields: mergeExtractions(combined),
          files: combined.map((r) => r.file),
        });
      } else {
        // Split — each cluster file alone
        for (const r of clusterResArr) {
          batches.push({ fields: r.fields, files: [r.file] });
        }
        // Any attached ungrouped go alone too
        for (const r of attached) {
          batches.push({ fields: r.fields, files: [r.file] });
        }
      }
    });

    // Handle ungrouped that aren't attached
    const newArchiveItems = [];
    for (const ui of ungrouped) {
      const decision = decisions.ungroupedActions.get(ui) || 'alone';
      if (decision === 'alone') {
        batches.push({ fields: results[ui].fields, files: [results[ui].file] });
      } else if (decision === 'archive') {
        newArchiveItems.push({
          id: 'ARC-' + Date.now().toString(36).toUpperCase() + '-' + Math.random().toString(36).slice(2, 6).toUpperCase(),
          filename: results[ui].file.name,
          size: results[ui].file.size,
          type: results[ui].file.type,
          hash: results[ui].file.hash,
          document_type: results[ui].file.document_type || null,
          document_type_reason: results[ui].file.document_type_reason || null,
          fields: results[ui].fields,
          archived_at: new Date().toISOString(),
          source: 'batch-upload',
        });
      }
      // 'discard' or object (already attached) → skip
    }

    setBatchReview(null);
    if (newArchiveItems.length > 0) {
      persistArchive([...newArchiveItems, ...archive]);
    }

    // Evaluate each resulting case individually — clean ones save straight to
    // master data, the rest go to the review queue. Processed sequentially
    // (not in parallel) against a locally-accumulating list so a case that
    // auto-saves earlier in this same batch is visible to the duplicate
    // check for the next one, rather than everything checking against a
    // stale snapshot of records from before the batch started.
    setBusy(`Checking ${batches.length} case${batches.length === 1 ? '' : 's'}…`);
    let localRecords = records.filter((r) => !r.archived);
    const newlySaved = [];
    const toQueue = [];
    for (const item of batches) {
      const result = await evaluateForAutoSave(item.fields, item.files, localRecords);
      if (result.autoSave) {
        newlySaved.push(result.record);
        localRecords = [result.record, ...localRecords];
      } else {
        // OLD — dropped result.checker, forcing ExtractReview to re-run Agent 2:
        // toQueue.push({
        //   fields: result.fields, files: result.files,
        //   _queueId: 'Q-' + Date.now().toString(36) + '-' + toQueue.length + '-' + Math.random().toString(36).slice(2, 8),
        // });
        // NEW — carries the audit through with the queued item.
        toQueue.push({
          fields: result.fields, files: result.files, checker: result.checker,
          _queueId: 'Q-' + Date.now().toString(36) + '-' + toQueue.length + '-' + Math.random().toString(36).slice(2, 8),
        });
      }
    }
    setBusy(null);

    if (newlySaved.length > 0) {
      await persist([...newlySaved, ...records]);
      for (const rec of newlySaved) await persistFilesToServer(rec);
      for (const rec of newlySaved) await syncMerchantRegistry(rec);
      setAutoSaveNotice(
        `Saved ${newlySaved.length} case${newlySaved.length === 1 ? '' : 's'} automatically — the extraction looked clean.` +
        (toQueue.length > 0 ? ` ${toQueue.length} other${toQueue.length === 1 ? '' : 's'} need${toQueue.length === 1 ? 's' : ''} your review below.` : ' Check the Checker queue whenever you\'d like to review them.')
      );
    }
    if (toQueue.length > 0) {
      setPendingQueue((q) => [...q, ...toQueue]);
    }
  }

  // ---- Archive handlers ----

  async function deleteArchiveItem(id) {
    await persistArchive(archive.filter((a) => a.id !== id));
  }

  async function updateArchiveItemNotes(id, notes) {
    await persistArchive(archive.map((a) => a.id === id ? { ...a, notes } : a));
  }

  // Attach an archived (orphan) file directly onto an existing saved case —
  // distinct from "Move to master data", which creates a brand NEW case.
  // Goes through the same case-identity and field-conflict checks as any
  // other attach, so it can't silently merge into the wrong complaint.
  function attachArchiveItemToTarget(archiveItem, targetId) {
    const target = records.find((r) => r.id === targetId);
    if (!target) return;
    setArchiveMergePicker(null);

    const fileMeta = {
      name: archiveItem.filename, size: archiveItem.size, type: archiveItem.type, hash: archiveItem.hash,
      document_type: archiveItem.document_type || null, document_type_reason: archiveItem.document_type_reason || null,
    };
    const newFields = archiveItem.fields || {};

    const mismatch = detectCaseIdentityMismatch(target, newFields);
    if (mismatch) {
      setCaseMismatchReview({ existingRecord: target, newFields, files: [fileMeta], checker: null, source: 'archive-merge', mismatch, archiveItemId: archiveItem.id });
      return;
    }

    const conflicts = computeAttachConflicts(target, newFields);
    const dupFiles = findDuplicateContentFiles(target, [fileMeta]);
    if (conflicts.length > 0 || dupFiles.length > 0) {
      setAttachReview({ existingRecord: target, newFields, files: [fileMeta], conflicts, dupFiles, source: 'archive-merge', checker: null, archiveItemId: archiveItem.id });
      return;
    }

    (async () => {
      await performAttach(targetId, newFields, [fileMeta], new Map(), new Map(), 'archive-merge', null);
      await persistArchive(archive.filter((a) => a.id !== archiveItem.id));
      setArchiveItemDetail(null);
    })();
  }

  async function promoteArchiveToRecord(archiveItem) {
    const files = [{ name: archiveItem.filename, size: archiveItem.size, type: archiveItem.type, hash: archiveItem.hash, document_type: archiveItem.document_type || null, document_type_reason: archiveItem.document_type_reason || null }];

    setBusy('Checking the extraction…');
    const result = await evaluateForAutoSave(archiveItem.fields, files, records.filter((r) => !r.archived));
    setBusy(null);

    if (result.autoSave) {
      await persist([result.record, ...records]);
      await persistFilesToServer(result.record);
      await syncMerchantRegistry(result.record);
      setAutoSaveNotice(`Saved "${result.record.complaint_no || result.record.id}" automatically — the extraction looked clean. Check the Checker queue whenever you'd like to review it.`);
    } else {
      // OLD: pushToReviewQueue(result.fields, result.files);
      // NEW — pass Agent 2's result through so ExtractReview doesn't re-run it.
      pushToReviewQueue(result.fields, result.files, result.checker);
    }
    await persistArchive(archive.filter((a) => a.id !== archiveItem.id));
    setArchiveItemDetail(null);
  }

  function clearArchive() {
    askConfirm({
      title: 'Empty the archive?',
      message: `This will remove all ${archive.length} archived file${archive.length === 1 ? '' : 's'}. This cannot be undone.`,
      confirmLabel: 'Empty archive',
      danger: true,
      onConfirm: () => persistArchive([]),
    });
  }

  function cancelBatch() {
    setBatchReview(null);
  }

  // ---- Save flow: from Review, run dup check first ----

  // ---- Auto-save evaluation ----
  // The single decision point for "does this case need a human, or is it
  // clean enough to save itself?" Used by every intake path (single file,
  // pasted text, each case inside a batch, and archive promotion) so the
  // rule is applied consistently everywhere, not just in one place.
  //
  // A case always goes to a human when ANY of these are true:
  //   - no complaint_no (evidence-only / transaction-only — same bar the
  //     archive-suggestion banners already use)
  //   - Agent 1 wasn't confident it read the ack/complaint number correctly
  //   - Agent 2 (Checker) didn't come back with a clean auto-approval
  //   - it matches (or is AI-confirmed as linked to) an existing case
  // Takes `currentRecords` explicitly rather than reading `records` state
  // directly, so a batch can auto-save several cases in a row without each
  // one's duplicate-check running against a stale list that's missing the
  // ones just saved earlier in the same batch.
  async function evaluateForAutoSave(fields, files, currentRecords) {
    const companyMatch = matchCompanyAccount(fields, companyAccounts);
    const merchantMatch = matchMerchant(fields.merchant_id, merchants);
    const withMatch = {
      ...fields,
      company_account_match: companyMatch ? { id: companyMatch.id, label: companyMatch.label } : null,
      merchant_match: merchantMatch ? { id: merchantMatch.id, merchant_name: merchantMatch.merchant_name, lien_status: merchantMatch.lien_status } : null,
    };

    let checker = null;
    try {
      // OLD: checker = await callAgent2Checker(withMatch);
      // NEW — tag with the file name so this call's log line can be matched
      // back to its Agent 1 extraction call for the same document. `files`
      // here is the metadata shape built in handleFiles/handleText
      // ({ name, size, type, hash, ... }), not a raw File object.
      checker = await callAgent2Checker(withMatch, files[0]?.name);
    } catch (e) {
      checker = null; // Checker failing counts as "not clean" — let a human look
    }

    let finalFields = withMatch;
    if (checker?.autoFixed?.length > 0) {
      finalFields = { ...withMatch };
      for (const fix of checker.autoFixed) finalFields[fix.field] = fix.to;
    }

    const noComplaintNo = !finalFields.complaint_no;
    const lowConfidence = finalFields.complaint_no_confidence === 'low';
    const checkerNotClean = !checker || checker.recommendation !== 'AUTOMATIC_APPROVAL_RECOMMENDED';
    // A date like 01/05/2026 could be 1 May or 5 January — parseAnyDate assumed
    // DD/MM but nothing in the document confirms it, and the year/month drive
    // which folder the documents are filed in. Worth thirty seconds of a
    // human's time rather than a silently mis-filed case.
    const ambiguousDate = finalFields.complaint_date_ambiguous === true;

    let hasDuplicateMatch = false;
    if (!noComplaintNo) {
      const rawMatches = findMatches(finalFields, currentRecords, duplicateSensitivity);
      const needsReasoning = rawMatches.linked.length > 0 || rawMatches.weak.length > 0;
      const matches = needsReasoning ? await refineMatchesWithReasoning(finalFields, rawMatches) : rawMatches;
      hasDuplicateMatch = matches.strong.length > 0 || matches.linked.length > 0 || matches.weak.length > 0;
    }

    // OLD: const needsHuman = noComplaintNo || lowConfidence || checkerNotClean || hasDuplicateMatch;
    const needsHuman = noComplaintNo || lowConfidence || checkerNotClean || hasDuplicateMatch || ambiguousDate;

    if (!needsHuman) {
      const record = buildNewRecord(finalFields, files, checker, companyAccounts, true, merchants, nextUniqueId(currentRecords));
      return { autoSave: true, record };
    }
    // OLD — threw away the Agent 2 result that was just paid for, so
    // ExtractReview had to call Agent 2 again on the identical fields:
    // return { autoSave: false, fields: finalFields, files };
    // NEW — hand the checker result onward so the review screen can reuse it.
    return { autoSave: false, fields: finalFields, files, checker };
  }

  // OLD — dropped the checker result:
  // function pushToReviewQueue(fields, files) {
  //   const queueId = 'Q-' + Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 8);
  //   setPendingQueue((q) => [...q, { fields, files, _queueId: queueId }]);
  // }
  // NEW — carries the already-computed Agent 2 audit through to the review screen.
  function pushToReviewQueue(fields, files, checker = null) {
    const queueId = 'Q-' + Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 8);
    setPendingQueue((q) => [...q, { fields, files, checker, _queueId: queueId }]);
  }

  async function requestSave(fields, files, checker) {
    const rawMatches = findMatches(fields, records.filter((r) => !r.archived), duplicateSensitivity);
    // Strong matches (identical complaint_no/UTR/payment_id) are normally
    // certain enough to skip AI reasoning — but only between two properly-
    // identified complaints. If THIS upload has no complaint_no of its own
    // (a bare transaction log or evidence file), a matching UTR/payment_id is
    // a transaction reference match, not a case-identity match, and needs the
    // same real-world reasoning as the linked/weak tiers. The ExtractReview
    // save button's own "Saving…" state stays visible for the whole
    // duration, so no separate loading UI is needed here.
    const noComplaintNo = !fields.complaint_no;
    const needsReasoning = rawMatches.linked.length > 0 || rawMatches.weak.length > 0
      || (noComplaintNo && rawMatches.strong.length > 0);
    let matches = rawMatches;
    if (needsReasoning) {
      matches = await refineMatchesWithReasoning(fields, rawMatches, { includeStrong: noComplaintNo });
    }
    if (matches.strong.length > 0 || matches.linked.length > 0 || matches.weak.length > 0) {
      setDuplicateCheck({ pending: { fields, files, checker }, ...matches });
    } else {
      doSaveNew(fields, files, checker);
    }
  }

  async function doSaveNew(fields, files, checker) {
    const record = buildNewRecord(fields, files, checker, companyAccounts, false, merchants, nextUniqueId(records));
    await persist([record, ...records]);
    await persistFilesToServer(record);
    await syncMerchantRegistry(fields);
    dequeue();
    setDuplicateCheck(null);
  }

  function doAttachAsUpdate(existingId, fields, files, checker) {
    const record = records.find((r) => r.id === existingId);
    if (!record) return;

    // Case-identity check FIRST — a differing complaint number means this is
    // very likely a different case, not an update, regardless of any other
    // field overlap. This must never be silently treated as a routine conflict.
    const mismatch = detectCaseIdentityMismatch(record, fields);
    if (mismatch) {
      setCaseMismatchReview({ existingRecord: record, newFields: fields, files: files || [], checker, source: 'update', mismatch });
      return;
    }

    const conflicts = computeAttachConflicts(record, fields);
    const dupFiles = findDuplicateContentFiles(record, files || []);

    if (conflicts.length > 0 || dupFiles.length > 0) {
      setAttachReview({
        existingRecord: record,
        newFields: fields,
        files: files || [],
        conflicts,
        dupFiles,
        source: 'update',
        checker,
      });
      return;
    }
    performAttach(existingId, fields, files || [], new Map(), new Map(), 'update', checker);
  }

  // ---- Case-identity mismatch resolution ----

  async function resolveMismatchSaveAsNew() {
    if (!caseMismatchReview) return;
    const { newFields, files, checker, archiveItemId } = caseMismatchReview;
    setCaseMismatchReview(null);
    await doSaveNew(newFields, files, checker);
    if (archiveItemId) await persistArchive(archive.filter((a) => a.id !== archiveItemId));
  }

  async function resolveMismatchAttachAnyway() {
    if (!caseMismatchReview) return;
    const { existingRecord, newFields, files, checker, source, archiveItemId } = caseMismatchReview;
    setCaseMismatchReview(null);

    const conflicts = computeAttachConflicts(existingRecord, newFields);
    const dupFiles = findDuplicateContentFiles(existingRecord, files || []);
    if (conflicts.length > 0 || dupFiles.length > 0) {
      setAttachReview({ existingRecord, newFields, files: files || [], conflicts, dupFiles, source, checker, archiveItemId });
      return;
    }
    await performAttach(existingRecord.id, newFields, files || [], new Map(), new Map(), source, checker);
    if (archiveItemId) await persistArchive(archive.filter((a) => a.id !== archiveItemId));
  }

  function resolveMismatchCancel() {
    setCaseMismatchReview(null);
  }

  // ---- Merge a whole saved case into another saved case ----
  // For when a case was saved standalone (e.g. an evidence file with no UTR
  // or complaint number) but turns out to belong to an existing case.

  function requestCaseMerge(sourceId, targetId) {
    const source = records.find((r) => r.id === sourceId);
    const target = records.find((r) => r.id === targetId);
    if (!source || !target || sourceId === targetId) return;

    const mismatch = detectCaseIdentityMismatch(target, source);
    const conflicts = computeAttachConflicts(target, source);
    const dupFiles = findDuplicateContentFiles(target, source.files || []);

    setMergePicker(null);
    setCaseMergeReview({ source, target, conflicts, dupFiles, mismatch });
  }

  async function performCaseMerge(sourceId, targetId, resolutions, fileDecisions) {
    const source = records.find((r) => r.id === sourceId);
    const target = records.find((r) => r.id === targetId);
    if (!source || !target) return;

    const now = new Date().toISOString();
    const merged = { ...target };
    const changes = [];

    for (const k of EXTRACTED_FIELDS) {
      const newV = source[k];
      if (newV == null || newV === '') continue;
      const oldV = target[k];

      if (oldV == null || oldV === '' || String(oldV) === String(newV)) {
        if (String(newV) !== String(oldV)) { changes.push({ field: k, from: oldV, to: newV }); merged[k] = newV; }
        continue;
      }

      const decision = resolutions.get(k) || 'keep';
      if (decision === 'new') {
        changes.push({ field: k, from: oldV, to: newV });
        merged[k] = newV;
      } else if (decision === 'both') {
        const isTextField = ['remarks', 'authority', 'category', 'city', 'state', 'police_station', 'merchant_id'].includes(k);
        if (isTextField) {
          const combined = `${oldV} · ${newV}`;
          changes.push({ field: k, from: oldV, to: combined });
          merged[k] = combined;
        } else {
          const note = `[${FIELD_LABELS[k]} from merged case ${source.complaint_no || source.id}: ${formatValue(k, newV)}]`;
          const nextRemarks = merged.remarks ? `${merged.remarks} · ${note}` : note;
          changes.push({ field: 'remarks', from: merged.remarks, to: nextRemarks });
          merged.remarks = nextRemarks;
        }
      }
      // 'keep' → no change
    }

    // Merge files, honoring any dup-file decisions
    const filesToAdd = [];
    const filesToReplace = new Map();
    for (const f of (source.files || [])) {
      if (f.hash) {
        const existing = (target.files || []).find((ef) => ef.hash === f.hash);
        if (existing) {
          const decision = fileDecisions.get(f.hash) || 'both';
          if (decision === 'discard') continue;
          if (decision === 'replace') { filesToReplace.set(existing.hash, f); continue; }
        }
      }
      filesToAdd.push({ ...f, added_at: now, source: 'merged' });
    }
    let mergedFiles = (target.files || []).map((ef) => {
      if (filesToReplace.has(ef.hash)) {
        const nf = filesToReplace.get(ef.hash);
        return { ...nf, added_at: now, source: 'merged', replaced: ef.name };
      }
      return ef;
    });
    mergedFiles = [...mergedFiles, ...filesToAdd];
    mergedFiles = renameFilesForCase(merged.complaint_no, mergedFiles);

    merged.files = mergedFiles;
    merged.updated_at = now;
    if (source.complaint_date && !target.complaint_date) {
      merged.year = source.year;
      merged.month = source.month;
    }

    merged.history = [
      ...target.history,
      {
        type: 'case_merged_in', at: now,
        mergedCaseId: source.id,
        mergedComplaintNo: source.complaint_no || null,
        filenames: (source.files || []).map((f) => f.name),
        changes,
      },
    ];

    // Single atomic update: replace target with merged version, drop the source
    // case entirely — its fields and files now live on the target.
    const next = records
      .map((r) => (r.id === targetId ? merged : r))
      .filter((r) => r.id !== sourceId);

    await persist(next);
    await persistFilesToServer(merged);
    setCaseMergeReview(null);
    setSelected(merged);
  }

  async function performAttach(existingId, newFields, files, resolutions, fileDecisions, source, checker) {
    // resolutions: Map<field, 'keep' | 'new' | 'both'>
    // fileDecisions: Map<newFileHash, 'replace' | 'both' | 'discard'>  (only for dup files)
    const record = records.find((r) => r.id === existingId);
    if (!record) return;

    // Compute merged fields
    const merged = { ...record };
    const changes = [];
    for (const k of EXTRACTED_FIELDS) {
      const newV = newFields[k];
      if (newV == null || newV === '') continue;
      const oldV = record[k];

      if (oldV == null || oldV === '' || String(oldV) === String(newV)) {
        if (String(newV) !== String(oldV)) {
          changes.push({ field: k, from: oldV, to: newV });
          merged[k] = newV;
        }
        continue;
      }

      // Conflict — apply resolution (default: keep existing)
      const decision = resolutions.get(k) || 'keep';
      if (decision === 'new') {
        changes.push({ field: k, from: oldV, to: newV });
        merged[k] = newV;
      } else if (decision === 'both') {
        // Concatenate for text-ish fields, else keep existing + append to remarks
        const isTextField = ['remarks', 'authority', 'category', 'city', 'state', 'police_station', 'merchant_id'].includes(k);
        if (isTextField) {
          const combined = `${oldV} · ${newV}`;
          changes.push({ field: k, from: oldV, to: combined });
          merged[k] = combined;
        } else {
          // For amount / dates / IDs: keep old but note in remarks
          const note = `[${FIELD_LABELS[k]} in new file: ${formatValue(k, newV)}]`;
          const nextRemarks = merged.remarks ? `${merged.remarks} · ${note}` : note;
          if (nextRemarks !== record.remarks) {
            changes.push({ field: 'remarks', from: record.remarks, to: nextRemarks });
            merged.remarks = nextRemarks;
          }
        }
      }
      // 'keep' → no change
    }

    // Re-check against registered company accounts and merchants using the
    // merged (final) values, in case this update changed either.
    const companyMatch = matchCompanyAccount(merged, companyAccounts);
    merged.company_account_match = companyMatch ? { id: companyMatch.id, label: companyMatch.label } : null;
    const merchantMatch = matchMerchant(merged.merchant_id, merchants);
    merged.merchant_match = merchantMatch ? { id: merchantMatch.id, merchant_name: merchantMatch.merchant_name, lien_status: merchantMatch.lien_status } : null;

    // Same two deterministic rules as a fresh save: when this case involves
    // one of the team's own company accounts or a registered merchant, the
    // disputed/held figure is the amount that matters — not the complaint's
    // total fraud amount — and a registered merchant's own recorded lien
    // status (Active/Released) takes priority over guessing from one document.
    if ((companyMatch || merchantMatch) && newFields.lien_amount != null && String(newFields.lien_amount) !== String(merged.amount)) {
      changes.push({ field: 'amount', from: merged.amount, to: newFields.lien_amount });
      merged.amount = newFields.lien_amount;
    }
    if (merchantMatch && ['Active', 'Released'].includes(merchantMatch.lien_status) && record.status !== 'Closed') {
      if (merged.lien_status !== merchantMatch.lien_status) {
        changes.push({ field: 'lien_status', from: merged.lien_status, to: merchantMatch.lien_status });
        merged.lien_status = merchantMatch.lien_status;
      }
      const impliedStatus = merchantMatch.lien_status === 'Released' ? 'NOC Received' : 'Lien Marked';
      if (merged.status === 'Pending' && merged.status !== impliedStatus) {
        changes.push({ field: 'status', from: merged.status, to: impliedStatus });
        merged.status = impliedStatus;
      }
    }

    // If this update's file confirms lien data (e.g. a bank's lien-confirmation
    // notice attached after the original complaint), reflect it — same
    // "don't leave it for a human to notice and re-enter" reasoning as a
    // fresh save. Only touches these fields when the new file actually
    // provides a value, and only when it differs from what's already there.
    if (newFields.lien_amount != null && String(newFields.lien_amount) !== String(record.lien_amount)) {
      changes.push({ field: 'lien_amount', from: record.lien_amount, to: newFields.lien_amount });
      merged.lien_amount = newFields.lien_amount;
      merged.lien_status = 'Active';
      merged.status = merged.status === 'Pending' ? 'Lien Marked' : merged.status;
    }
    if (newFields.lien_id != null && newFields.lien_id !== record.lien_id) {
      changes.push({ field: 'lien_id', from: record.lien_id, to: newFields.lien_id });
      merged.lien_id = newFields.lien_id;
    }
    if (newFields.lien_marked_at != null && newFields.lien_marked_at !== record.lien_marked_at) {
      changes.push({ field: 'lien_marked_at', from: record.lien_marked_at, to: newFields.lien_marked_at });
      merged.lien_marked_at = newFields.lien_marked_at;
    }

    // If one of the files being attached NOW is an NOC or closure notice,
    // that's a definitive signal the hold is being released — update the
    // case's status and lien automatically rather than leaving a human to
    // notice a new file arrived and change these by hand. Never downgrades
    // a case that's already fully Closed.
    if (hasClosureDocument(files) && record.status !== 'Closed') {
      if (merged.status !== 'NOC Received') {
        changes.push({ field: 'status', from: merged.status, to: 'NOC Received' });
        merged.status = 'NOC Received';
      }
      if (merged.lien_status !== 'Released') {
        changes.push({ field: 'lien_status', from: merged.lien_status, to: 'Released' });
        merged.lien_status = 'Released';
      }
    }

    // Handle files
    const now = new Date().toISOString();
    const filesToAdd = [];
    const filesToReplace = new Map(); // old-hash → new-file
    for (const f of files || []) {
      if (f.hash) {
        const existing = (record.files || []).find((ef) => ef.hash === f.hash);
        if (existing) {
          const decision = fileDecisions.get(f.hash) || 'both';
          if (decision === 'discard') continue;
          if (decision === 'replace') { filesToReplace.set(existing.hash, f); continue; }
          // 'both' — fall through and add
        }
      }
      filesToAdd.push({
        name: f.name, size: f.size, type: f.type, hash: f.hash,
        document_type: f.document_type || null, document_type_reason: f.document_type_reason || null,
        added_at: now, source,
      });
    }

    let mergedFiles = (record.files || []).map((ef) => {
      if (filesToReplace.has(ef.hash)) {
        const nf = filesToReplace.get(ef.hash);
        return {
          name: nf.name, size: nf.size, type: nf.type, hash: nf.hash,
          document_type: nf.document_type || null, document_type_reason: nf.document_type_reason || null,
          added_at: now, source, replaced: ef.name,
        };
      }
      return ef;
    });
    mergedFiles = [...mergedFiles, ...filesToAdd];
    mergedFiles = renameFilesForCase(merged.complaint_no, mergedFiles);

    merged.files = mergedFiles;
    merged.updated_at = now;
    if (newFields.complaint_date) {
      // OLD: Number(...slice(0,4)) || record.year  — a malformed date could
      // still yield a negative month, which is truthy and so survived the ||.
      const ym = yearMonthFromDate(newFields.complaint_date);
      merged.year = ym ? ym.year : record.year;
      merged.month = ym ? ym.month : record.month;
    }

    // If this update went through Agent 2 (Checker), refresh the approval
    // status to reflect the latest audit — the case has new information.
    if (checker) {
      let approval_status = 'Pending Checker review';
      if (checker.recommendation === 'AUTOMATIC_APPROVAL_RECOMMENDED') approval_status = 'Approved';
      else if (checker.recommendation === 'REJECT_INVALID_FILE') approval_status = 'Rejected';
      merged.approval_status = approval_status;
      merged.maker_name = merged.maker_name || MAKER_NAME;
      merged.checker_name = CHECKER_NAME;
      merged.checker_score = checker.score;
      merged.checker_verdict = checker.verdict;
      merged.checker_issues = checker.flaggedIssues;
      merged.checker_auto_fixed = checker.autoFixed;
      merged.checker_summary = checker.summary;
    }

    const historyEntry = source === 'manual'
      ? { type: 'manual_attach', at: now, filenames: filesToAdd.map((f) => f.name), changes }
      : { type: 'attached_update', at: now, filenames: filesToAdd.map((f) => f.name), changes };

    merged.history = [
      ...record.history,
      historyEntry,
      ...(checker ? [{
        type: 'checker_audit', at: now,
        verdict: checker.verdict, score: checker.score,
        recommendation: checker.recommendation, summary: checker.summary,
      }] : []),
    ];

    const next = records.map((r) => (r.id === existingId ? merged : r));
    await persist(next);
    await persistFilesToServer(merged);
    await syncMerchantRegistry(merged);
    dequeue();
    setDuplicateCheck(null);
    setAttachReview(null);
    setSelected(next.find((r) => r.id === existingId) || null);
  }

  function dequeue() {
    setPendingQueue((q) => q.slice(1));
  }

  function discardCurrent() {
    dequeue();
  }

  // Archive the current review item instead of saving it as a case — for
  // files with no complaint no / UTR / payment ID / account, which usually
  // don't deserve to become their own case (see the noComplaintNo /
  // transactionOnly logic in ExtractReview above).
  async function archiveFromReview(fields, files) {
    const now = new Date().toISOString();
    if (files && files.length > 0) {
      const newItems = files.map((f) => ({
        id: 'ARC-' + Date.now().toString(36).toUpperCase() + '-' + Math.random().toString(36).slice(2, 6).toUpperCase(),
        filename: f.name, size: f.size, type: f.type, hash: f.hash,
        document_type: f.document_type || null, document_type_reason: f.document_type_reason || null,
        fields, archived_at: now, source: 'review-suggestion',
      }));
      await persistArchive([...newItems, ...archive]);
    }
    dequeue();
  }

  // ---- Record detail — edit + delete + attach ----

  function requestUpdate(id, newFields) {
    const record = records.find((r) => r.id === id);
    if (!record) return;
    const changes = computeDiff(record, newFields);
    if (changes.length === 0) return;
    const hasCrucial = changes.some(isCrucialChange);
    setEditConfirm({
      changes, hasCrucial,
      onConfirm: () => doUpdate(id, newFields, changes),
    });
  }

  async function doUpdate(id, newFields, changes) {
    const now = new Date().toISOString();
    const next = records.map((r) => {
      if (r.id !== id) return r;
      const merged = { ...r };
      for (const c of changes) merged[c.field] = c.to;
      if (newFields.complaint_date) {
        // Same validated derivation as the attach path above.
        const ym = yearMonthFromDate(newFields.complaint_date);
        merged.year = ym ? ym.year : r.year;
        merged.month = ym ? ym.month : r.month;
      }
      // Auto-timestamp lien marking the first time status flips to "Lien Marked"
      const statusChanged = changes.find((c) => c.field === 'status');
      if (statusChanged && statusChanged.to === 'Lien Marked' && !merged.lien_marked_at) {
        merged.lien_marked_at = now.slice(0, 10);
      }
      // Auto-release when NOC received or case closed.
      //
      // Skipped if the user set lien_status by hand in this same save. These
      // two lines run after the `changes` loop above, so before the lien fields
      // were diffable they could only ever act on an untouched value — now they
      // could overwrite a deliberate "Active" the user just typed, which is the
      // same silent-loss problem in a narrower form.
      const lienStatusEdited = changes.some((c) => c.field === 'lien_status');
      if (statusChanged && !lienStatusEdited && ['NOC Received', 'Closed'].includes(statusChanged.to)) {
        merged.lien_status = 'Released';
      }
      // Re-check against registered company accounts if the account number or company name changed
      if (changes.find((c) => c.field === 'account_no' || c.field === 'merchant_name')) {
        const companyMatch = matchCompanyAccount(merged, companyAccounts);
        merged.company_account_match = companyMatch ? { id: companyMatch.id, label: companyMatch.label } : null;
      }
      // Same for the merchant registry if merchant_id changed
      if (changes.find((c) => c.field === 'merchant_id')) {
        const merchantMatch = matchMerchant(merged.merchant_id, merchants);
        merged.merchant_match = merchantMatch ? { id: merchantMatch.id, merchant_name: merchantMatch.merchant_name, lien_status: merchantMatch.lien_status } : null;
      }
      merged.updated_at = now;
      merged.history = [
        ...r.history,
        { type: 'field_edit', at: now, changes },
      ];
      return merged;
    });
    await persist(next);
    setSelected(next.find((r) => r.id === id) || null);
    setEditConfirm(null);
  }

  // Human Checker override — approve or reject a case regardless of what
  // Agent 2 originally recommended. This is the human backstop in the
  // Maker/Checker workflow.
  function setApprovalStatus(id, newStatus, humanNote) {
    const apply = async () => {
      const now = new Date().toISOString();
      const next = records.map((r) => {
        if (r.id !== id) return r;
        return {
          ...r,
          approval_status: newStatus,
          checker_name: r.checker_name || 'Human reviewer',
          updated_at: now,
          history: [
            ...r.history,
            { type: 'approval_override', at: now, to: newStatus, note: humanNote || null },
          ],
        };
      });
      await persist(next);
      setSelected(next.find((r) => r.id === id) || null);
    };

    if (newStatus === 'Rejected') {
      askConfirm({
        title: 'Reject this case?',
        message: 'This marks the case as rejected by a human reviewer. The record stays in master data but flagged — it is not deleted.',
        confirmLabel: 'Reject case',
        danger: true,
        onConfirm: apply,
      });
    } else {
      apply();
    }
  }

  // ---- Agent 2 re-verification of an already-saved case ----
  // Distinct from the automatic Checker pass at initial review: this can be
  // triggered any time from an open case, re-runs Agent 2 against the
  // CURRENT saved fields (including anything a human edited since), and
  // writes any confident corrections straight back into master data — not
  // just a suggestion the human has to click to accept.
  const [reverifyingId, setReverifyingId] = useState(null);

  async function reverifyCase(id) {
    const record = records.find((r) => r.id === id);
    if (!record) return;
    setReverifyingId(id);
    try {
      // OLD: const result = await callAgent2Checker(record);
      // NEW — tag with the record's primary file name (or complaint_no as a
      // fallback) for the same log-matching reason as above.
      const result = await callAgent2Checker(record, record.files?.[0]?.name || record.complaint_no);
      const now = new Date().toISOString();

      let approval_status = record.approval_status;
      if (result.recommendation === 'AUTOMATIC_APPROVAL_RECOMMENDED') approval_status = 'Approved';
      else if (result.recommendation === 'REJECT_INVALID_FILE') approval_status = 'Rejected';
      else approval_status = 'Pending Checker review';

      const next = records.map((r) => {
        if (r.id !== id) return r;
        const merged = { ...r };
        const fieldChanges = [];
        for (const fix of (result.autoFixed || [])) {
          if (String(merged[fix.field]) !== String(fix.to)) {
            fieldChanges.push({ field: fix.field, from: merged[fix.field], to: fix.to });
            merged[fix.field] = fix.to;
          }
        }
        merged.approval_status = approval_status;
        merged.checker_name = CHECKER_NAME;
        merged.checker_score = result.score;
        merged.checker_verdict = result.verdict;
        merged.checker_issues = result.flaggedIssues;
        merged.checker_auto_fixed = result.autoFixed;
        merged.checker_summary = result.summary;
        merged.updated_at = now;
        merged.history = [
          ...r.history,
          {
            type: 'checker_reverify', at: now,
            verdict: result.verdict, score: result.score, summary: result.summary,
            changes: fieldChanges,
          },
        ];
        return merged;
      });
      await persist(next);
      setSelected(next.find((r) => r.id === id) || null);
    } catch (e) {
      setUploadError(`Re-verification failed: ${e.message}`);
    } finally {
      setReverifyingId(null);
    }
  }

  // ---- Archive / unarchive a full saved case ----
  // Distinct from the orphan-file archive: this moves an entire case (with
  // all its files, fields, and history intact) out of the active views —
  // Master Data, Lien Tracker, Duplicate Records, linked-case checks — while
  // keeping it fully recoverable from the Archive section.

  function archiveCase(id) {
    const record = records.find((r) => r.id === id);
    if (!record) return;
    askConfirm({
      title: 'Archive this case?',
      message: 'It moves out of Master Data and the other active views, but nothing is deleted — you can view, unarchive, or permanently delete it from the Archive section at any time.',
      confirmLabel: 'Archive case',
      danger: false,
      onConfirm: async () => {
        const now = new Date().toISOString();
        const next = records.map((r) => r.id === id
          ? { ...r, archived: true, updated_at: now, history: [...r.history, { type: 'case_archived', at: now }] }
          : r
        );
        await persist(next);
        setSelected(null);
      },
    });
  }

  async function unarchiveCase(id) {
    const now = new Date().toISOString();
    const next = records.map((r) => r.id === id
      ? { ...r, archived: false, updated_at: now, history: [...r.history, { type: 'case_unarchived', at: now }] }
      : r
    );
    await persist(next);
    setSelected(next.find((r) => r.id === id) || null);
  }

  async function attachFileManually(id, file) {
    // AI check — extract and see if it looks like this case
    setUploadError(null);
    setBusy('Reading the file with Claude…');
    let extractedRaw, hash;
    try {
      [extractedRaw, hash] = await Promise.all([extractFile(file, authorityTypes, companyNames, companyAccountSuffixes), computeFileHash(file)]);
      storeBlob(hash, file);
    } catch (e) {
      setBusy(null);
      setUploadError(`Could not read the file: ${e.message}`);
      return;
    }
    setBusy(null);

    // document_type/reason describe this file specifically — keep them off
    // the case-level fields object and on the file's own metadata instead.
    const { document_type, document_type_reason, ...extracted } = extractedRaw;

    const record = records.find((r) => r.id === id);
    const cmp = compareRecords(extracted, record, duplicateSensitivity);
    const fileMeta = { name: file.name, size: file.size, type: file.type, hash, document_type: document_type || null, document_type_reason: document_type_reason || null };

    const proceed = () => {
      // Case-identity check FIRST — same reasoning as the automatic attach path.
      const mismatch = detectCaseIdentityMismatch(record, extracted);
      if (mismatch) {
        setCaseMismatchReview({ existingRecord: record, newFields: extracted, files: [fileMeta], checker: null, source: 'manual', mismatch });
        return;
      }
      const conflicts = computeAttachConflicts(record, extracted);
      const dupFiles = findDuplicateContentFiles(record, [fileMeta]);
      if (conflicts.length > 0 || dupFiles.length > 0) {
        setAttachReview({
          existingRecord: record,
          newFields: extracted,
          files: [fileMeta],
          conflicts,
          dupFiles,
          source: 'manual',
          aiVerdict: cmp.strength,
        });
      } else {
        performAttach(id, extracted, [fileMeta], new Map(), new Map(), 'manual');
      }
    };

    if (cmp.strength === 'strong') {
      proceed();
      return;
    }
    const warn = cmp.strength === 'weak'
      ? `This file has some overlap with case ${record.complaint_no || id} (${cmp.reasons.join(', ')}) but no strong match.`
      : `This file does not appear to belong to case ${record.complaint_no || id} — no matching complaint no, UTR, or account was found.`;
    askConfirm({
      title: 'AI is not sure about this file',
      message: `${warn} Continue to review and attach?`,
      confirmLabel: 'Continue',
      danger: false,
      onConfirm: proceed,
    });
  }

  async function deleteRecord(id) {
    await persist(records.filter((r) => r.id !== id));
    setSelected(null);
  }

  function clearAll() {
    askConfirm({
      title: 'Reset all records?',
      message: `This will permanently delete all ${records.length} record${records.length === 1 ? '' : 's'} and their history. This cannot be undone.`,
      confirmLabel: 'Yes, delete everything',
      danger: true,
      onConfirm: async () => {
        await persist([]);
        setSelected(null);
      },
    });
  }

  function requestDeleteRecord(record) {
    askConfirm({
      title: `Delete case ${record.complaint_no || record.id}?`,
      message: 'This will remove the record and all its history. This cannot be undone.',
      confirmLabel: 'Delete case',
      danger: true,
      onConfirm: () => deleteRecord(record.id),
    });
  }

  // ---- Render ----

  // Active views (Master Data, Dashboard, Lien Tracker, Duplicate Records,
  // Checker Queue) exclude archived cases — they're deliberately set aside
  // but remain fully intact and recoverable from the Archive section.
  const activeRecords = useMemo(() => records.filter((r) => !r.archived), [records]);
  const archivedCases = useMemo(() => records.filter((r) => r.archived), [records]);

  const currentPending = pendingQueue[0];
  const isOverlaying = !!(selected || currentPending);

  return (
    <div style={{ background: P.paper, color: P.ink, minHeight: '100vh', fontFamily: 'Inter, system-ui, sans-serif', display: 'flex' }}>
      <style>{`
        .ct-row { cursor: pointer; transition: background 100ms; }
        .ct-row:hover { background: ${P.officer50}; }
        .ct-row.ct-row-selected { background: ${P.officer100}; }
        .ct-overlay { position: fixed; inset: 0; background: rgba(20, 18, 16, 0.5); display: flex; align-items: center; justify-content: center; padding: 16px; z-index: 50; }
        .ct-modal { background: #fff; border-radius: 4px; max-width: 620px; width: 100%; max-height: 90vh; overflow: auto; box-shadow: 0 20px 40px rgba(0,0,0,0.15); }
      `}</style>

      <Sidebar
        view={view}
        onView={setView}
        recordCount={activeRecords.length}
        archiveCount={archive.length + archivedCases.length}
        pendingCount={pendingQueue.length}
        lienUrgentCount={activeRecords.filter((r) => {
          const info = computeLienInfo(r);
          return info && !info.released && (info.isExpired || (info.daysRemaining != null && info.daysRemaining <= 14));
        }).length}
        checkerPendingCount={activeRecords.filter((r) => r.approval_status === 'Pending Checker review').length}
        companyAccountCount={companyAccounts.length}
        merchantCount={merchants.length}
        onNewImport={() => { setSelected(null); setView('master'); }}
        onReset={records.length > 0 || archive.length > 0 ? clearAll : null}
        canReset={records.length > 0 || archive.length > 0}
      />

      <div style={{ flex: 1, overflow: 'auto', height: '100vh' }}>
        <main style={{ maxWidth: 1200, margin: '0 auto', padding: '24px 32px 60px' }}>
          <SectionHeader
            view={view}
            selectedTitle={selected?.complaint_no || selected?.id}
            reviewingTitle={currentPending ? 'Reviewing extraction' : null}
            onUploadClick={() => { setSelected(null); setView('master'); }}
            onExportExcel={() => exportToExcel(records, archive)}
            onExportZip={async () => {
              setBusy('Building ZIP…');
              const result = await exportAsZip(records, archive);
              setBusy(null);
              if (!result.ok) {
                setExportNotice("No document files are available to export in this session — files uploaded before the last page refresh don't keep their bytes in memory.");
              } else if (result.skipped > 0) {
                setExportNotice(`Exported ${result.included} document${result.included === 1 ? '' : 's'}. ${result.skipped} file${result.skipped === 1 ? '' : 's'} couldn't be included — they were uploaded in an earlier session and their bytes aren't held in memory anymore.`);
              } else {
                setExportNotice(`Exported ${result.included} document${result.included === 1 ? '' : 's'}, organized by year, month, and complaint.`);
              }
            }}
            canExport={records.length > 0 || archive.length > 0}
          />

          {storageError && (
            <div style={{ background: '#FEF2F2', border: `0.5px solid ${P.danger}33`, color: P.danger, fontSize: 12, padding: '8px 12px', borderRadius: 2, marginBottom: 16 }}>
              <AlertTriangle size={12} style={{ display: 'inline', marginRight: 6, verticalAlign: -2 }} />{storageError}
            </div>
          )}

          {uploadError && (
            <div style={{
              background: '#FEF2F2', border: `0.5px solid ${P.danger}33`, color: P.danger, fontSize: 12,
              padding: '10px 14px', borderRadius: 6, marginBottom: 16,
              display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 10,
            }}>
              <span><AlertTriangle size={12} style={{ display: 'inline', marginRight: 6, verticalAlign: -2 }} />{uploadError}</span>
              <button onClick={() => setUploadError(null)} style={{ color: P.danger, flexShrink: 0 }}><X size={14} /></button>
            </div>
          )}

          {exportNotice && (
            <div style={{
              background: '#EFF6FF', border: '0.5px solid #BFDBFE', color: '#1E40AF', fontSize: 12,
              padding: '10px 14px', borderRadius: 6, marginBottom: 16,
              display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 10,
            }}>
              <span><Info size={12} style={{ display: 'inline', marginRight: 6, verticalAlign: -2 }} />{exportNotice}</span>
              <button onClick={() => setExportNotice(null)} style={{ color: '#1E40AF', flexShrink: 0 }}><X size={14} /></button>
            </div>
          )}

          {autoSaveNotice && (
            <div style={{
              background: '#D1FAE5', border: '0.5px solid #A7F3D0', color: '#065F46', fontSize: 12,
              padding: '10px 14px', borderRadius: 6, marginBottom: 16,
              display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 10,
            }}>
              <span><CheckCircle2 size={12} style={{ display: 'inline', marginRight: 6, verticalAlign: -2 }} />{autoSaveNotice}</span>
              <button onClick={() => setAutoSaveNotice(null)} style={{ color: '#065F46', flexShrink: 0 }}><X size={14} /></button>
            </div>
          )}

          {/* Overlays take priority: pending review or record detail */}
          {selected ? (
            <RecordDetail
              record={selected}
              allRecords={records}
              sensitivity={duplicateSensitivity}
              onClose={() => setSelected(null)}
              onRequestUpdate={requestUpdate}
              onAttachFile={attachFileManually}
              onDelete={requestDeleteRecord}
              onOpenRecord={openRecord}
              onSetApproval={setApprovalStatus}
              onOpenMergePicker={(rec) => setMergePicker(rec)}
              onArchiveCase={archiveCase}
              onUnarchiveCase={unarchiveCase}
              authorityTypes={authorityTypes}
              onReverify={reverifyCase}
              reverifying={reverifyingId === selected?.id}
              companyAccounts={companyAccounts}
              merchants={merchants}
            />
          ) : currentPending ? (
            <ExtractReview
              key={currentPending._queueId || currentPending.fields.complaint_no || 'review'}
              initial={currentPending.fields}
              // NEW — the Agent 2 audit already run during auto-save evaluation.
              // Passing it here stops ExtractReview making a second identical
              // (and separately billed) Agent 2 call for the same fields.
              initialChecker={currentPending.checker || null}
              files={currentPending.files}
              queueLength={pendingQueue.length}
              existingRecords={records}
              onCancel={discardCurrent}
              onSave={(fields, files, checker) => requestSave(fields, files, checker)}
              onAttachToExisting={(existingId, fields, files, checker) => doAttachAsUpdate(existingId, fields, files, checker)}
              onArchiveInstead={(fields, files) => archiveFromReview(fields, files)}
              authorityTypes={authorityTypes}
            />
          ) : (
            <>
              {view === 'dashboard' && (
                <Dashboard
                  records={activeRecords}
                  archive={archive}
                  recentlyOpenedIds={recentlyOpened}
                  pendingCount={pendingQueue.length}
                  onOpenRecord={openRecord}
                  onGoto={setView}
                />
              )}
              {view === 'master' && (
                <div className="space-y-5">
                  <UploadZone busy={busy} onFiles={handleFiles} onText={handleText} />
                  <MasterTable
                    records={activeRecords}
                    loading={loading}
                    selectedId={null}
                    onSelect={openRecord}
                  />
                </div>
              )}
              {view === 'checker' && (
                <CheckerQueueView records={activeRecords} onOpenRecord={openRecord} />
              )}
              {view === 'lien' && (
                <LienTrackerView records={activeRecords} onOpenRecord={openRecord} />
              )}
              {view === 'duplicates' && (
                <DuplicateRecordsView records={activeRecords} sensitivity={duplicateSensitivity} onOpenRecord={openRecord} />
              )}
              {view === 'documents' && (
                <DocumentsBrowser initialPath={documentsDeepLink} />
              )}
              {view === 'archive' && (
                <ArchiveSection
                  archive={archive}
                  archivedCases={archivedCases}
                  onDelete={(id) => deleteArchiveItem(id)}
                  onClearAll={clearArchive}
                  onOpenRecord={openRecord}
                  onUnarchiveCase={unarchiveCase}
                  onDeleteCase={requestDeleteRecord}
                  onOpenDetail={(item) => setArchiveItemDetail(item)}
                />
              )}
              {view === 'company-accounts' && (
                <CompanyAccountsView
                  accounts={companyAccounts}
                  onAdd={addCompanyAccount}
                  onAddBatch={addCompanyAccountsBatch}
                  onUpdate={updateCompanyAccount}
                  onDelete={deleteCompanyAccount}
                />
              )}
              {view === 'registries' && (
                <RegistriesView
                  authorityTypes={authorityTypes}
                  onAddAuthorityType={addAuthorityType}
                  onDeleteAuthorityType={deleteAuthorityType}
                  merchants={merchants}
                  onAddMerchant={addMerchant}
                  onUpdateMerchant={updateMerchant}
                  onDeleteMerchant={deleteMerchant}
                />
              )}
              {view === 'settings' && (
                <SettingsView
                  records={records}
                  archive={archive}
                  sensitivity={duplicateSensitivity}
                  onSensitivityChange={updateSensitivity}
                  onExport={() => exportToExcel(records, archive)}
                  onResetAll={clearAll}
                  canReset={records.length > 0 || archive.length > 0}
                  companyAccountCount={companyAccounts.length}
                  onGotoCompanyAccounts={() => setView('company-accounts')}
                />
              )}
            </>
          )}
        </main>
      </div>

      {batchReview && (
        <BatchReviewModal
          data={batchReview}
          onCommit={commitBatch}
          onCancel={cancelBatch}
        />
      )}

      {duplicateCheck && (
        <DuplicateModal
          data={duplicateCheck}
          onAttach={(existingId) => doAttachAsUpdate(existingId, duplicateCheck.pending.fields, duplicateCheck.pending.files, duplicateCheck.pending.checker)}
          onSaveAsNew={() => doSaveNew(duplicateCheck.pending.fields, duplicateCheck.pending.files, duplicateCheck.pending.checker)}
          onCancel={() => setDuplicateCheck(null)}
        />
      )}

      {editConfirm && (
        <EditConfirmModal
          data={editConfirm}
          onCancel={() => setEditConfirm(null)}
        />
      )}

      {attachReview && (
        <AttachReviewModal
          data={attachReview}
          onCommit={async (resolutions, fileDecisions) => {
            await performAttach(attachReview.existingRecord.id, attachReview.newFields, attachReview.files, resolutions, fileDecisions, attachReview.source, attachReview.checker);
            if (attachReview.archiveItemId) await persistArchive(archive.filter((a) => a.id !== attachReview.archiveItemId));
          }}
          onCancel={() => setAttachReview(null)}
        />
      )}

      {caseMismatchReview && (
        <CaseIdentityMismatchModal
          data={caseMismatchReview}
          onSaveAsNew={resolveMismatchSaveAsNew}
          onAttachAnyway={resolveMismatchAttachAnyway}
          onCancel={resolveMismatchCancel}
        />
      )}

      {mergePicker && (
        <AttachToExistingPicker
          records={records}
          title={`Merge "${mergePicker.complaint_no || mergePicker.id}" into…`}
          excludeId={mergePicker.id}
          onPick={(targetId) => requestCaseMerge(mergePicker.id, targetId)}
          onCancel={() => setMergePicker(null)}
        />
      )}

      {caseMergeReview && (
        <CaseMergeModal
          data={caseMergeReview}
          onConfirm={(resolutions, fileDecisions) =>
            performCaseMerge(caseMergeReview.source.id, caseMergeReview.target.id, resolutions, fileDecisions)
          }
          onCancel={() => setCaseMergeReview(null)}
        />
      )}

      {archiveItemDetail && (
        <ArchiveItemModal
          item={archiveItemDetail}
          onClose={() => setArchiveItemDetail(null)}
          onDelete={() => { deleteArchiveItem(archiveItemDetail.id); setArchiveItemDetail(null); }}
          onPromote={() => promoteArchiveToRecord(archiveItemDetail)}
          onAttachToExisting={() => { setArchiveMergePicker(archiveItemDetail); setArchiveItemDetail(null); }}
          onUpdateNotes={(notes) => updateArchiveItemNotes(archiveItemDetail.id, notes)}
        />
      )}

      {archiveMergePicker && (
        <AttachToExistingPicker
          records={records}
          title={`Attach "${archiveMergePicker.filename}" to…`}
          onPick={(targetId) => attachArchiveItemToTarget(archiveMergePicker, targetId)}
          onCancel={() => setArchiveMergePicker(null)}
        />
      )}

      {confirmDialog && (
        <ConfirmDialog
          data={confirmDialog}
          onCancel={() => setConfirmDialog(null)}
        />
      )}

      {versionConflicts && (
        <VersionConflictModal
          conflicts={versionConflicts}
          onResolve={resolveVersionConflicts}
          onKeepTheirs={() => {
            // Discard this browser's edits for the conflicted cases and show
            // what the server actually holds.
            const byId = new Map(versionConflicts.filter((c) => c.theirs).map((c) => [c.id, c.theirs]));
            setRecords((rs) => rs.map((r) => byId.get(r.id) || r));
            setVersionConflicts(null);
          }}
        />
      )}

      {viewingFile && (
        <FileViewerModal file={viewingFile} onClose={closeFileViewer} />
      )}
    </div>
  );
}

// ============================================================================
// Sidebar
// ============================================================================

const NAV_ITEMS = [
  { id: 'dashboard', label: 'Dashboard', icon: LayoutDashboard },
  { id: 'master',    label: 'Master data', icon: Database },
  { id: 'checker',   label: 'Checker queue', icon: UserCheck },
  { id: 'lien',      label: 'Lien tracker', icon: ShieldCheck },
  { id: 'duplicates',label: 'Duplicate records', icon: Copy },
  { id: 'company-accounts', label: 'Company accounts', icon: Landmark },
  { id: 'registries', label: 'Registries', icon: BookOpen },
  // NEW — browse the real Year/Month/ComplaintNo folder tree on the server,
  // for finding a document by where it's filed rather than by case record.
  { id: 'documents', label: 'Documents', icon: Folder },
  { id: 'archive',   label: 'Archive', icon: ArchiveIcon },
  { id: 'settings',  label: 'Settings', icon: SlidersHorizontal },
];

function Sidebar({ view, onView, recordCount, archiveCount, pendingCount, lienUrgentCount, checkerPendingCount, companyAccountCount, merchantCount, onNewImport, onReset, canReset }) {
  return (
    <aside style={{
      width: 248, flexShrink: 0,
      background: P.officer900,
      display: 'flex', flexDirection: 'column',
      height: '100vh', position: 'sticky', top: 0,
    }}>
      {/* Brand block */}
      <div style={{ padding: '28px 22px 20px' }}>
        <div style={{ fontSize: 22, fontWeight: 700, color: '#fff', letterSpacing: '-0.02em', lineHeight: 1.15 }}>
          Cyber<br />Tracker
        </div>
        <div style={{ fontSize: 10, letterSpacing: '0.16em', textTransform: 'uppercase', color: 'rgba(255,255,255,0.4)', marginTop: 8, fontWeight: 500 }}>
          Investigation Unit
        </div>
      </div>

      {/* Nav */}
      <nav style={{ padding: '4px 14px', display: 'flex', flexDirection: 'column', gap: 2 }}>
        {NAV_ITEMS.map((item) => {
          const Icon = item.icon;
          const active = view === item.id;
          const count = item.id === 'master' ? recordCount : item.id === 'archive' ? archiveCount : item.id === 'lien' ? (lienUrgentCount || null) : item.id === 'checker' ? (checkerPendingCount || null) : item.id === 'company-accounts' ? (companyAccountCount || null) : item.id === 'registries' ? (merchantCount || null) : null;
          return (
            <div
              key={item.id}
              onClick={() => onView(item.id)}
              role="button" tabIndex={0}
              style={{
                display: 'flex', alignItems: 'center', gap: 11,
                padding: '10px 12px', borderRadius: 8, cursor: 'pointer',
                background: active ? 'rgba(255,255,255,0.09)' : 'transparent',
                color: active ? '#fff' : 'rgba(255,255,255,0.55)',
                fontSize: 13.5, fontWeight: active ? 500 : 400,
                transition: 'background 120ms, color 120ms',
              }}
              onMouseEnter={(e) => { if (!active) e.currentTarget.style.background = 'rgba(255,255,255,0.05)'; }}
              onMouseLeave={(e) => { if (!active) e.currentTarget.style.background = 'transparent'; }}
            >
              <Icon size={16} strokeWidth={active ? 2.1 : 1.7} />
              <span>{item.label}</span>
              {count != null && count > 0 && (
                <span style={{
                  marginLeft: 'auto', fontSize: 10, fontFamily: MONO, fontWeight: 600,
                  padding: '1px 7px', borderRadius: 8,
                  background: active ? '#fff' : 'rgba(255,255,255,0.12)',
                  color: active ? P.officer900 : 'rgba(255,255,255,0.8)',
                }}>{count}</span>
              )}
            </div>
          );
        })}
      </nav>

      {/* Pending review nudge */}
      {pendingCount > 0 && (
        <div style={{ margin: '10px 14px 8px', padding: '12px 14px', background: 'rgba(245,158,11,0.12)', border: '0.5px solid rgba(245,158,11,0.3)', borderRadius: 10 }}>
          <div style={{ fontSize: 10, letterSpacing: '0.14em', textTransform: 'uppercase', color: '#FBBF24', fontWeight: 600 }}>
            <Clock size={10} style={{ display: 'inline', verticalAlign: -1, marginRight: 4 }} />
            Awaiting review
          </div>
          <div style={{ fontSize: 12, color: 'rgba(255,255,255,0.75)', marginTop: 5 }}>
            {pendingCount} case{pendingCount === 1 ? '' : 's'} queued
          </div>
          <button
            onClick={() => onView('master')}
            style={{ marginTop: 6, fontSize: 11, color: '#FBBF24', fontWeight: 600 }}
            className="hover:underline"
          >Continue →</button>
        </div>
      )}

      <div style={{ flex: 1 }} />

      {/* Bottom actions */}
      <div style={{ padding: 14, borderTop: '0.5px solid rgba(255,255,255,0.08)', display: 'flex', flexDirection: 'column', gap: 10 }}>
        <button
          onClick={onNewImport}
          style={{
            padding: '11px 14px', fontSize: 13, fontWeight: 600,
            background: '#fff', color: P.officer900, borderRadius: 8,
            display: 'flex', alignItems: 'center', gap: 8, justifyContent: 'center',
          }}
        >
          <Plus size={14} /> New import
        </button>
        <div
          onClick={() => onView('settings')}
          role="button" tabIndex={0}
          style={{
            display: 'flex', alignItems: 'center', gap: 11, padding: '9px 12px', borderRadius: 8, cursor: 'pointer',
            color: view === 'settings' ? '#fff' : 'rgba(255,255,255,0.55)',
            background: view === 'settings' ? 'rgba(255,255,255,0.09)' : 'transparent',
            fontSize: 13.5,
          }}
        >
          <SlidersHorizontal size={16} strokeWidth={1.7} />
          <span>Settings</span>
        </div>
        <div style={{
          padding: '6px 4px 0', fontSize: 10, color: 'rgba(255,255,255,0.35)',
          display: 'flex', alignItems: 'center', gap: 6, letterSpacing: '0.14em', textTransform: 'uppercase',
        }}>
          <CircleDot size={9} style={{ color: '#34D399' }} /> Claude · connected
        </div>
        {canReset && (
          <button onClick={onReset} style={{ fontSize: 10, color: 'rgba(255,255,255,0.35)', textAlign: 'left', paddingLeft: 4 }} className="hover:underline">Reset all data</button>
        )}
      </div>
    </aside>
  );
}

// ============================================================================
// SectionHeader
// ============================================================================

const VIEW_TITLES = {
  dashboard: 'Dashboard',
  master: 'Master data',
  checker: 'Checker queue',
  lien: 'Lien tracker',
  duplicates: 'Duplicate records',
  'company-accounts': 'Company accounts',
  registries: 'Registries',
  documents: 'Documents',
  archive: 'Archive',
  settings: 'Settings',
};

const VIEW_SUBTITLES = {
  dashboard: 'Overview of your cases, pending work, and recent activity',
  master: 'All cases, organized by year and month · click to open',
  checker: 'Cases awaiting or already through the Maker/Checker approval workflow',
  lien: 'Active bank freezes and their notice-validity countdown',
  duplicates: 'Flagged overlaps across your master data — nothing is merged automatically',
  'company-accounts': 'Your organization\'s own bank accounts — stored as last 6 digits only, used to flag cases that touch your own money',
  registries: 'Authority types and merchant records your team manages and classifies cases against',
  archive: 'Parked files waiting for identification or later action',
  settings: 'Data controls, extraction status, and detection preferences',
};

function SectionHeader({ view, selectedTitle, reviewingTitle, onUploadClick, onExportExcel, onExportZip, canExport }) {
  let title = VIEW_TITLES[view];
  let subtitle = VIEW_SUBTITLES[view];

  if (selectedTitle) { title = selectedTitle; subtitle = 'Case detail'; }
  else if (reviewingTitle) { title = reviewingTitle; subtitle = 'Extracted fields — review before saving'; }

  const isPlainView = !selectedTitle && !reviewingTitle;

  return (
    <div style={{ marginBottom: 24 }}>
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', gap: 24, flexWrap: 'wrap' }}>
        <div style={{ minWidth: 220 }}>
          <h1 style={{ fontSize: 26, fontWeight: 700, letterSpacing: '-0.02em', lineHeight: 1.2, margin: 0, color: P.officer900 }}>{title}</h1>
          {isPlainView && (
            <div style={{ fontSize: 12, color: P.officer400, marginTop: 5 }}>{subtitle}</div>
          )}
        </div>

        <div style={{ display: 'flex', alignItems: 'center', gap: 10, flexWrap: 'wrap' }}>
          {isPlainView && (
            <div style={{
              display: 'flex', alignItems: 'center', gap: 8,
              background: '#fff', border: `0.5px solid ${P.subtle}`,
              padding: '10px 16px', borderRadius: 10, minWidth: 280,
              boxShadow: '0 1px 2px rgba(13,27,46,0.04)',
            }}>
              <Search size={15} style={{ color: P.officer400, flexShrink: 0 }} />
              <input
                placeholder="Search across cases, amounts, or registries…"
                disabled
                style={{
                  flex: 1, background: 'transparent', border: 'none', outline: 'none',
                  color: P.officer700, fontSize: 13, fontFamily: 'inherit',
                }}
              />
            </div>
          )}
          {onUploadClick && (
            <button
              onClick={onUploadClick}
              style={{
                display: 'flex', alignItems: 'center', gap: 7,
                background: P.officer900, color: '#fff',
                padding: '10px 18px', borderRadius: 10,
                fontSize: 13, fontWeight: 600,
                boxShadow: '0 1px 2px rgba(13,27,46,0.15)',
                transition: 'transform 100ms',
              }}
              onMouseDown={(e) => e.currentTarget.style.transform = 'scale(0.97)'}
              onMouseUp={(e) => e.currentTarget.style.transform = 'scale(1)'}
              onMouseLeave={(e) => e.currentTarget.style.transform = 'scale(1)'}
            >
              <Upload size={14} /> Upload
            </button>
          )}
          {onExportExcel && (
            <ExportMenu onExportExcel={onExportExcel} onExportZip={onExportZip} canExport={canExport} />
          )}
        </div>
      </div>
    </div>
  );
}

function ExportMenu({ onExportExcel, onExportZip, canExport }) {
  const [open, setOpen] = useState(false);
  const ref = useRef(null);

  useEffect(() => {
    function handleClickOutside(e) {
      if (ref.current && !ref.current.contains(e.target)) setOpen(false);
    }
    document.addEventListener('mousedown', handleClickOutside);
    return () => document.removeEventListener('mousedown', handleClickOutside);
  }, []);

  return (
    <div style={{ position: 'relative' }} ref={ref}>
      <button
        onClick={() => canExport && setOpen((o) => !o)}
        disabled={!canExport}
        title={canExport ? 'Choose an export format' : 'No records yet — save something first'}
        style={{
          display: 'flex', alignItems: 'center', gap: 7,
          background: '#fff', color: canExport ? P.officer900 : P.officer400,
          border: `0.5px solid ${P.subtle}`,
          padding: '10px 16px', borderRadius: 10,
          fontSize: 13, fontWeight: 600,
          cursor: canExport ? 'pointer' : 'not-allowed',
        }}
      >
        <Download size={14} /> Export <ChevronDown size={13} style={{ opacity: 0.6 }} />
      </button>
      {open && (
        <div style={{
          position: 'absolute', top: 'calc(100% + 6px)', right: 0, zIndex: 30,
          background: '#fff', border: `0.5px solid ${P.subtle}`, borderRadius: 10,
          boxShadow: '0 8px 24px rgba(13,27,46,0.12)', width: 260, overflow: 'hidden',
        }}>
          <button
            onClick={() => { setOpen(false); onExportExcel(); }}
            style={{ width: '100%', textAlign: 'left', padding: '12px 16px', display: 'flex', gap: 10, alignItems: 'flex-start' }}
            className="hover:bg-gray-50"
          >
            <FileText size={16} style={{ color: P.officer600, marginTop: 1, flexShrink: 0 }} />
            <div>
              <div style={{ fontSize: 13, fontWeight: 600, color: P.officer900 }}>Export as Excel</div>
              <div style={{ fontSize: 11, color: P.officer400, marginTop: 2 }}>Master data, archive, audit trail, and lien tracker as sheets</div>
            </div>
          </button>
          <div style={{ borderTop: `0.5px solid ${P.subtle}` }} />
          <button
            onClick={() => { setOpen(false); onExportZip(); }}
            style={{ width: '100%', textAlign: 'left', padding: '12px 16px', display: 'flex', gap: 10, alignItems: 'flex-start' }}
            className="hover:bg-gray-50"
          >
            <ArchiveIcon size={16} style={{ color: P.officer600, marginTop: 1, flexShrink: 0 }} />
            <div>
              <div style={{ fontSize: 13, fontWeight: 600, color: P.officer900 }}>Export as ZIP</div>
              <div style={{ fontSize: 11, color: P.officer400, marginTop: 2 }}>Actual documents, organized Year → Month → Complaint folders</div>
            </div>
          </button>
        </div>
      )}
    </div>
  );
}

// ============================================================================
// Dashboard
// ============================================================================

function Dashboard({ records, archive, recentlyOpenedIds, pendingCount, onOpenRecord, onGoto }) {
  const stats = useMemo(() => {
    const total = records.length;
    const pending = records.filter((r) => r.status === 'Pending').length;
    const active = records.filter((r) => ['Investigation', 'Bank Follow-up', 'Lien Marked'].includes(r.status)).length;
    const resolved = records.filter((r) => ['NOC Received', 'Closed'].includes(r.status)).length;
    const totalAmount = records.reduce((s, r) => s + (Number(r.amount) || 0), 0);
    const thisMonth = (() => {
      const now = new Date();
      return records.filter((r) => r.year === now.getFullYear() && r.month === (now.getMonth() + 1)).length;
    })();
    return { total, pending, active, resolved, totalAmount, thisMonth };
  }, [records]);

  const lienAlerts = useMemo(() => {
    const withLiens = records.map((r) => ({ record: r, info: computeLienInfo(r) })).filter((x) => x.info && !x.info.released);
    const expired = withLiens.filter((x) => x.info.isExpired);
    const expiringSoon = withLiens.filter((x) => !x.info.isExpired && x.info.daysRemaining != null && x.info.daysRemaining <= 14);
    return { expired: expired.length, expiringSoon: expiringSoon.length, total: withLiens.length };
  }, [records]);

  const pendingCheckerCount = useMemo(
    () => records.filter((r) => r.approval_status === 'Pending Checker review').length,
    [records]
  );

  const recentAdditions = useMemo(() => {
    return [...records]
      .sort((a, b) => (b.created_at || '').localeCompare(a.created_at || ''))
      .slice(0, 5);
  }, [records]);

  const recentlyOpened = useMemo(() => {
    return recentlyOpenedIds
      .map((id) => records.find((r) => r.id === id))
      .filter(Boolean)
      .slice(0, 5);
  }, [recentlyOpenedIds, records]);

  const pendingItems = useMemo(() => {
    return records.filter((r) => r.status === 'Pending').slice(0, 5);
  }, [records]);

  const recentArchive = useMemo(() => archive.slice(0, 3), [archive]);

  // Cases by category — for the donut chart
  const categoryData = useMemo(() => {
    const counts = {};
    for (const r of records) {
      const cat = r.category || 'Other';
      counts[cat] = (counts[cat] || 0) + 1;
    }
    return Object.entries(counts)
      .map(([name, value]) => ({ name, value }))
      .sort((a, b) => b.value - a.value)
      .slice(0, 6); // top 6, keeps the legend readable
  }, [records]);

  // Cases by authority TYPE — LEA, MHA, Cyber Cell, Bank Notice, etc.
  const authorityData = useMemo(() => {
    const counts = {};
    for (const r of records) {
      const at = r.authority_type || 'Not classified';
      counts[at] = (counts[at] || 0) + 1;
    }
    return Object.entries(counts)
      .map(([name, value]) => ({ name, value }))
      .sort((a, b) => b.value - a.value)
      .slice(0, 6);
  }, [records]);

  // Case volume for the last 6 months — for the bar chart
  const monthlyTrendData = useMemo(() => {
    const now = new Date();
    const buckets = [];
    for (let i = 5; i >= 0; i--) {
      const d = new Date(now.getFullYear(), now.getMonth() - i, 1);
      buckets.push({ year: d.getFullYear(), month: d.getMonth() + 1, label: MONTHS[d.getMonth()] });
    }
    return buckets.map((b) => ({
      label: b.label,
      count: records.filter((r) => r.year === b.year && r.month === b.month).length,
    }));
  }, [records]);

  const CHART_COLORS = [P.lavender.line, P.peach.line, P.teal.line, P.mint.line, P.rose.line, P.officer400];

  // Real weekly trend data for each KPI card's sparkline — 8 weekly buckets
  // by created_at, each metric filtered to match what its card actually
  // counts, so the line means something instead of being decorative.
  const kpiTrends = useMemo(() => {
    const weeks = 8;
    const now = new Date();
    const buckets = [];
    for (let i = weeks - 1; i >= 0; i--) {
      const end = new Date(now); end.setDate(end.getDate() - i * 7);
      const start = new Date(end); start.setDate(start.getDate() - 7);
      buckets.push({ start, end });
    }
    const inBucket = (r, b) => {
      if (!r.created_at) return false;
      const d = new Date(r.created_at);
      return d >= b.start && d < b.end;
    };
    return {
      total: buckets.map((b) => records.filter((r) => inBucket(r, b)).length),
      pending: buckets.map((b) => records.filter((r) => inBucket(r, b) && r.status === 'Pending').length),
      active: buckets.map((b) => records.filter((r) => inBucket(r, b) && ['Investigation', 'Bank Follow-up', 'Lien Marked'].includes(r.status)).length),
      amount: buckets.map((b) => records.filter((r) => inBucket(r, b)).reduce((s, r) => s + (Number(r.amount) || 0), 0)),
    };
  }, [records]);

  const empty = records.length === 0 && archive.length === 0 && pendingCount === 0;

  if (empty) {
    return (
      <div style={{ background: '#fff', border: `0.5px solid ${P.subtle}`, borderRadius: 8, padding: '48px 32px', textAlign: 'center' }}>
        <div style={{ width: 48, height: 48, background: P.officer50, borderRadius: 8, margin: '0 auto 16px', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
          <Upload size={22} style={{ color: P.officer400 }} />
        </div>
        <div style={{ fontSize: 15, color: P.officer900, fontWeight: 500 }}>No cases yet</div>
        <div style={{ fontSize: 12, color: P.officer400, marginTop: 6, maxWidth: 380, margin: '6px auto 20px' }}>
          Get started by importing a complaint file, WhatsApp screenshot, or bank notice.
        </div>
        <button
          onClick={() => onGoto('master')}
          style={{ padding: '10px 20px', fontSize: 13, background: P.officer900, color: '#fff', borderRadius: 6, display: 'inline-flex', alignItems: 'center', gap: 8 }}
        >
          <Plus size={13} /> Import your first case
        </button>
      </div>
    );
  }

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 16 }}>
      {/* Pending review banner */}
      {pendingCount > 0 && (
        <div style={{
          background: `${P.alert}0F`, border: `0.5px solid ${P.alert}55`,
          borderRadius: 6, padding: '12px 16px', display: 'flex',
          alignItems: 'center', justifyContent: 'space-between',
        }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
            <div style={{ width: 32, height: 32, background: `${P.alert}22`, borderRadius: 6, display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
              <Clock size={15} style={{ color: P.alert }} />
            </div>
            <div>
              <div style={{ fontSize: 13, color: P.officer900, fontWeight: 500 }}>{pendingCount} case{pendingCount === 1 ? '' : 's'} waiting for review</div>
              <div style={{ fontSize: 11, color: P.officer600 }}>Continue where you left off — extraction is done, just needs your confirmation.</div>
            </div>
          </div>
          <button onClick={() => onGoto('master')} style={{ padding: '7px 14px', fontSize: 12, background: P.officer900, color: '#fff', borderRadius: 5, display: 'flex', alignItems: 'center', gap: 6 }}>
            Continue <ArrowRight size={12} />
          </button>
        </div>
      )}

      {/* Lien expiry alert banner */}
      {(lienAlerts.expired > 0 || lienAlerts.expiringSoon > 0) && (
        <div style={{
          background: lienAlerts.expired > 0 ? '#FEF2F2' : '#FEF3C7',
          border: `0.5px solid ${lienAlerts.expired > 0 ? P.danger + '55' : P.warn + '55'}`,
          borderRadius: 6, padding: '12px 16px', display: 'flex',
          alignItems: 'center', justifyContent: 'space-between', flexWrap: 'wrap', gap: 10,
        }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
            <div style={{
              width: 32, height: 32, borderRadius: 6, display: 'flex', alignItems: 'center', justifyContent: 'center',
              background: lienAlerts.expired > 0 ? '#FEE2E2' : '#FDE68A',
            }}>
              <ShieldCheck size={15} style={{ color: lienAlerts.expired > 0 ? P.danger : '#92400E' }} />
            </div>
            <div>
              <div style={{ fontSize: 13, color: P.officer900, fontWeight: 500 }}>
                {lienAlerts.expired > 0 && `${lienAlerts.expired} lien${lienAlerts.expired === 1 ? '' : 's'} expired`}
                {lienAlerts.expired > 0 && lienAlerts.expiringSoon > 0 && ' · '}
                {lienAlerts.expiringSoon > 0 && `${lienAlerts.expiringSoon} closing within 14 days`}
              </div>
              <div style={{ fontSize: 11, color: P.officer600 }}>Bank freeze notices need a follow-up before they lapse.</div>
            </div>
          </div>
          <button onClick={() => onGoto('lien')} style={{
            padding: '7px 14px', fontSize: 12, borderRadius: 5, display: 'flex', alignItems: 'center', gap: 6,
            background: lienAlerts.expired > 0 ? P.danger : P.warn, color: '#fff',
          }}>
            View lien tracker <ArrowRight size={12} />
          </button>
        </div>
      )}

      {/* Pending Checker review banner */}
      {pendingCheckerCount > 0 && (
        <div style={{
          background: '#EFF6FF', border: '0.5px solid #BFDBFE',
          borderRadius: 6, padding: '12px 16px', display: 'flex',
          alignItems: 'center', justifyContent: 'space-between', flexWrap: 'wrap', gap: 10,
        }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
            <div style={{ width: 32, height: 32, background: '#DBEAFE', borderRadius: 6, display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
              <ShieldCheck size={15} style={{ color: '#1E40AF' }} />
            </div>
            <div>
              <div style={{ fontSize: 13, color: P.officer900, fontWeight: 500 }}>
                {pendingCheckerCount} case{pendingCheckerCount === 1 ? '' : 's'} awaiting Checker review
              </div>
              <div style={{ fontSize: 11, color: P.officer600 }}>Agent 2 flagged these for a human to approve or reject.</div>
            </div>
          </div>
          <button onClick={() => onGoto('master')} style={{
            padding: '7px 14px', fontSize: 12, borderRadius: 5, display: 'flex', alignItems: 'center', gap: 6,
            background: '#1E40AF', color: '#fff',
          }}>
            Review cases <ArrowRight size={12} />
          </button>
        </div>
      )}

      {/* KPI grid */}
      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(4, 1fr)', gap: 12 }}>
        <KpiCard icon={FileText} label="Total cases" value={stats.total} tone="lavender" trend={kpiTrends.total} viz="line" />
        <KpiCard icon={Clock} label="Pending action" value={stats.pending} tone="peach" trend={kpiTrends.pending} viz="bars" />
        <KpiCard icon={TrendingUp} label="In progress" value={stats.active} tone="teal" trend={kpiTrends.active} viz="area" />
        <KpiCard icon={IndianRupee} label="Total tracked" value={stats.totalAmount > 0 ? `₹${(stats.totalAmount / 100000).toLocaleString('en-IN', { maximumFractionDigits: 1 })}L` : '—'} tone="mint" trend={kpiTrends.amount} viz="dots" />
      </div>

      {/* Charts row */}
      {records.length > 0 && (
        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr 1.1fr', gap: 12 }}>
          <DashboardCard title="Cases by type" subtitle="Where your fraud categories are concentrated">
            <div style={{ padding: '8px 16px 16px', display: 'flex', alignItems: 'center', gap: 14 }}>
              <div style={{ width: 108, height: 108, flexShrink: 0 }}>
                <ResponsiveContainer width="100%" height="100%">
                  <PieChart>
                    <Pie
                      data={categoryData} dataKey="value" nameKey="name"
                      cx="50%" cy="50%" innerRadius={32} outerRadius={50}
                      paddingAngle={2} stroke="none"
                    >
                      {categoryData.map((_, i) => <Cell key={i} fill={CHART_COLORS[i % CHART_COLORS.length]} />)}
                    </Pie>
                  </PieChart>
                </ResponsiveContainer>
              </div>
              <div style={{ display: 'flex', flexDirection: 'column', gap: 6, minWidth: 0, flex: 1 }}>
                {categoryData.map((c, i) => (
                  <div key={c.name} style={{ display: 'flex', alignItems: 'center', gap: 6, fontSize: 11 }}>
                    <span style={{ width: 7, height: 7, borderRadius: 2, background: CHART_COLORS[i % CHART_COLORS.length], flexShrink: 0 }} />
                    <span style={{ color: P.officer700, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', flex: 1 }}>{c.name}</span>
                    <span style={{ color: P.officer900, fontWeight: 600, fontFamily: MONO }}>{c.value}</span>
                  </div>
                ))}
              </div>
            </div>
          </DashboardCard>

          <DashboardCard title="Cases by authority" subtitle="Which authority the complaint came through">
            <div style={{ padding: '8px 16px 8px', height: 176 }}>
              <ResponsiveContainer width="100%" height="100%">
                <BarChart data={authorityData} layout="vertical" margin={{ top: 4, right: 24, left: 0, bottom: 0 }}>
                  <CartesianGrid horizontal={false} stroke={P.subtle} />
                  <XAxis type="number" allowDecimals={false} tick={{ fontSize: 11, fill: P.officer400 }} axisLine={false} tickLine={false} />
                  <YAxis
                    type="category" dataKey="name" width={100}
                    tick={{ fontSize: 11, fill: P.officer700 }} axisLine={false} tickLine={false}
                  />
                  <Tooltip
                    cursor={{ fill: P.officer50 }}
                    contentStyle={{ fontSize: 12, border: `0.5px solid ${P.subtle}`, borderRadius: 8, boxShadow: '0 4px 12px rgba(13,27,46,0.08)' }}
                  />
                  <Bar dataKey="value" name="Cases" radius={[0, 5, 5, 0]} maxBarSize={18}>
                    {authorityData.map((_, i) => <Cell key={i} fill={CHART_COLORS[i % CHART_COLORS.length]} />)}
                  </Bar>
                </BarChart>
              </ResponsiveContainer>
            </div>
          </DashboardCard>

          <DashboardCard title="Case volume" subtitle="New cases added per month, last 6 months">
            <div style={{ padding: '12px 16px 8px', height: 176 }}>
              <ResponsiveContainer width="100%" height="100%">
                <BarChart data={monthlyTrendData} margin={{ top: 4, right: 8, left: -20, bottom: 0 }}>
                  <CartesianGrid vertical={false} stroke={P.subtle} />
                  <XAxis dataKey="label" tick={{ fontSize: 11, fill: P.officer400 }} axisLine={{ stroke: P.subtle }} tickLine={false} />
                  <YAxis allowDecimals={false} tick={{ fontSize: 11, fill: P.officer400 }} axisLine={false} tickLine={false} width={28} />
                  <Tooltip
                    cursor={{ fill: P.officer50 }}
                    contentStyle={{ fontSize: 12, border: `0.5px solid ${P.subtle}`, borderRadius: 8, boxShadow: '0 4px 12px rgba(13,27,46,0.08)' }}
                  />
                  <Bar dataKey="count" name="Cases" fill={P.lavender.line} radius={[5, 5, 0, 0]} maxBarSize={36} />
                </BarChart>
              </ResponsiveContainer>
            </div>
          </DashboardCard>
        </div>
      )}

      {/* Two-column layout */}
      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12 }}>
        <DashboardCard
          title="Recent additions"
          subtitle="Newest cases added to master data"
          action={records.length > 5 ? { label: 'View all', onClick: () => onGoto('master') } : null}
        >
          {recentAdditions.length === 0 ? (
            <EmptyLine text="Nothing here yet." />
          ) : recentAdditions.map((r) => (
            <RecordLine key={r.id} record={r} onClick={() => onOpenRecord(r)} />
          ))}
        </DashboardCard>

        <DashboardCard
          title="Pending action"
          subtitle="Cases still waiting for a follow-up"
          action={pendingItems.length > 5 ? { label: 'View all', onClick: () => onGoto('master') } : null}
        >
          {pendingItems.length === 0 ? (
            <EmptyLine text="No pending cases. Nice work." />
          ) : pendingItems.map((r) => (
            <RecordLine key={r.id} record={r} onClick={() => onOpenRecord(r)} showStatus />
          ))}
        </DashboardCard>

        <DashboardCard
          title="Recently opened"
          subtitle="Cases you looked at this session"
        >
          {recentlyOpened.length === 0 ? (
            <EmptyLine text="Open a case and it'll show up here." />
          ) : recentlyOpened.map((r) => (
            <RecordLine key={r.id} record={r} onClick={() => onOpenRecord(r)} />
          ))}
        </DashboardCard>

        <DashboardCard
          title="Archive"
          subtitle={`${archive.length} parked file${archive.length === 1 ? '' : 's'} awaiting identification`}
          action={archive.length > 3 ? { label: 'View all', onClick: () => onGoto('archive') } : null}
        >
          {recentArchive.length === 0 ? (
            <EmptyLine text="Nothing archived." />
          ) : recentArchive.map((a) => (
            <ArchiveLine key={a.id} item={a} />
          ))}
        </DashboardCard>
      </div>
    </div>
  );
}

// Normalizes a series of real numbers into 0–18 (y) / 0–140 (x) coordinate
// space, shared by every sparkline style below so they all read the same
// underlying trend consistently.
function normalizeTrend(trend) {
  if (!trend || trend.length === 0) return [];
  const max = Math.max(...trend);
  const min = Math.min(...trend);
  const range = max - min;
  const n = trend.length;
  return trend.map((v, i) => ({
    x: n === 1 ? 0 : (i * 140) / (n - 1),
    y: range === 0 ? 14 : 22 - ((v - min) / range) * 18,
    v,
  }));
}

function KpiCard({ icon: Icon, label, value, tone, trend, viz = 'line' }) {
  const t = P[tone] || P.lavender;
  const pts = normalizeTrend(trend);

  return (
    <div style={{
      background: t.bg, border: `0.5px solid ${t.border}`, borderRadius: 14,
      padding: '18px 20px', position: 'relative', overflow: 'hidden', minHeight: 108,
    }}>
      {/* decorative blob, top right */}
      <div style={{
        position: 'absolute', top: -18, right: -18, width: 64, height: 64, borderRadius: 16,
        background: t.border, opacity: 0.6, transform: 'rotate(18deg)',
      }} />
      <div style={{ position: 'relative' }}>
        <div style={{ fontSize: 10, letterSpacing: '0.14em', textTransform: 'uppercase', color: t.text, fontWeight: 700, marginBottom: 10 }}>{label}</div>
        <div style={{ fontSize: 30, fontWeight: 700, color: P.officer900, letterSpacing: '-0.02em', lineHeight: 1 }}>{value}</div>
      </div>
      <div style={{ width: '100%', height: 22, marginTop: 14 }}>
        <KpiSparkline points={pts} color={t.line} viz={viz} />
      </div>
    </div>
  );
}

/**
 * Four genuinely different visual treatments — not just four palettes on the
 * same line shape. In a fresh/short session most trends end up "flat then a
 * bump at the end" no matter which metric they represent, so distinguishing
 * the cards needs a different chart TYPE per card, not just different data.
 */
function KpiSparkline({ points, color, viz }) {
  if (points.length === 0) {
    return <svg viewBox="0 0 140 26" style={{ width: '100%', height: '100%' }}><line x1="0" y1="14" x2="140" y2="14" stroke={color} strokeWidth="2" opacity="0.3" /></svg>;
  }

  if (viz === 'bars') {
    const barWidth = 140 / points.length * 0.55;
    return (
      <svg viewBox="0 0 140 26" style={{ width: '100%', height: '100%' }} preserveAspectRatio="none">
        {points.map((p, i) => (
          <rect key={i} x={p.x - barWidth / 2} y={p.y} width={barWidth} height={Math.max(1, 24 - p.y)} rx={1.5} fill={color} opacity={0.55 + (i / points.length) * 0.45} />
        ))}
      </svg>
    );
  }

  if (viz === 'area') {
    const linePoints = points.map((p) => `${p.x.toFixed(1)},${p.y.toFixed(1)}`).join(' ');
    const areaPoints = `0,26 ${linePoints} 140,26`;
    const gradId = `kpiArea-${color.replace('#', '')}`;
    return (
      <svg viewBox="0 0 140 26" style={{ width: '100%', height: '100%' }} preserveAspectRatio="none">
        <defs>
          <linearGradient id={gradId} x1="0" y1="0" x2="0" y2="1">
            <stop offset="0%" stopColor={color} stopOpacity="0.45" />
            <stop offset="100%" stopColor={color} stopOpacity="0.02" />
          </linearGradient>
        </defs>
        <polygon points={areaPoints} fill={`url(#${gradId})`} stroke="none" />
        <polyline points={linePoints} fill="none" stroke={color} strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round" />
      </svg>
    );
  }

  if (viz === 'dots') {
    // Stepped line with a filled dot on every point — reads as discrete
    // weekly readings rather than a continuous trend.
    let stepPath = '';
    points.forEach((p, i) => {
      if (i === 0) { stepPath += `M ${p.x},${p.y}`; return; }
      const prev = points[i - 1];
      stepPath += ` L ${p.x},${prev.y} L ${p.x},${p.y}`;
    });
    return (
      <svg viewBox="0 0 140 26" style={{ width: '100%', height: '100%' }} preserveAspectRatio="none">
        <path d={stepPath} fill="none" stroke={color} strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" opacity="0.85" />
        {points.map((p, i) => <circle key={i} cx={p.x} cy={p.y} r={i === points.length - 1 ? 3 : 1.8} fill={color} />)}
      </svg>
    );
  }

  // default: 'line'
  const linePoints = points.map((p) => `${p.x.toFixed(1)},${p.y.toFixed(1)}`).join(' ');
  return (
    <svg viewBox="0 0 140 26" style={{ width: '100%', height: '100%' }} preserveAspectRatio="none">
      <polyline points={linePoints} fill="none" stroke={color} strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round" />
    </svg>
  );
}

function DashboardCard({ title, subtitle, action, children }) {
  return (
    <div style={{ background: '#fff', border: `0.5px solid ${P.subtle}`, borderRadius: 14, boxShadow: '0 1px 2px rgba(13,27,46,0.03)' }}>
      <div style={{ padding: '16px 18px', borderBottom: `0.5px solid ${P.subtle}`, display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start' }}>
        <div>
          <div style={{ fontSize: 15, color: P.officer900, fontWeight: 700 }}>{title}</div>
          {subtitle && <div style={{ fontSize: 11, color: P.officer400, marginTop: 3 }}>{subtitle}</div>}
        </div>
        {action && (
          <button onClick={action.onClick} style={{ fontSize: 11, color: P.officer600, display: 'flex', alignItems: 'center', gap: 3 }} className="hover:underline">
            {action.label} <ArrowRight size={10} />
          </button>
        )}
      </div>
      <div>{children}</div>
    </div>
  );
}

function RecordLine({ record, onClick, showStatus }) {
  return (
    <div
      onClick={onClick}
      style={{
        padding: '13px 18px', borderBottom: `0.5px solid ${P.subtle}`,
        cursor: 'pointer', display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 12,
      }}
      className="ct-row"
    >
      <div style={{ minWidth: 0, flex: 1 }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: 10, flexWrap: 'wrap' }}>
          <span style={{ fontFamily: MONO, fontSize: 12.5, color: P.officer900, fontWeight: 600 }}>{record.complaint_no || record.id}</span>
          {showStatus && <StatusPill status={record.status || 'Pending'} />}
        </div>
        <div style={{ fontSize: 11.5, color: P.officer600, marginTop: 4, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
          {formatDateReadable(record.complaint_date)} · {record.category || '—'} · {[record.city, record.state].filter(Boolean).join(', ') || '—'}
        </div>
      </div>
      <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'flex-end', gap: 3, flexShrink: 0 }}>
        {record.amount != null && (
          <div style={{ fontFamily: MONO, fontSize: 12.5, color: P.officer900, fontWeight: 600 }}>₹{Number(record.amount).toLocaleString('en-IN')}</div>
        )}
        {showStatus && <StatusPill status={record.status || 'Pending'} />}
      </div>
    </div>
  );
}

function ArchiveLine({ item }) {
  return (
    <div style={{ padding: '10px 16px', borderBottom: `0.5px solid ${P.subtle}`, display: 'flex', alignItems: 'center', gap: 10 }}>
      <Paperclip size={11} style={{ color: P.officer400, flexShrink: 0 }} />
      <div style={{ minWidth: 0, flex: 1 }}>
        <div style={{ fontFamily: MONO, fontSize: 11, color: P.officer900, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
          {item.filename}
        </div>
        <div style={{ fontSize: 10, color: P.officer400, marginTop: 1 }}>Archived {formatDate(item.archived_at)}</div>
      </div>
    </div>
  );
}

function EmptyLine({ text }) {
  return (
    <div style={{ padding: 24, textAlign: 'center', fontSize: 11, color: P.officer400 }}>{text}</div>
  );
}

// ============================================================================
// UploadZone
// ============================================================================

function UploadZone({ busy, onFiles, onText }) {
  const [mode, setMode] = useState('file');
  const [text, setText] = useState('');
  const [dragOver, setDragOver] = useState(false);
  const inputRef = useRef(null);

  return (
    <div style={{ background: '#fff', border: `0.5px solid ${P.subtle}`, borderRadius: 14, boxShadow: '0 1px 2px rgba(13,27,46,0.03)' }}>
      <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', padding: '16px 20px', borderBottom: `0.5px solid ${P.subtle}` }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: 8, fontSize: 11, letterSpacing: '0.14em', textTransform: 'uppercase', color: P.officer700, fontWeight: 700 }}>
          <FilePlus size={14} style={{ color: P.alert }} /> Intake Protocol
        </div>
        <div style={{ display: 'flex', gap: 6 }}>
          <PillToggle on={mode === 'file'} onClick={() => setMode('file')}>File / Image / Email</PillToggle>
          <PillToggle on={mode === 'text'} onClick={() => setMode('text')}>Paste Text</PillToggle>
        </div>
      </div>

      {mode === 'file' ? (
        <div
          onDragOver={(e) => { e.preventDefault(); setDragOver(true); }}
          onDragLeave={() => setDragOver(false)}
          onDrop={(e) => {
            e.preventDefault(); setDragOver(false);
            const fs = Array.from(e.dataTransfer.files);
            if (fs.length && !busy) onFiles(fs);
          }}
          onClick={() => !busy && inputRef.current?.click()}
          style={{
            margin: 20, padding: '40px 20px',
            border: `1.5px dashed ${dragOver ? P.alert : P.subtle}`,
            background: dragOver ? '#FDF6EC' : '#FBFAF8',
            borderRadius: 12, textAlign: 'center', cursor: busy ? 'wait' : 'pointer',
            transition: 'all 120ms',
          }}
        >
          <input
            ref={inputRef}
            type="file"
            multiple
            accept=".pdf,.png,.jpg,.jpeg,.gif,.webp,.txt,.eml"
            onChange={(e) => {
              const fs = Array.from(e.target.files || []);
              if (fs.length) onFiles(fs);
              e.target.value = '';
            }}
            style={{ display: 'none' }}
          />
          <div style={{
            width: 48, height: 48, borderRadius: 12, border: `1.5px solid ${P.subtle}`, background: '#fff',
            display: 'flex', alignItems: 'center', justifyContent: 'center', margin: '0 auto 16px',
          }}>
            {busy ? <Loader2 size={19} className="animate-spin" style={{ color: P.alert }} /> : <Upload size={19} style={{ color: P.officer700 }} />}
          </div>
          {busy ? (
            <div style={{ color: P.officer900, fontSize: 15, fontWeight: 700, marginBottom: 4 }}>{busy}</div>
          ) : (
            <>
              <div style={{ color: P.officer900, fontSize: 15, fontWeight: 700, marginBottom: 4 }}>Batch Intake</div>
              <div style={{ color: P.officer400, fontSize: 12.5 }}>Drop evidentiary files here or click to browse files</div>
            </>
          )}
          <div style={{ display: 'flex', justifyContent: 'center', gap: 16, marginTop: 18 }}>
            <FeatureCheck label="AI duplicate check" />
            <FeatureCheck label="Automatic parsing" />
          </div>
        </div>
      ) : (
        <div style={{ padding: 20, display: 'flex', flexDirection: 'column', gap: 12 }}>
          <textarea
            value={text}
            onChange={(e) => setText(e.target.value)}
            rows={5}
            placeholder="Paste the complaint text, WhatsApp message, email body, or NCRP acknowledgement here…"
            style={{
              width: '100%', border: `0.5px solid ${P.officer200}`, borderRadius: 8,
              padding: 12, fontSize: 13, fontFamily: MONO, outline: 'none',
            }}
          />
          <button
            onClick={() => onText(text)}
            disabled={!!busy || !text.trim()}
            style={{
              padding: '10px 18px', fontSize: 13, fontWeight: 600, background: P.officer900, color: '#fff',
              borderRadius: 8, opacity: (busy || !text.trim()) ? 0.5 : 1,
              display: 'flex', alignItems: 'center', gap: 6, alignSelf: 'flex-start',
            }}
          >
            {busy ? <><Loader2 size={12} className="animate-spin" /> {busy}</> : 'Extract fields'}
          </button>
        </div>
      )}
    </div>
  );
}

function PillToggle({ on, onClick, children }) {
  return (
    <button
      onClick={onClick}
      style={{
        padding: '7px 14px', fontSize: 11.5, fontWeight: 600, borderRadius: 8,
        background: on ? '#fff' : P.officer50,
        color: on ? P.officer900 : P.officer400,
        border: `0.5px solid ${on ? P.officer200 : 'transparent'}`,
      }}
    >{children}</button>
  );
}

function FeatureCheck({ label }) {
  return (
    <div style={{ display: 'flex', alignItems: 'center', gap: 5, fontSize: 10.5, letterSpacing: '0.06em', textTransform: 'uppercase', color: P.officer400, fontWeight: 600 }}>
      <CheckCircle2 size={12} style={{ color: P.officer400 }} /> {label}
    </div>
  );
}

function TabButton({ on, onClick, children }) {
  return (
    <button
      onClick={onClick}
      style={{
        padding: '4px 12px', fontSize: 11, borderRadius: 2,
        background: on ? P.officer800 : 'transparent',
        color: on ? '#fff' : P.officer700,
      }}
    >{children}</button>
  );
}

/**
 * A small "View" button usable anywhere a file appears — batch review,
 * extract review, attach conflict resolution, or the final saved record.
 * Lets a human actually open and read the document at every decision point,
 * not just trust the AI's extracted fields.
 */
function ViewFileButton({ hash, size = 'normal' }) {
  const viewable = hasBlob(hash);
  const small = size === 'small';
  return (
    <button
      onClick={(e) => { e.stopPropagation(); if (viewable) viewBlob(hash); }}
      disabled={!viewable}
      title={viewable ? 'Open the actual document in a new tab' : 'File not available in this session — uploaded before the last refresh'}
      style={{
        display: 'inline-flex', alignItems: 'center', gap: 4, flexShrink: 0,
        fontSize: small ? 10 : 11, padding: small ? '3px 8px' : '4px 10px',
        background: viewable ? '#fff' : '#F5F4F0',
        color: viewable ? P.alert : P.officer400,
        border: `0.5px solid ${viewable ? P.officer200 : P.subtle}`,
        borderRadius: 4,
        cursor: viewable ? 'pointer' : 'not-allowed',
      }}
    >
      <ExternalLink size={small ? 10 : 11} /> View
    </button>
  );
}

// ============================================================================
// FieldsGrid (shared)
// ============================================================================

function FieldsGrid({ fields, onChange, showStatus, authorityTypes }) {
  const set = (k, v) => onChange({ ...fields, [k]: v });
  const lienInfo = showStatus ? computeLienInfo(fields) : null;
  return (
    <div className="p-4 grid grid-cols-2 gap-x-6 gap-y-4">
      {showStatus && (
        <div>
          <label style={{ display: 'block', fontSize: 9, letterSpacing: '0.18em', textTransform: 'uppercase', color: P.officer600, marginBottom: 4 }}>Unique ID (primary key)</label>
          <div style={{
            width: '100%', border: `0.5px solid ${P.subtle}`, borderRadius: 2,
            padding: '6px 8px', fontSize: 13, fontFamily: MONO, color: P.officer900,
            background: P.officer50,
          }}>{fields.unique_id ?? '—'}</div>
        </div>
      )}
      <Field label="Complaint no" value={fields.complaint_no} onChange={(v) => set('complaint_no', v)} mono warning={fields.complaint_no_confidence === 'low' ? "Agent 1 wasn't fully confident it read every character correctly — double-check against the source document." : null} />
      <Field label="Date" value={fields.complaint_date} onChange={(v) => set('complaint_date', v)} placeholder="YYYY-MM-DD" mono />
      <Field label="Authority" value={fields.authority} onChange={(v) => set('authority', v)} />
      <SelectField label="Authority type" value={fields.authority_type} onChange={(v) => set('authority_type', v)} options={authorityTypes || DEFAULT_AUTHORITY_TYPES} />
      <SelectField label="Category" value={fields.category} onChange={(v) => set('category', v)} options={CATEGORIES} />
      <Field label="UTR" value={fields.utr} onChange={(v) => set('utr', v)} mono />
      <Field label="Payment ID" value={fields.payment_id} onChange={(v) => set('payment_id', v)} mono />
      <Field label="Account no" value={fields.account_no} onChange={(v) => set('account_no', v)} mono />
      <Field label="Layer" value={fields.mule_layer == null ? '' : String(fields.mule_layer)} onChange={(v) => set('mule_layer', v ? Number(v) : null)} type="number" mono placeholder="e.g. 9" />
      <Field label="Disputed amount (INR)" value={fields.amount == null ? '' : String(fields.amount)} onChange={(v) => set('amount', v ? Number(v) : null)} type="number" mono />
      <Field label="City" value={fields.city} onChange={(v) => set('city', v)} />
      <Field label="State" value={fields.state} onChange={(v) => set('state', v)} />
      <Field label="Police station" value={fields.police_station} onChange={(v) => set('police_station', v)} />
      <Field label="Mobile" value={fields.mobile_number} onChange={(v) => set('mobile_number', v)} mono />
      <Field label="Merchant ID / VPA" value={fields.merchant_id} onChange={(v) => set('merchant_id', v)} mono />
      <Field label="Merchant name" value={fields.merchant_name} onChange={(v) => set('merchant_name', v)} />
      <Field label="Claimed by" value={fields.merchant_claimant} onChange={(v) => set('merchant_claimant', v)} placeholder="Who's claiming this transaction, if named" />
      {showStatus && (
        <SelectField label="Status" value={fields.status} onChange={(v) => set('status', v)} options={STATUSES} />
      )}
      <div className="col-span-2">
        <label style={{ display: 'block', fontSize: 9, letterSpacing: '0.18em', textTransform: 'uppercase', color: P.officer600, marginBottom: 4 }}>Remarks</label>
        <textarea
          value={fields.remarks || ''}
          onChange={(e) => set('remarks', e.target.value)}
          rows={3}
          style={{ width: '100%', border: `0.5px solid ${P.officer200}`, borderRadius: 2, padding: 8, fontSize: 13, outline: 'none' }}
        />
      </div>

      {showStatus && (
        <div className="col-span-2" style={{ border: `0.5px solid ${P.subtle}`, borderRadius: 6, padding: 14, background: `${P.officer50}66` }}>
          <div style={{ fontSize: 10, letterSpacing: '0.18em', textTransform: 'uppercase', color: P.officer600, fontWeight: 500, marginBottom: 10, display: 'flex', alignItems: 'center', gap: 6 }}>
            <ShieldCheck size={12} /> Merchant lien
          </div>
          <div className="grid grid-cols-2 gap-x-6 gap-y-3" style={{ marginBottom: lienInfo ? 12 : 0 }}>
            <Field
              label="Merchant lien amount (INR)"
              value={fields.lien_amount == null ? '' : String(fields.lien_amount)}
              onChange={(v) => set('lien_amount', v ? Number(v) : null)}
              type="number" mono
              placeholder="Amount frozen"
            />
            <Field
              label="Notice validity (days)"
              value={fields.notice_duration_days == null ? '' : String(fields.notice_duration_days)}
              onChange={(v) => set('notice_duration_days', v ? Number(v) : DEFAULT_NOTICE_DURATION_DAYS)}
              type="number" mono
              placeholder={String(DEFAULT_NOTICE_DURATION_DAYS)}
            />
            <Field
              label="Merchant lien marked on"
              value={fields.lien_marked_at || ''}
              onChange={(v) => set('lien_marked_at', v)}
              placeholder="YYYY-MM-DD (auto-set)"
              mono
            />
            <SelectField
              label="Merchant lien status"
              value={fields.lien_status}
              onChange={(v) => set('lien_status', v)}
              options={['Active', 'Released']}
            />
            <Field
              label="Merchant lien ID"
              value={fields.lien_id || ''}
              onChange={(v) => set('lien_id', v)}
              placeholder="Bank's lien reference, if given"
              mono
            />
          </div>
          {lienInfo && <LienProgressBar info={lienInfo} />}
        </div>
      )}
    </div>
  );
}

/**
 * Visual countdown for a bank lien/freeze notice — shows days elapsed vs the
 * notice's validity window (default 90 days), colour-coded by urgency.
 */
function LienProgressBar({ info }) {
  const { released, isExpired, daysElapsed, daysRemaining, percent, duration, markedAt, lienId } = info;

  let barColor = '#10B981'; // green — plenty of time
  let statusLabel = 'Active';
  let statusColor = '#065F46';
  let statusBg = '#D1FAE5';

  if (released) {
    barColor = P.officer400;
    statusLabel = 'Released';
    statusColor = P.officer700;
    statusBg = P.officer100;
  } else if (isExpired) {
    barColor = P.danger;
    statusLabel = 'Expired — follow up with bank';
    statusColor = '#991B1B';
    statusBg = '#FEE2E2';
  } else if (daysRemaining != null && daysRemaining <= 14) {
    barColor = P.warn;
    statusLabel = `${daysRemaining} day${daysRemaining === 1 ? '' : 's'} left — closing soon`;
    statusColor = '#92400E';
    statusBg = '#FEF3C7';
  } else if (daysRemaining != null) {
    statusLabel = `${daysRemaining} days remaining`;
  }

  return (
    <div>
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 6 }}>
        <span style={{ fontSize: 11, color: P.officer600 }}>
          {markedAt ? <>Marked <span style={{ fontFamily: MONO }}>{markedAt}</span> · {duration}-day window</> : `${duration}-day window (start date not set)`}
          {lienId && <> · Lien ID <span style={{ fontFamily: MONO }}>{lienId}</span></>}
        </span>
        <span style={{
          fontSize: 10, fontWeight: 500, padding: '2px 9px', borderRadius: 10,
          background: statusBg, color: statusColor, whiteSpace: 'nowrap',
        }}>{statusLabel}</span>
      </div>
      <div style={{ height: 8, borderRadius: 4, background: P.officer100, overflow: 'hidden', position: 'relative' }}>
        <div style={{
          height: '100%', width: `${released ? 100 : percent}%`,
          background: barColor, borderRadius: 4,
          transition: 'width 300ms ease',
        }} />
      </div>
      {daysElapsed != null && !released && (
        <div style={{ fontSize: 10, color: P.officer400, marginTop: 4, fontFamily: MONO }}>
          Day {Math.max(0, daysElapsed)} of {duration}
        </div>
      )}
    </div>
  );
}

function Field({ label, value, onChange, mono, type = 'text', placeholder, warning }) {
  return (
    <div>
      <label style={{ display: 'flex', alignItems: 'center', gap: 6, fontSize: 9, letterSpacing: '0.18em', textTransform: 'uppercase', color: P.officer600, marginBottom: 4 }}>
        {label}
        {warning && (
          <span style={{
            display: 'inline-flex', alignItems: 'center', gap: 3, fontSize: 9, letterSpacing: 'normal', textTransform: 'none',
            color: P.warn, fontWeight: 500,
          }} title={warning}>
            <AlertTriangle size={9} /> low confidence
          </span>
        )}
      </label>
      <input
        type={type}
        value={value == null ? '' : String(value)}
        onChange={(e) => onChange(e.target.value)}
        placeholder={placeholder}
        style={{
          width: '100%', border: `0.5px solid ${warning ? P.warn : P.officer200}`, borderRadius: 2,
          padding: '6px 8px', fontSize: 13, outline: 'none',
          fontFamily: mono ? MONO : 'inherit',
        }}
      />
    </div>
  );
}

function SelectField({ label, value, onChange, options }) {
  return (
    <div>
      <label style={{ display: 'block', fontSize: 9, letterSpacing: '0.18em', textTransform: 'uppercase', color: P.officer600, marginBottom: 4 }}>{label}</label>
      <select
        value={value || ''}
        onChange={(e) => onChange(e.target.value)}
        style={{
          width: '100%', border: `0.5px solid ${P.officer200}`, borderRadius: 2,
          padding: '6px 8px', fontSize: 13, outline: 'none', background: '#fff',
        }}
      >
        <option value="">— select —</option>
        {options.map((o) => <option key={o} value={o}>{o}</option>)}
      </select>
    </div>
  );
}

// ============================================================================
// ExtractReview
// ============================================================================

// OLD signature (no initialChecker — always re-ran Agent 2 on mount):
// function ExtractReview({ initial, files, queueLength, existingRecords, onCancel, onSave, onAttachToExisting, onArchiveInstead, authorityTypes }) {
function ExtractReview({ initial, initialChecker = null, files, queueLength, existingRecords, onCancel, onSave, onAttachToExisting, onArchiveInstead, authorityTypes }) {
  const [fields, setFields] = useState(initial);
  const [saving, setSaving] = useState(false);
  const [showAttachPicker, setShowAttachPicker] = useState(false);
  // OLD — always started empty + loading, forcing a fresh Agent 2 call:
  // const [checker, setChecker] = useState(null);
  // const [checkerLoading, setCheckerLoading] = useState(true);
  // NEW — seed from the audit already performed upstream, when there is one.
  const [checker, setChecker] = useState(initialChecker);   // Agent 2 result
  const [checkerLoading, setCheckerLoading] = useState(!initialChecker);
  const [checkerError, setCheckerError] = useState(null);

  async function runChecker(currentFields) {
    setCheckerLoading(true);
    setCheckerError(null);
    try {
      // OLD: const result = await callAgent2Checker(currentFields);
      // NEW — tag with the file name for the same log-matching reason as above.
      const result = await callAgent2Checker(currentFields, files[0]?.name);
      setChecker(result);
      // Apply anything Agent 2 was confident enough to fix itself, right away —
      // the human shouldn't have to click a button to accept an obvious typo fix.
      if (result.autoFixed && result.autoFixed.length > 0) {
        setFields((f) => {
          const next = { ...f };
          for (const fix of result.autoFixed) next[fix.field] = fix.to;
          return next;
        });
      }
    } catch (e) {
      setCheckerError(e.message);
      setChecker(null);
    } finally {
      setCheckerLoading(false);
    }
  }

  // OLD — ran Agent 2 unconditionally on mount. Two problems:
  //   1. evaluateForAutoSave had ALREADY audited these exact fields upstream,
  //      so this was a second, separately-billed call for an identical result.
  //   2. React StrictMode double-invokes effects in dev, making it a third.
  // useEffect(() => {
  //   runChecker(initial);
  //   // eslint-disable-next-line react-hooks/exhaustive-deps
  // }, [initial]);
  //
  // NEW — only call Agent 2 if no audit was handed down, and never twice for
  // the same fields. Note `initial` already has any autoFixed values applied
  // (evaluateForAutoSave applies them before returning), so reusing
  // initialChecker does not skip those corrections.
  const checkedRef = useRef(null);
  useEffect(() => {
    if (checkedRef.current === initial) return;   // StrictMode / re-render guard
    checkedRef.current = initial;
    if (initialChecker) return;                   // already audited upstream — reuse it
    runChecker(initial);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [initial]);

  const verdictReady = !checkerLoading && checker;
  const isApproved = verdictReady && checker.recommendation === 'AUTOMATIC_APPROVAL_RECOMMENDED';
  const needsReview = verdictReady && checker.recommendation === 'MANUAL_CHECKER_REVIEW_REQUIRED';
  const rejected = verdictReady && checker.recommendation === 'REJECT_INVALID_FILE';
  // A complaint_no is what actually makes something a distinct CASE. A UTR,
  // account, or payment ID alone is just a transaction reference — a bare
  // transaction log can legitimately list several of these without being its
  // own case; it's evidence that likely belongs to an existing complaint.
  const noComplaintNo = !fields.complaint_no;
  const hasOtherIdentifiers = !!(fields.utr || fields.payment_id || fields.account_no);
  const noIdentifiersAtAll = noComplaintNo && !hasOtherIdentifiers;
  const transactionOnly = noComplaintNo && hasOtherIdentifiers;

  return (
    <div style={{ background: '#fff', border: `0.5px solid ${P.subtle}`, borderRadius: 2 }}>
      <div className="px-4 py-3" style={{ borderBottom: `0.5px solid ${P.subtle}` }}>
        <div className="flex items-center justify-between">
          <span style={{ fontSize: 10, letterSpacing: '0.18em', textTransform: 'uppercase', color: P.officer600, fontWeight: 500 }}>
            Review and save {queueLength > 1 && <span style={{ color: P.alert }}>· 1 of {queueLength}</span>}
          </span>
          <button onClick={onCancel} style={{ fontSize: 11, color: P.officer600, display: 'flex', alignItems: 'center', gap: 4 }}>
            <X size={12} /> {queueLength > 1 ? 'Discard this one' : 'Cancel'}
          </button>
        </div>
        {files && files.length > 0 && (
          <div className="flex flex-wrap gap-2" style={{ marginTop: 8 }}>
            {files.map((f, i) => (
              <span key={i} style={{
                fontSize: 11, color: P.officer700, fontFamily: MONO, display: 'inline-flex',
                alignItems: 'center', gap: 5, background: P.officer50, padding: '3px 8px 3px 6px', borderRadius: 5,
              }}>
                <Paperclip size={10} style={{ color: P.officer400 }} />{f.name}
                <DocumentTypeBadge type={f.document_type} reason={f.document_type_reason} size="small" />
                <ViewFileButton hash={f.hash} size="small" />
              </span>
            ))}
          </div>
        )}
      </div>

      {noIdentifiersAtAll && files && files.length > 0 && (
        <div style={{
          padding: '12px 16px', borderBottom: `0.5px solid ${P.subtle}`, background: '#EFF6FF',
          display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 12, flexWrap: 'wrap',
        }}>
          <div style={{ display: 'flex', alignItems: 'flex-start', gap: 8 }}>
            <ArchiveIcon size={14} style={{ color: '#1E40AF', flexShrink: 0, marginTop: 1 }} />
            <span style={{ fontSize: 12, color: '#1E3A5F', lineHeight: 1.5 }}>
              No complaint no, UTR, payment ID, or account in this file — it can't be matched back to a case later. If this is just supporting evidence, archiving it keeps it safe until it can be tied to a real complaint.
            </span>
          </div>
          <button
            onClick={() => onArchiveInstead(fields, files)}
            style={{ fontSize: 11, padding: '6px 14px', background: '#1E40AF', color: '#fff', borderRadius: 5, flexShrink: 0, whiteSpace: 'nowrap' }}
          >
            Archive instead
          </button>
        </div>
      )}

      {transactionOnly && files && files.length > 0 && (
        <div style={{
          padding: '12px 16px', borderBottom: `0.5px solid ${P.subtle}`, background: '#FEF3C7',
          display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 12, flexWrap: 'wrap',
        }}>
          <div style={{ display: 'flex', alignItems: 'flex-start', gap: 8 }}>
            <Info size={14} style={{ color: '#92400E', flexShrink: 0, marginTop: 1 }} />
            <span style={{ fontSize: 12, color: '#78350F', lineHeight: 1.5 }}>
              This has transaction details (UTR, account, or payment ID) but no complaint number — it may be evidence for an existing complaint rather than a case of its own. A matching UTR here doesn't automatically mean it's the same case as wherever else that number appears.
            </span>
          </div>
          <div style={{ display: 'flex', gap: 8, flexShrink: 0 }}>
            <button
              onClick={() => onArchiveInstead(fields, files)}
              style={{ fontSize: 11, padding: '6px 14px', background: '#fff', color: '#92400E', border: '0.5px solid #FDE68A', borderRadius: 5, whiteSpace: 'nowrap' }}
            >
              Archive instead
            </button>
            <button
              onClick={() => setShowAttachPicker(true)}
              style={{ fontSize: 11, padding: '6px 14px', background: '#92400E', color: '#fff', borderRadius: 5, whiteSpace: 'nowrap' }}
            >
              Attach to existing case
            </button>
          </div>
        </div>
      )}

      {fields.company_account_match && (
        <div style={{
          padding: '12px 16px', borderBottom: `0.5px solid ${P.subtle}`, background: '#EDE9FE',
          display: 'flex', alignItems: 'flex-start', gap: 8,
        }}>
          <ShieldCheck size={14} style={{ color: '#5B21B6', flexShrink: 0, marginTop: 1 }} />
          <span style={{ fontSize: 12, color: '#4C1D95', lineHeight: 1.5 }}>
            Account matches your registered company account <b>"{fields.company_account_match.label}"</b> (matched on last 6 digits). Agent 2 will pay extra attention to the amount and UTR here — worth a manual double-check against your bank records too.
          </span>
        </div>
      )}

      {fields.merchant_match && (
        <div style={{
          padding: '12px 16px', borderBottom: `0.5px solid ${P.subtle}`, background: '#FCE7F3',
          display: 'flex', alignItems: 'flex-start', gap: 8,
        }}>
          <BookOpen size={14} style={{ color: '#9F1239', flexShrink: 0, marginTop: 1 }} />
          <span style={{ fontSize: 12, color: '#831843', lineHeight: 1.5 }}>
            Matches registered merchant <b>"{fields.merchant_match.merchant_name}"</b> in your Merchant registry
            {fields.merchant_match.lien_status && fields.merchant_match.lien_status !== 'None' && <> — current lien status: <b>{fields.merchant_match.lien_status}</b></>}.
            {fields.merchant_claimant && <> This case names <b>"{fields.merchant_claimant}"</b> as the claimant — the registry entry will update automatically when saved.</>}
          </span>
        </div>
      )}

      {/* Maker / Checker audit card */}
      <CheckerAuditCard
        loading={checkerLoading}
        error={checkerError}
        checker={checker}
        onRerun={() => runChecker(fields)}
      />

      <FieldsGrid fields={fields} onChange={setFields} authorityTypes={authorityTypes} />

      <div className="px-4 py-3 flex justify-between items-center gap-2" style={{ borderTop: `0.5px solid ${P.subtle}` }}>
        <button
          onClick={() => setShowAttachPicker(true)}
          style={{ fontSize: 11, color: P.officer600, display: 'flex', alignItems: 'center', gap: 4 }}
          className="hover:underline"
        >
          <GitMerge size={11} /> Attach to existing case instead…
        </button>
        <div className="flex gap-2 items-center">
          {needsReview && <span style={{ fontSize: 10, color: '#92400E' }}>Checker flagged this — review before saving</span>}
          {rejected && <span style={{ fontSize: 10, color: P.danger }}>Checker recommends rejecting this file</span>}
          <button onClick={onCancel} style={{ padding: '6px 12px', fontSize: 13, color: P.officer700, borderRadius: 2 }}>
            {queueLength > 1 ? 'Discard' : 'Discard'}
          </button>
          <button
            onClick={async () => { setSaving(true); await onSave(fields, files || [], checker); setSaving(false); }}
            disabled={saving}
            style={{
              padding: '8px 16px', fontSize: 13, color: '#fff', borderRadius: 2, opacity: saving ? 0.6 : 1,
              background: rejected ? P.danger : needsReview ? P.warn : P.officer800,
            }}
          >
            {saving ? 'Saving…' : isApproved ? 'Save (Checker approved)' : rejected ? 'Save anyway (not recommended)' : 'Save to master data'}
          </button>
        </div>
      </div>

      {showAttachPicker && (
        <AttachToExistingPicker
          records={existingRecords}
          onPick={(id) => { setShowAttachPicker(false); onAttachToExisting(id, fields, files || [], checker); }}
          onCancel={() => setShowAttachPicker(false)}
        />
      )}
    </div>
  );
}

/**
 * Shows Agent 2 (Checker)'s audit of Agent 1 (Maker)'s extraction — a loading
 * state while the audit runs, then a verdict card with score, what passed,
 * what got flagged, and any suggested corrections the human can apply.
 */
function CheckerAuditCard({ loading, error, checker, onRerun }) {
  const [showFixed, setShowFixed] = useState(false);

  if (loading) {
    return (
      <div style={{ padding: '12px 16px', borderBottom: `0.5px solid ${P.subtle}`, background: P.officer50, display: 'flex', alignItems: 'center', gap: 8 }}>
        <Loader2 size={13} className="animate-spin" style={{ color: P.officer600 }} />
        <span style={{ fontSize: 12, color: P.officer700 }}>Agent 2 (Checker) is looking this over…</span>
      </div>
    );
  }

  if (error) {
    return (
      <div style={{ padding: '12px 16px', borderBottom: `0.5px solid ${P.subtle}`, background: '#FEF2F2', display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 8 }}>
        <span style={{ fontSize: 12, color: P.danger }}>Checker audit failed: {error}</span>
        <button onClick={onRerun} style={{ fontSize: 11, color: P.danger, textDecoration: 'underline' }}>Retry</button>
      </div>
    );
  }

  if (!checker) return null;

  const verdictStyle = {
    PASSED:            { bg: '#D1FAE5', color: '#065F46', label: 'Looks good' },
    FLAGGED_WARNINGS:  { bg: '#FEF3C7', color: '#92400E', label: 'A couple things to check' },
    FAILED_AUDIT:      { bg: '#FEE2E2', color: '#991B1B', label: 'Needs a closer look' },
  }[checker.verdict] || { bg: P.officer50, color: P.officer700, label: checker.verdict };

  const fixedCount = checker.autoFixed?.length || 0;

  return (
    <div style={{ padding: '14px 16px', borderBottom: `0.5px solid ${P.subtle}`, background: '#FCFCFC' }}>
      <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', marginBottom: 10, flexWrap: 'wrap', gap: 8 }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
          <div style={{
            width: 30, height: 30, borderRadius: 6, background: verdictStyle.bg,
            display: 'flex', alignItems: 'center', justifyContent: 'center', flexShrink: 0,
          }}>
            <ShieldCheck size={15} style={{ color: verdictStyle.color }} />
          </div>
          <div>
            <div style={{ fontSize: 12, fontWeight: 500, color: P.officer900 }}>
              Agent 2 (Checker) — <span style={{ color: verdictStyle.color }}>{verdictStyle.label}</span>
              {checker.score != null && <span style={{ color: P.officer400, fontWeight: 400, fontFamily: MONO }}> · {checker.score}/100</span>}
            </div>
            {checker.summary && <div style={{ fontSize: 11, color: P.officer600, marginTop: 2 }}>{checker.summary}</div>}
          </div>
        </div>
        <button onClick={onRerun} style={{ fontSize: 10, color: P.officer600, display: 'flex', alignItems: 'center', gap: 3 }} className="hover:underline">
          <History size={10} /> Re-run
        </button>
      </div>

      {fixedCount > 0 && (
        <div style={{ marginBottom: checker.flaggedIssues.length > 0 ? 10 : 0 }}>
          <button
            onClick={() => setShowFixed((s) => !s)}
            style={{ display: 'flex', alignItems: 'center', gap: 6, fontSize: 11, color: '#065F46' }}
          >
            <span style={{ color: '#10B981' }}>✓</span>
            Automatically fixed {fixedCount} small thing{fixedCount === 1 ? '' : 's'} — no action needed
            {showFixed ? <ChevronUp size={11} /> : <ChevronDown size={11} />}
          </button>
          {showFixed && (
            <div style={{ marginTop: 6, display: 'flex', flexDirection: 'column', gap: 4, paddingLeft: 20 }}>
              {checker.autoFixed.map((fix, i) => (
                <div key={i} style={{ fontSize: 11, color: P.officer600 }}>
                  <span style={{ fontWeight: 500 }}>{FIELD_LABELS[fix.field] || fix.field}:</span>{' '}
                  <span style={{ fontFamily: MONO, textDecoration: 'line-through', color: P.officer400 }}>{String(fix.from)}</span>
                  {' → '}
                  <span style={{ fontFamily: MONO, color: '#065F46' }}>{String(fix.to)}</span>
                  {fix.reason && <span style={{ color: P.officer400 }}> · {fix.reason}</span>}
                </div>
              ))}
            </div>
          )}
        </div>
      )}

      {checker.flaggedIssues.length > 0 && (
        <div>
          <div style={{ fontSize: 9, letterSpacing: '0.14em', textTransform: 'uppercase', color: '#92400E', fontWeight: 500, marginBottom: 6 }}>
            Worth a quick check
          </div>
          <div style={{ display: 'flex', flexDirection: 'column', gap: 5 }}>
            {checker.flaggedIssues.map((c, i) => (
              <div key={i} style={{ fontSize: 12, color: P.officer800, display: 'flex', gap: 6, alignItems: 'flex-start' }}>
                <span style={{ color: P.warn, flexShrink: 0 }}>!</span> {c}
              </div>
            ))}
          </div>
        </div>
      )}
    </div>
  );
}

function AttachToExistingPicker({ records, onPick, onCancel, title = 'Attach to existing case', excludeId = null }) {
  const [q, setQ] = useState('');
  const filtered = useMemo(() => {
    const pool = excludeId ? records.filter((r) => r.id !== excludeId) : records;
    const needle = q.trim().toLowerCase();
    if (!needle) return pool.slice(0, 15);
    return pool.filter((r) => {
      const hay = [r.complaint_no, r.utr, r.account_no, r.city, r.state, r.remarks].filter(Boolean).join(' ').toLowerCase();
      return hay.includes(needle);
    }).slice(0, 15);
  }, [records, q, excludeId]);

  return (
    <div className="ct-overlay" onClick={onCancel}>
      <div className="ct-modal" onClick={(e) => e.stopPropagation()}>
        <div className="flex items-center justify-between px-4 py-3" style={{ borderBottom: `0.5px solid ${P.subtle}` }}>
          <span style={{ fontSize: 10, letterSpacing: '0.18em', textTransform: 'uppercase', color: P.officer600, fontWeight: 500 }}>{title}</span>
          <button onClick={onCancel} style={{ color: P.officer600 }}><X size={14} /></button>
        </div>
        <div className="p-4">
          <input
            value={q}
            onChange={(e) => setQ(e.target.value)}
            placeholder="Search by complaint no, UTR, account, city…"
            autoFocus
            style={{ width: '100%', border: `0.5px solid ${P.officer200}`, borderRadius: 2, padding: '6px 8px', fontSize: 13, outline: 'none' }}
          />
          <div className="mt-3 space-y-1 max-h-96 overflow-auto">
            {filtered.length === 0 ? (
              <div style={{ fontSize: 12, color: P.officer400, padding: 12, textAlign: 'center' }}>No cases match.</div>
            ) : filtered.map((r) => (
              <button
                key={r.id}
                onClick={() => onPick(r.id)}
                style={{ width: '100%', textAlign: 'left', padding: 10, border: `0.5px solid ${P.subtle}`, borderRadius: 2, background: '#fff' }}
                className="hover:bg-slate-50"
              >
                <div className="flex justify-between items-baseline">
                  <span style={{ fontFamily: MONO, fontSize: 12, color: P.officer900, fontWeight: 500 }}>{r.complaint_no || r.id}</span>
                  <span style={{ fontFamily: MONO, fontSize: 10, color: P.officer400 }}>{r.complaint_date || '—'}</span>
                </div>
                <div style={{ fontSize: 11, color: P.officer600, marginTop: 2 }}>
                  {r.category || '—'} · {[r.city, r.state].filter(Boolean).join(', ') || '—'}
                  {r.amount != null && <> · ₹{r.amount.toLocaleString('en-IN')}</>}
                </div>
              </button>
            ))}
          </div>
        </div>
      </div>
    </div>
  );
}

// ============================================================================
// RecordDetail
// ============================================================================

/**
 * Shows the Maker/Checker outcome for a saved record — who proposed it (Maker),
 * what Agent 2 (Checker) found when it audited the extraction, and lets a
 * human reviewer approve or reject regardless of what the AI recommended.
 */
function ApprovalPanel({ record, onSetApproval, onReverify, reverifying }) {
  const [open, setOpen] = useState(record.approval_status === 'Pending Checker review' || record.approval_status === 'Rejected');
  const [showFixed, setShowFixed] = useState(false);
  const status = record.approval_status || 'Not reviewed';
  const hasCheckerData = record.checker_verdict || (record.checker_issues && record.checker_issues.length > 0) || (record.checker_auto_fixed && record.checker_auto_fixed.length > 0);

  const verdictStyle = {
    PASSED:            { bg: '#D1FAE5', color: '#065F46', label: 'Looks good' },
    FLAGGED_WARNINGS:  { bg: '#FEF3C7', color: '#92400E', label: 'A couple things to check' },
    FAILED_AUDIT:      { bg: '#FEE2E2', color: '#991B1B', label: 'Needs a closer look' },
  }[record.checker_verdict] || null;

  const fixedCount = record.checker_auto_fixed?.length || 0;

  return (
    <div style={{ borderBottom: `0.5px solid ${P.subtle}` }}>
      <button
        onClick={() => setOpen((o) => !o)}
        style={{
          width: '100%', display: 'flex', alignItems: 'center', justifyContent: 'space-between',
          padding: '10px 16px', fontSize: 10, letterSpacing: '0.18em', textTransform: 'uppercase',
          color: P.officer600, fontWeight: 500, background: `${P.officer50}44`,
        }}
      >
        <span style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
          <ShieldCheck size={12} /> Maker / Checker
          {record.maker_name && (
            <span style={{ letterSpacing: 'normal', textTransform: 'none', color: P.officer400, fontWeight: 400 }}>
              · Proposed by {record.maker_name}
            </span>
          )}
        </span>
        {open ? <ChevronUp size={12} /> : <ChevronDown size={12} />}
      </button>

      {open && (
        <div style={{ padding: '4px 16px 16px' }}>
          {!hasCheckerData ? (
            <div style={{ fontSize: 12, color: P.officer400, padding: '8px 0' }}>
              This case was created before Agent 2 (Checker) existed, or hasn't been audited yet.
            </div>
          ) : (
            <div style={{ marginBottom: 12 }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: 10, marginBottom: 8 }}>
                {verdictStyle && (
                  <span style={{
                    fontSize: 10, fontWeight: 500, padding: '2px 9px', borderRadius: 10,
                    background: verdictStyle.bg, color: verdictStyle.color,
                  }}>{verdictStyle.label}</span>
                )}
                {record.checker_score != null && (
                  <span style={{ fontSize: 11, color: P.officer600, fontFamily: MONO }}>{record.checker_score}/100</span>
                )}
                {record.checker_name && (
                  <span style={{ fontSize: 11, color: P.officer400 }}>· Audited by {record.checker_name}</span>
                )}
              </div>
              {record.checker_summary && (
                <div style={{ fontSize: 12, color: P.officer700, marginBottom: 10 }}>{record.checker_summary}</div>
              )}

              {fixedCount > 0 && (
                <div style={{ marginBottom: record.checker_issues?.length > 0 ? 10 : 0 }}>
                  <button
                    onClick={() => setShowFixed((s) => !s)}
                    style={{ display: 'flex', alignItems: 'center', gap: 6, fontSize: 11, color: '#065F46' }}
                  >
                    <span style={{ color: '#10B981' }}>✓</span>
                    Automatically fixed {fixedCount} small thing{fixedCount === 1 ? '' : 's'}
                    {showFixed ? <ChevronUp size={11} /> : <ChevronDown size={11} />}
                  </button>
                  {showFixed && (
                    <div style={{ marginTop: 6, display: 'flex', flexDirection: 'column', gap: 4, paddingLeft: 18 }}>
                      {record.checker_auto_fixed.map((fix, i) => (
                        <div key={i} style={{ fontSize: 11, color: P.officer600 }}>
                          <span style={{ fontWeight: 500 }}>{FIELD_LABELS[fix.field] || fix.field}:</span>{' '}
                          <span style={{ fontFamily: MONO, textDecoration: 'line-through', color: P.officer400 }}>{String(fix.from)}</span>
                          {' → '}
                          <span style={{ fontFamily: MONO, color: '#065F46' }}>{String(fix.to)}</span>
                        </div>
                      ))}
                    </div>
                  )}
                </div>
              )}

              {record.checker_issues?.length > 0 && (
                <div>
                  <div style={{ fontSize: 9, letterSpacing: '0.14em', textTransform: 'uppercase', color: '#92400E', fontWeight: 500, marginBottom: 5 }}>Worth a quick check</div>
                  {record.checker_issues.map((c, i) => (
                    <div key={i} style={{ fontSize: 12, color: P.officer800, display: 'flex', gap: 5, marginBottom: 2 }}>
                      <span style={{ color: P.warn, flexShrink: 0 }}>!</span> {c}
                    </div>
                  ))}
                </div>
              )}
            </div>
          )}

          {/* Human override */}
          <div style={{ display: 'flex', alignItems: 'center', gap: 8, paddingTop: 10, borderTop: `0.5px solid ${P.subtle}` }}>
            <span style={{ fontSize: 11, color: P.officer600, marginRight: 4 }}>Human review:</span>
            <button
              onClick={() => onSetApproval(record.id, 'Approved')}
              disabled={status === 'Approved'}
              style={{
                fontSize: 11, padding: '5px 12px', borderRadius: 5,
                background: status === 'Approved' ? P.officer100 : '#D1FAE5',
                color: status === 'Approved' ? P.officer400 : '#065F46',
                display: 'flex', alignItems: 'center', gap: 4,
              }}
            >
              <ShieldCheck size={11} /> Approve
            </button>
            <button
              onClick={() => onSetApproval(record.id, 'Rejected')}
              disabled={status === 'Rejected'}
              style={{
                fontSize: 11, padding: '5px 12px', borderRadius: 5,
                background: status === 'Rejected' ? P.officer100 : '#FEE2E2',
                color: status === 'Rejected' ? P.officer400 : '#991B1B',
                display: 'flex', alignItems: 'center', gap: 4,
              }}
            >
              <X size={11} /> Reject
            </button>
            {status !== 'Not reviewed' && status !== 'Pending Checker review' && (
              <button
                onClick={() => onSetApproval(record.id, 'Pending Checker review')}
                style={{ fontSize: 11, color: P.officer600 }}
                className="hover:underline"
              >
                Reset to pending
              </button>
            )}
            <div style={{ flex: 1 }} />
            <button
              onClick={() => onReverify(record.id)}
              disabled={reverifying}
              title="Re-runs Agent 2 against the current saved fields — especially the complaint/acknowledgement number — and writes any confident corrections straight into this case"
              style={{
                fontSize: 11, padding: '5px 12px', borderRadius: 5,
                background: '#fff', color: P.officer800, border: `0.5px solid ${P.officer200}`,
                display: 'flex', alignItems: 'center', gap: 4, opacity: reverifying ? 0.6 : 1,
              }}
            >
              {reverifying ? <Loader2 size={11} className="animate-spin" /> : <History size={11} />}
              {reverifying ? 'Re-verifying…' : 'Re-verify with Agent 2'}
            </button>
          </div>
        </div>
      )}
    </div>
  );
}

function RecordDetail({ record, allRecords, sensitivity, onClose, onRequestUpdate, onAttachFile, onDelete, onOpenRecord, onSetApproval, onOpenMergePicker, onArchiveCase, onUnarchiveCase, authorityTypes, onReverify, reverifying, companyAccounts, merchants }) {
  const [fields, setFields] = useState(record);
  const [dirty, setDirty] = useState(false);
  const attachRef = useRef(null);

  useEffect(() => {
    setFields(record);
    setDirty(false);
  }, [record.id, record.updated_at]);

  function handleChange(next) {
    setFields(next);
    setDirty(true);
  }

  const linkedCases = useMemo(
    () => findLinkedRecords(record, allRecords.filter((r) => !r.archived), sensitivity || 'loose'),
    [record, allRecords, sensitivity]
  );

  // Recomputed live against the CURRENT registries, not just whatever was
  // true when this case was last saved — otherwise adding a company account
  // or merchant to the registry today would never retroactively show up on
  // cases saved before that, since the stored match is only a snapshot.
  const liveCompanyMatch = useMemo(() => matchCompanyAccount(fields, companyAccounts), [fields, companyAccounts]);
  const liveMerchantMatch = useMemo(() => matchMerchant(fields.merchant_id, merchants), [fields.merchant_id, merchants]);

  return (
    <div style={{ background: '#fff', border: `0.5px solid ${P.subtle}`, borderRadius: 2 }}>
      <div className="flex items-center justify-between px-4 py-3" style={{ borderBottom: `0.5px solid ${P.subtle}` }}>
        <div className="flex items-baseline gap-3 flex-wrap">
          <span style={{ fontSize: 10, letterSpacing: '0.18em', textTransform: 'uppercase', color: P.officer600, fontWeight: 500 }}>Record</span>
          <span style={{ fontSize: 13, color: P.officer900, fontFamily: MONO, fontWeight: 500 }}>{record.complaint_no || '—'}</span>
          <span style={{ fontSize: 10, color: P.officer400, fontFamily: MONO }}>· {record.id}</span>
        </div>
        <div className="flex items-center gap-4">
          <button
            onClick={() => onOpenMergePicker(record)}
            style={{ fontSize: 11, color: P.officer600, display: 'flex', alignItems: 'center', gap: 4 }}
            className="hover:underline"
          >
            <GitMerge size={11} /> Merge into another case…
          </button>
          {record.archived ? (
            <button
              onClick={() => onUnarchiveCase(record.id)}
              style={{ fontSize: 11, color: P.officer600, display: 'flex', alignItems: 'center', gap: 4 }}
              className="hover:underline"
            >
              <ArchiveRestore size={11} /> Unarchive
            </button>
          ) : (
            <button
              onClick={() => onArchiveCase(record.id)}
              style={{ fontSize: 11, color: P.officer600, display: 'flex', alignItems: 'center', gap: 4 }}
              className="hover:underline"
            >
              <ArchiveIcon size={11} /> Archive this case
            </button>
          )}
          <button
            onClick={() => onDelete(record)}
            style={{ fontSize: 11, color: P.danger, display: 'flex', alignItems: 'center', gap: 4 }}
          >
            <Trash2 size={11} /> Delete
          </button>
          <button onClick={onClose} style={{ fontSize: 11, color: P.officer600, display: 'flex', alignItems: 'center', gap: 4 }}>
            <X size={12} /> Close
          </button>
        </div>
      </div>

      {record.archived && (
        <div style={{ padding: '8px 16px', background: '#F1F5F9', borderBottom: `0.5px solid ${P.subtle}`, fontSize: 11, color: P.officer600, display: 'flex', alignItems: 'center', gap: 6 }}>
          <ArchiveIcon size={12} /> This case is archived — it won't appear in Master Data, Lien Tracker, or Duplicate Records until you unarchive it.
        </div>
      )}

      {liveCompanyMatch && (
        <div style={{ padding: '8px 16px', background: '#EDE9FE', borderBottom: `0.5px solid ${P.subtle}`, fontSize: 11, color: '#4C1D95', display: 'flex', alignItems: 'center', gap: 6 }}>
          <ShieldCheck size={12} /> Involves your registered company account "<b>{liveCompanyMatch.company_name || liveCompanyMatch.label}</b>" — worth double-checking amount and UTR against your bank records.
        </div>
      )}

      {!liveCompanyMatch && (fields.account_no || fields.merchant_name) && (
        <div style={{ padding: '8px 16px', background: `${P.officer50}66`, borderBottom: `0.5px solid ${P.subtle}`, fontSize: 10.5, color: P.officer400, display: 'flex', alignItems: 'center', gap: 6 }} title="No registered company account matched this case. Shown so you can compare against what's in Company Accounts and spot a naming/number mismatch yourself.">
            <Info size={11} /> No company account match — extracted: {fields.account_no ? <>account ending <b style={{ fontFamily: MONO }}>{last6(fields.account_no)}</b></> : 'no account no.'}{fields.merchant_name && <>, merchant "<b>{fields.merchant_name}</b>"</>}
        </div>
      )}

      {liveMerchantMatch && (
        <div style={{ padding: '8px 16px', background: '#FCE7F3', borderBottom: `0.5px solid ${P.subtle}`, fontSize: 11, color: '#831843', display: 'flex', alignItems: 'center', gap: 6 }}>
          <BookOpen size={12} /> Matches registered merchant "<b>{liveMerchantMatch.merchant_name}</b>"
          {liveMerchantMatch.lien_status && liveMerchantMatch.lien_status !== 'None' && <> — lien status: <b>{liveMerchantMatch.lien_status}</b></>}
        </div>
      )}

      {/* Metadata strip */}
      <div style={{
        padding: '6px 16px', borderBottom: `0.5px solid ${P.subtle}`,
        background: `${P.officer50}88`, fontSize: 10, color: P.officer600,
        display: 'flex', gap: 20, flexWrap: 'wrap', alignItems: 'center', fontFamily: MONO,
      }}>
        <span>Created: {formatDate(record.created_at)}</span>
        {record.updated_at !== record.created_at && (
          <span>Updated: {formatDate(record.updated_at)}</span>
        )}
        <span>{record.files.length} attached file{record.files.length === 1 ? '' : 's'}</span>
        <span style={{ marginLeft: 'auto', color: P.officer700 }}>Status: {fields.status || 'Pending'}</span>
        <ApprovalPill status={record.approval_status || 'Not reviewed'} />
      </div>

      {/* Maker / Checker panel */}
      <ApprovalPanel record={record} onSetApproval={onSetApproval} onReverify={onReverify} reverifying={reverifying} />


      {/* Linked cases — different complaints sharing suspect infrastructure */}
      {linkedCases.length > 0 && (
        <div style={{ padding: '12px 16px', borderBottom: `0.5px solid ${P.subtle}`, background: '#FEF3C7' }}>
          <div style={{ fontSize: 10, letterSpacing: '0.18em', textTransform: 'uppercase', color: '#92400E', fontWeight: 500, marginBottom: 8, display: 'flex', alignItems: 'center', gap: 6 }}>
            <GitMerge size={12} /> Linked cases ({linkedCases.length})
          </div>
          <div style={{ fontSize: 11, color: '#78350F', marginBottom: 8, lineHeight: 1.5 }}>
            These are separate complaints that share suspect infrastructure with this one — likely the same fraud network.
          </div>
          <div className="space-y-2" style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
            {linkedCases.map(({ record: r, reasons }) => (
              <button
                key={r.id}
                onClick={() => onOpenRecord(r)}
                style={{
                  width: '100%', textAlign: 'left', padding: 10, borderRadius: 6,
                  background: '#fff', border: '0.5px solid #FDE68A',
                  display: 'flex', flexDirection: 'column', gap: 4,
                }}
              >
                <div className="flex items-baseline justify-between">
                  <span style={{ fontFamily: MONO, fontSize: 12, color: P.officer900, fontWeight: 500 }}>{r.complaint_no || r.id}</span>
                  <span style={{ fontFamily: MONO, fontSize: 10, color: P.officer400 }}>{r.complaint_date || '—'}</span>
                </div>
                <div style={{ fontSize: 11, color: P.officer600 }}>
                  {r.category || '—'} · {[r.city, r.state].filter(Boolean).join(', ') || '—'}
                  {r.amount != null && <> · ₹{r.amount.toLocaleString('en-IN')}</>}
                </div>
                <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
                  {reasons.map((rz, i) => (
                    <span key={i} style={{ fontSize: 9, textTransform: 'uppercase', letterSpacing: '0.1em', padding: '2px 7px', borderRadius: 3, background: '#FDE68A', color: '#78350F', fontFamily: MONO }}>
                      {rz}
                    </span>
                  ))}
                </div>
              </button>
            ))}
          </div>
        </div>
      )}

      <FieldsGrid fields={fields} onChange={handleChange} showStatus authorityTypes={authorityTypes} />

      {/* Files section */}
      <div style={{ borderTop: `0.5px solid ${P.subtle}`, padding: '12px 16px' }}>
        <div className="flex items-center justify-between mb-2">
          <span style={{ fontSize: 10, letterSpacing: '0.18em', textTransform: 'uppercase', color: P.officer600, fontWeight: 500 }}>
            Attached files ({record.files.length})
          </span>
          <button
            onClick={() => attachRef.current?.click()}
            style={{ fontSize: 11, color: P.alert, display: 'flex', alignItems: 'center', gap: 4 }}
            className="hover:underline"
          >
            <FilePlus size={11} /> Attach another file
          </button>
          <input
            ref={attachRef} type="file" style={{ display: 'none' }}
            accept=".pdf,.png,.jpg,.jpeg,.gif,.webp,.txt,.eml"
            onChange={(e) => {
              const f = e.target.files?.[0];
              if (f) onAttachFile(record.id, f);
              e.target.value = '';
            }}
          />
        </div>
        {record.files.length === 0 ? (
          <div style={{ fontSize: 12, color: P.officer400 }}>No files attached to this record.</div>
        ) : (
          <div className="space-y-1">
            {record.files.map((f, i) => {
              const viewable = hasBlob(f.hash);
              return (
                <div key={i} style={{ padding: '8px 0', borderBottom: i < record.files.length - 1 ? `0.5px solid ${P.subtle}` : 'none' }}>
                  <div style={{ display: 'flex', alignItems: 'center', gap: 8, fontSize: 12 }}>
                    <Paperclip size={11} style={{ color: P.officer400, flexShrink: 0 }} />
                    <span
                      style={{ fontFamily: MONO, color: P.officer900, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}
                      title={f.original_name && f.original_name !== f.name ? `Originally uploaded as: ${f.original_name}` : undefined}
                    >{f.name}</span>
                    <div style={{ flex: 1 }} />
                    <button
                      onClick={() => viewable && viewBlob(f.hash)}
                      disabled={!viewable}
                      title={viewable ? 'Open in a new tab' : 'File not available in this session — uploaded before the last refresh'}
                      style={{
                        display: 'flex', alignItems: 'center', gap: 4, flexShrink: 0,
                        fontSize: 11, padding: '4px 10px',
                        background: viewable ? '#fff' : '#F5F4F0',
                        color: viewable ? P.alert : P.officer400,
                        border: `0.5px solid ${viewable ? P.officer200 : P.subtle}`,
                        borderRadius: 4,
                        cursor: viewable ? 'pointer' : 'not-allowed',
                      }}
                    >
                      <ExternalLink size={11} /> View
                    </button>
                  </div>
                  <div style={{ display: 'flex', alignItems: 'center', gap: 6, marginTop: 4, marginLeft: 19, flexWrap: 'wrap' }}>
                    <DocumentTypeBadge type={f.document_type} reason={f.document_type_reason} size="small" />
                    <span style={{
                      fontSize: 9, textTransform: 'uppercase', letterSpacing: '0.1em',
                      padding: '1px 6px', borderRadius: 8,
                      background: f.source === 'update' ? '#DBEAFE' : f.source === 'manual' ? '#FEF3C7' : f.source === 'merged' ? '#EDE9FE' : P.officer50,
                      color: f.source === 'update' ? '#1E40AF' : f.source === 'manual' ? '#92400E' : f.source === 'merged' ? '#5B21B6' : P.officer700,
                    }}>{f.source}</span>
                    <span style={{ fontSize: 10, color: P.officer400 }}>{formatDate(f.added_at)}</span>
                  </div>
                </div>
              );
            })}
          </div>
        )}
      </div>

      {/* Actions */}
      <div className="px-4 py-3 flex justify-end gap-2" style={{ borderTop: `0.5px solid ${P.subtle}` }}>
        <button onClick={onClose} style={{ padding: '6px 12px', fontSize: 13, color: P.officer700, borderRadius: 2 }}>Close</button>
        <button
          onClick={() => onRequestUpdate(record.id, fields)}
          disabled={!dirty}
          style={{
            padding: '8px 16px', fontSize: 13,
            background: dirty ? P.officer800 : P.officer100,
            color: dirty ? '#fff' : P.officer600,
            borderRadius: 2,
            cursor: dirty ? 'pointer' : 'default',
          }}
        >
          {dirty ? 'Save changes' : 'No changes'}
        </button>
      </div>

      {/* History timeline */}
      <HistoryTimeline history={record.history} />
    </div>
  );
}

// ============================================================================
// HistoryTimeline
// ============================================================================

function HistoryTimeline({ history }) {
  const [open, setOpen] = useState(true);
  const events = [...(history || [])].reverse(); // newest first

  return (
    <div style={{ borderTop: `0.5px solid ${P.subtle}`, background: `${P.officer50}55` }}>
      <button
        onClick={() => setOpen((o) => !o)}
        style={{
          width: '100%', padding: '10px 16px', display: 'flex',
          alignItems: 'center', justifyContent: 'space-between',
          fontSize: 10, letterSpacing: '0.18em', textTransform: 'uppercase',
          color: P.officer600, fontWeight: 500,
        }}
      >
        <span style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
          <History size={12} /> History / changes ({events.length})
        </span>
        {open ? <ChevronUp size={12} /> : <ChevronDown size={12} />}
      </button>
      {open && (
        <div style={{ padding: '0 16px 16px' }}>
          {events.length === 0 ? (
            <div style={{ fontSize: 12, color: P.officer400 }}>No history yet.</div>
          ) : (
            <div style={{ position: 'relative', paddingLeft: 20 }}>
              <div style={{ position: 'absolute', left: 6, top: 4, bottom: 4, width: 1, background: P.officer200 }} />
              {events.map((ev, i) => <HistoryEvent key={i} event={ev} />)}
            </div>
          )}
        </div>
      )}
    </div>
  );
}

function HistoryEvent({ event }) {
  let icon, title, detail;
  switch (event.type) {
    case 'created':
      icon = <FilePlus size={12} />;
      title = 'Record created';
      detail = event.source === 'file'
        ? `From file${event.filenames?.length > 1 ? 's' : ''}: ${(event.filenames || []).join(', ') || event.filename}`
        : 'From pasted text';
      break;
    case 'field_edit':
      icon = <Edit3 size={12} />;
      title = `${event.changes.length} field${event.changes.length === 1 ? '' : 's'} edited`;
      detail = <FieldChangesList changes={event.changes} />;
      break;
    case 'merchant_lien_sync':
      icon = <BookOpen size={12} />;
      title = `Lien status synced from merchant registry — ${event.to}`;
      detail = <span style={{ fontSize: 11, color: P.officer600 }}>"{event.merchantName}"'s registry entry changed to {event.to}, so this case updated to match (was {event.from || 'not set'}).</span>;
      break;
    case 'attached_update':
      icon = <GitMerge size={12} />;
      title = `Update attached${event.filenames?.length ? `: ${event.filenames.join(', ')}` : ''}`;
      detail = event.changes && event.changes.length > 0
        ? <FieldChangesList changes={event.changes} />
        : <span style={{ fontSize: 11, color: P.officer400 }}>No field changes from this file.</span>;
      break;
    case 'manual_attach':
      icon = <Paperclip size={12} />;
      title = `File attached manually: ${event.filename}`;
      detail = (
        <span style={{ fontSize: 11, color: P.officer600 }}>
          AI check: {event.aiVerdict === 'strong' ? 'strong match' : event.aiVerdict === 'weak' ? `weak match (${event.aiReasons?.join(', ')})` : 'no match — attached anyway'}
        </span>
      );
      break;
    case 'checker_audit':
      icon = <ShieldCheck size={12} />;
      title = `Agent 2 (Checker) audit — ${event.verdict === 'PASSED' ? 'Passed' : event.verdict === 'FAILED_AUDIT' ? 'Failed audit' : 'Flagged warnings'}${event.score != null ? ` (${event.score}/100)` : ''}`;
      detail = event.summary ? <span style={{ fontSize: 11, color: P.officer600 }}>{event.summary}</span> : null;
      break;
    case 'auto_saved':
      icon = <CheckCircle2 size={12} />;
      title = 'Saved automatically — no human click needed';
      detail = <span style={{ fontSize: 11, color: P.officer600 }}>The extraction had a complaint number, passed the Checker cleanly, and didn't match any existing case.</span>;
      break;
    case 'checker_reverify':
      icon = <History size={12} />;
      title = `Agent 2 re-verified this case — ${event.verdict === 'PASSED' ? 'Passed' : event.verdict === 'FAILED_AUDIT' ? 'Failed audit' : 'Flagged warnings'}${event.score != null ? ` (${event.score}/100)` : ''}`;
      detail = (
        <div>
          {event.summary && <div style={{ fontSize: 11, color: P.officer600, marginBottom: event.changes?.length > 0 ? 4 : 0 }}>{event.summary}</div>}
          {event.changes?.length > 0 && <FieldChangesList changes={event.changes} />}
        </div>
      );
      break;
    case 'approval_override':
      icon = <Edit3 size={12} />;
      title = `Human reviewer set approval to "${event.to}"`;
      detail = event.note ? <span style={{ fontSize: 11, color: P.officer600 }}>{event.note}</span> : null;
      break;
    case 'case_merged_in':
      icon = <GitMerge size={12} />;
      title = `Case ${event.mergedComplaintNo || event.mergedCaseId} merged into this one`;
      detail = (
        <div>
          {event.filenames?.length > 0 && (
            <div style={{ fontSize: 11, color: P.officer600, marginBottom: event.changes?.length > 0 ? 4 : 0 }}>
              Files added: {event.filenames.join(', ')}
            </div>
          )}
          {event.changes?.length > 0 && <FieldChangesList changes={event.changes} />}
        </div>
      );
      break;
    case 'case_archived':
      icon = <ArchiveIcon size={12} />;
      title = 'Case archived';
      detail = null;
      break;
    case 'case_unarchived':
      icon = <ArchiveRestore size={12} />;
      title = 'Case unarchived — back in active views';
      detail = null;
      break;
    default:
      icon = <Info size={12} />;
      title = event.type;
      detail = null;
  }
  return (
    <div style={{ position: 'relative', paddingBottom: 12 }}>
      <div style={{ position: 'absolute', left: -20, top: 2, width: 14, height: 14, borderRadius: 7, background: P.paper, border: `1px solid ${P.officer200}`, display: 'flex', alignItems: 'center', justifyContent: 'center', color: P.officer600 }}>
        {icon}
      </div>
      <div style={{ fontSize: 12, color: P.officer900, fontWeight: 500 }}>{title}</div>
      <div style={{ fontSize: 10, color: P.officer400, fontFamily: MONO, marginTop: 1 }}>{formatDate(event.at)}</div>
      {detail && <div style={{ marginTop: 4, fontSize: 12, color: P.officer700 }}>{detail}</div>}
    </div>
  );
}

function FieldChangesList({ changes }) {
  return (
    <div className="space-y-1">
      {changes.map((c, i) => (
        <div key={i} style={{ fontSize: 11, display: 'flex', gap: 6, flexWrap: 'wrap', alignItems: 'center' }}>
          <span style={{ color: P.officer600, minWidth: 90 }}>{FIELD_LABELS[c.field] || c.field}:</span>
          <span style={{ fontFamily: MONO, color: P.danger, textDecoration: 'line-through' }}>{formatValue(c.field, c.from)}</span>
          <ArrowRight size={10} style={{ color: P.officer400 }} />
          <span style={{ fontFamily: MONO, color: '#065F46' }}>{formatValue(c.field, c.to)}</span>
        </div>
      ))}
    </div>
  );
}

// ============================================================================
// Modals
// ============================================================================

function BatchReviewModal({ data, onCommit, onCancel }) {
  const { clusters, ungrouped, results, clusterLinks = [] } = data;

  // Per-cluster action state — default: merge
  const [clusterActions, setClusterActions] = useState(() => {
    const m = new Map();
    clusters.forEach((_, i) => m.set(i, 'merge'));
    return m;
  });

  // Per-ungrouped decision — default: alone
  const [ungroupedActions, setUngroupedActions] = useState(() => {
    const m = new Map();
    ungrouped.forEach((ui) => m.set(ui, 'alone'));
    return m;
  });

  function setClusterAction(ci, action) {
    setClusterActions((prev) => { const m = new Map(prev); m.set(ci, action); return m; });
  }
  function setUngroupedAction(ui, action) {
    setUngroupedActions((prev) => { const m = new Map(prev); m.set(ui, action); return m; });
  }

  // Calculate save counts for the button label
  const { caseCount, archiveCount } = useMemo(() => {
    let n = 0, a = 0;
    clusters.forEach((cluster, ci) => {
      const action = clusterActions.get(ci);
      if (action === 'merge') n += 1;
      else n += cluster.indices.length;
    });
    for (const ui of ungrouped) {
      const dec = ungroupedActions.get(ui);
      if (dec === 'alone') n += 1;
      else if (dec === 'archive') a += 1;
      // attached to cluster — already counted in cluster's merge/split
    }
    return { caseCount: n, archiveCount: a };
  }, [clusterActions, ungroupedActions, clusters, ungrouped]);

  // Split clusters into singletons (individual cases) and groups (multi-file)
  const { singletons, groups } = useMemo(() => {
    const s = [], g = [];
    clusters.forEach((cluster, ci) => {
      if (cluster.indices.length === 1) s.push({ cluster, ci });
      else g.push({ cluster, ci });
    });
    return { singletons: s, groups: g };
  }, [clusters]);

  function commit() {
    onCommit({ clusterActions, ungroupedActions });
  }

  return (
    <div className="ct-overlay" onClick={onCancel}>
      <div className="ct-modal" onClick={(e) => e.stopPropagation()} style={{ maxWidth: 800, borderRadius: 12 }}>
        {/* Header — dark icon block + title/subtitle */}
        <div style={{ padding: '22px 28px', borderBottom: `0.5px solid ${P.subtle}`, display: 'flex', alignItems: 'center', gap: 16 }}>
          <div style={{
            width: 44, height: 44, borderRadius: 9,
            background: P.officer900, color: '#fff',
            display: 'flex', alignItems: 'center', justifyContent: 'center', flexShrink: 0,
          }}>
            <GitMerge size={20} />
          </div>
          <div>
            <div style={{ fontSize: 16, fontWeight: 600, color: P.officer900, letterSpacing: '-0.015em' }}>
              Batch upload review — {results.length} files
            </div>
            <div style={{ fontSize: 12, color: P.officer600, marginTop: 3 }}>
              AI categorized {clusters.length} group{clusters.length === 1 ? '' : 's'}. Review the proposed structure below.
            </div>
          </div>
        </div>

        <div style={{ padding: '20px 28px', display: 'flex', flexDirection: 'column', gap: 20, maxHeight: '65vh', overflow: 'auto', background: '#FCFCFC' }}>
          {/* Individual cases (single-file clusters) */}
          {singletons.length > 0 && (
            <div>
              <SectionLabel icon={Zap} color={P.alert}>Individual cases detected</SectionLabel>
              <div style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>
                {singletons.map(({ cluster, ci }) => (
                  <ClusterCard
                    key={ci}
                    cluster={cluster}
                    results={results}
                    action={clusterActions.get(ci)}
                    onAction={(a) => setClusterAction(ci, a)}
                  />
                ))}
              </div>
            </div>
          )}

          {/* Logical groupings (multi-file clusters) */}
          {groups.length > 0 && (
            <div>
              <SectionLabel icon={GitMerge} color="#1E40AF">
                Logical groupings ({groups.reduce((s, g) => s + g.cluster.indices.length, 0)} files)
              </SectionLabel>
              <div style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>
                {groups.map(({ cluster, ci }) => (
                  <ClusterCard
                    key={ci}
                    cluster={cluster}
                    results={results}
                    action={clusterActions.get(ci)}
                    onAction={(a) => setClusterAction(ci, a)}
                  />
                ))}
              </div>
            </div>
          )}

          {/* Cross-case links — different cases sharing suspect infrastructure */}
          {clusterLinks.length > 0 && (
            <div style={{ background: '#FEF3C7', border: `0.5px solid ${P.warn}44`, borderRadius: 8, padding: '14px 16px' }}>
              <SectionLabel icon={AlertTriangle} color={P.warn}>
                Linked cases detected ({clusterLinks.length})
              </SectionLabel>
              <div style={{ fontSize: 11, color: P.officer700, marginBottom: 10, lineHeight: 1.5 }}>
                These groups will be saved as <b>separate cases</b>, but they share suspect infrastructure — likely part of the same fraud network. Each linked case will show the other on its detail page.
              </div>
              <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
                {clusterLinks.map((link, i) => {
                  const fromLabel = clusters[link.from].sharedValue || `Group ${link.from + 1}`;
                  const toLabel = clusters[link.to].sharedValue || `Group ${link.to + 1}`;
                  return (
                    <div key={i} style={{ fontSize: 11, color: P.officer700, display: 'flex', alignItems: 'center', gap: 6, flexWrap: 'wrap' }}>
                      <span style={{ fontFamily: MONO, color: P.officer900, fontWeight: 500 }}>{fromLabel}</span>
                      <ArrowRight size={10} style={{ color: P.warn }} />
                      <span style={{ fontFamily: MONO, color: P.officer900, fontWeight: 500 }}>{toLabel}</span>
                      <span style={{ color: P.officer600 }}>· share</span>
                      {link.reasons.map((r, ri) => (
                        <span key={ri} style={{
                          fontSize: 9, textTransform: 'uppercase', letterSpacing: '0.12em',
                          padding: '2px 7px', background: '#FDE68A', color: '#78350F',
                          borderRadius: 3, fontFamily: MONO,
                        }}>
                          {FIELD_LABELS[r.key]} {String(r.value).slice(0, 16)}
                        </span>
                      ))}
                    </div>
                  );
                })}
              </div>
            </div>
          )}

          {/* Unidentified assets */}
          {ungrouped.length > 0 && (
            <div>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 8 }}>
                <SectionLabel icon={Info} color={P.officer600} inline>Unidentified assets ({ungrouped.length})</SectionLabel>
                <span style={{ fontSize: 11, color: P.officer400 }}>Requires manual action</span>
              </div>
              <div style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
                {ungrouped.map((ui) => (
                  <UngroupedCard
                    key={ui}
                    result={results[ui]}
                    clusters={clusters}
                    results={results}
                    action={ungroupedActions.get(ui)}
                    onAction={(a) => setUngroupedAction(ui, a)}
                  />
                ))}
              </div>
            </div>
          )}
        </div>

        {/* Footer bar — matches reference */}
        <div style={{ padding: '18px 28px', borderTop: `0.5px solid ${P.subtle}`, display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
          <button
            onClick={onCancel}
            style={{ fontSize: 12, color: P.officer600, display: 'flex', alignItems: 'center', gap: 5, letterSpacing: '0.02em' }}
          >
            <X size={12} /> Cancel upload
          </button>
          <div style={{ textAlign: 'center', flex: 1 }}>
            <div style={{ fontSize: 9, letterSpacing: '0.2em', textTransform: 'uppercase', color: P.officer400, fontWeight: 500 }}>Queue status</div>
            <div style={{ fontSize: 13, color: P.officer900, fontWeight: 500, marginTop: 3 }}>
              {caseCount > 0 && <>{caseCount} case{caseCount === 1 ? '' : 's'} to review</>}
              {caseCount > 0 && archiveCount > 0 && ' · '}
              {archiveCount > 0 && <>{archiveCount} to archive</>}
              {caseCount === 0 && archiveCount === 0 && 'Nothing selected'}
            </div>
          </div>
          <button
            onClick={commit}
            disabled={caseCount + archiveCount === 0}
            style={{
              padding: '11px 22px', fontSize: 12, fontWeight: 500,
              background: P.officer900, color: '#fff', borderRadius: 8,
              letterSpacing: '0.05em', textTransform: 'uppercase',
              opacity: (caseCount + archiveCount) === 0 ? 0.4 : 1,
              display: 'flex', alignItems: 'center', gap: 6,
            }}
          >
            Continue to next
          </button>
        </div>
      </div>
    </div>
  );
}

function SectionLabel({ icon: Icon, color, children, inline }) {
  return (
    <div style={{
      fontSize: 10, letterSpacing: '0.18em', textTransform: 'uppercase',
      color, fontWeight: 500, display: 'flex', alignItems: 'center', gap: 6,
      marginBottom: inline ? 0 : 10,
    }}>
      <Icon size={12} /> {children}
    </div>
  );
}

function ClusterCard({ cluster, results, action, onAction }) {
  const isSingle = cluster.indices.length === 1;
  const singleFields = isSingle ? results[cluster.indices[0]].fields : null;

  return (
    <div style={{
      border: `0.5px solid ${P.subtle}`,
      borderRadius: 10, background: '#fff', overflow: 'hidden',
    }}>
      {/* Header — shared identifier or single case ID */}
      {isSingle ? (
        <div style={{
          padding: '10px 16px', background: '#FEF9F2',
          display: 'flex', alignItems: 'center', justifyContent: 'space-between',
          borderBottom: `0.5px solid ${P.subtle}`,
        }}>
          <div style={{ fontSize: 12, color: P.officer900 }}>
            <span style={{ color: P.officer600 }}>Complaint ID: </span>
            <span style={{ fontFamily: MONO, fontWeight: 500 }}>{singleFields.complaint_no || singleFields.utr || singleFields.account_no || '—'}</span>
          </div>
          <span style={{
            padding: '3px 10px', background: '#D1FAE5', color: '#065F46',
            fontSize: 9, letterSpacing: '0.15em', textTransform: 'uppercase', fontWeight: 500, borderRadius: 4,
          }}>Ready to save</span>
        </div>
      ) : (
        <div style={{
          padding: '10px 16px', background: '#F0F5FA',
          display: 'flex', alignItems: 'center', gap: 8,
          borderBottom: `0.5px solid ${P.subtle}`,
        }}>
          <span style={{ fontSize: 12, color: P.officer900 }}>
            <span style={{ color: P.officer600 }}>{cluster.sharedKey ? `Shared ${FIELD_LABELS[cluster.sharedKey]}: ` : 'Grouped: '}</span>
            <span style={{ fontFamily: MONO, fontWeight: 500 }}>{cluster.sharedValue || '(transitive)'}</span>
          </span>
        </div>
      )}

      {/* Files list */}
      <div>
        {cluster.indices.map((i, idx) => {
          const r = results[i];
          const isLast = idx === cluster.indices.length - 1;
          return (
            <div key={i} style={{
              padding: '14px 16px', display: 'flex', alignItems: 'flex-start', gap: 12,
              borderBottom: isLast ? 'none' : `0.5px solid ${P.subtle}`,
            }}>
              <div style={{
                width: 34, height: 34, borderRadius: 6, background: P.officer50,
                display: 'flex', alignItems: 'center', justifyContent: 'center', flexShrink: 0,
              }}>
                <FileText size={15} style={{ color: P.officer600 }} />
              </div>
              <div style={{ flex: 1, minWidth: 0 }}>
                <div style={{ fontSize: 13, color: P.officer900, fontFamily: MONO, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
                  {r.file.name}
                </div>
                <div style={{ marginTop: 4 }}>
                  <DocumentTypeBadge type={r.file.document_type} reason={r.file.document_type_reason} size="small" />
                </div>
              </div>
              <div style={{ display: 'flex', gap: 24, flexShrink: 0, alignItems: 'center' }}>
                {r.fields.utr && <FieldColumn label="UTR" value={r.fields.utr} />}
                {r.fields.account_no && <FieldColumn label="A/C Number" value={r.fields.account_no} />}
                {r.fields.amount != null && <FieldColumn label="Value" value={`₹${Number(r.fields.amount).toLocaleString('en-IN')}`} accent />}
                <ViewFileButton hash={r.file.hash} size="small" />
              </div>
            </div>
          );
        })}
      </div>

      {/* Actions row for multi-file only */}
      {!isSingle && (
        <div style={{ padding: '12px 16px', borderTop: `0.5px solid ${P.subtle}`, display: 'flex', gap: 8, background: '#FCFCFC' }}>
          <PrimaryButton on={action === 'merge'} onClick={() => onAction('merge')}>Merge as one case</PrimaryButton>
          <SecondaryButton on={action === 'split'} onClick={() => onAction('split')}>
            Split into {cluster.indices.length} separate cases
          </SecondaryButton>
        </div>
      )}
    </div>
  );
}

function FieldColumn({ label, value, accent }) {
  return (
    <div>
      <div style={{ fontSize: 9, letterSpacing: '0.14em', textTransform: 'uppercase', color: P.officer400, fontWeight: 500 }}>{label}</div>
      <div style={{ fontSize: 12, color: accent ? '#1E40AF' : P.officer900, fontFamily: MONO, marginTop: 3 }}>{value}</div>
    </div>
  );
}

function PrimaryButton({ on, onClick, children }) {
  return (
    <button
      onClick={onClick}
      style={{
        padding: '9px 18px', fontSize: 11, fontWeight: 500,
        background: on ? P.officer900 : '#fff',
        color: on ? '#fff' : P.officer700,
        border: `0.5px solid ${on ? P.officer900 : P.officer200}`,
        borderRadius: 6, letterSpacing: '0.05em', textTransform: 'uppercase',
      }}
    >{children}</button>
  );
}

function SecondaryButton({ on, onClick, children }) {
  return (
    <button
      onClick={onClick}
      style={{
        padding: '9px 18px', fontSize: 11, fontWeight: 500,
        background: on ? P.officer100 : '#fff',
        color: on ? P.officer900 : P.officer600,
        border: `0.5px solid ${on ? P.officer400 : P.officer200}`,
        borderRadius: 6, letterSpacing: '0.05em', textTransform: 'uppercase',
      }}
    >{children}</button>
  );
}

function UngroupedCard({ result, clusters, results, action, onAction }) {
  const attachedTo = typeof action === 'object' ? action.attachToClusterIndex : null;

  return (
    <div style={{
      border: `1px dashed ${P.officer200}`, borderRadius: 8,
      padding: '14px 16px', background: '#fff',
      display: 'flex', alignItems: 'center', gap: 14,
    }}>
      <div style={{
        width: 34, height: 34, borderRadius: 6, background: P.officer50,
        display: 'flex', alignItems: 'center', justifyContent: 'center', flexShrink: 0,
      }}>
        <FileText size={15} style={{ color: P.officer400 }} />
      </div>
      <div style={{ flex: 1, minWidth: 0 }}>
        <div style={{ fontSize: 13, color: P.officer900, fontWeight: 500, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
          {result.file.name}
        </div>
        <div style={{ display: 'flex', alignItems: 'center', gap: 6, marginTop: 4 }}>
          <DocumentTypeBadge type={result.file.document_type} reason={result.file.document_type_reason} size="small" />
          <span style={{ fontSize: 9, letterSpacing: '0.1em', textTransform: 'uppercase', color: P.officer400 }}>
            No complaint no / UTR / account found
          </span>
        </div>
      </div>
      <div style={{ display: 'flex', gap: 4, flexWrap: 'wrap', flexShrink: 0, alignItems: 'center' }}>
        <ViewFileButton hash={result.file.hash} size="small" />
        <div style={{ width: 1, height: 20, background: P.subtle, margin: '0 2px' }} />
        <SmallActionButton on={action === 'alone'} onClick={() => onAction('alone')}>Save alone</SmallActionButton>
        <SmallActionButton on={action === 'archive'} onClick={() => onAction('archive')}>Archive</SmallActionButton>
        <div style={{ width: 1, height: 20, background: P.subtle, margin: '0 4px' }} />
        {clusters
          .filter((c) => c.indices.length > 0)
          .slice(0, 2)
          .map((c, ci) => (
            <SmallActionButton
              key={ci} highlight
              on={attachedTo === ci}
              onClick={() => onAction({ attachToClusterIndex: ci })}
            >
              Attach to {c.sharedValue ? `${String(c.sharedValue).slice(0, 8)}…` : `group ${ci + 1}`}
            </SmallActionButton>
          ))}
        <SmallActionButton on={action === 'discard'} onClick={() => onAction('discard')} danger>Discard</SmallActionButton>
      </div>
    </div>
  );
}

function SmallActionButton({ on, onClick, children, highlight, danger }) {
  let color = P.officer700, bg = 'transparent', border = 'transparent';
  if (on) {
    if (danger) { color = P.danger; bg = '#FEE2E2'; border = P.danger + '55'; }
    else if (highlight) { color = '#1E40AF'; bg = '#DBEAFE'; border = '#93C5FD'; }
    else { color = P.officer900; bg = P.officer100; border = P.officer400; }
  } else if (highlight) {
    color = '#1E40AF'; bg = '#EFF6FF'; border = '#DBEAFE';
  }
  return (
    <button
      onClick={onClick}
      style={{
        padding: '6px 12px', fontSize: 10, fontWeight: 500,
        background: bg, color, border: `0.5px solid ${border}`,
        borderRadius: 5, letterSpacing: '0.06em', textTransform: 'uppercase',
      }}
    >{children}</button>
  );
}

function MiniKV({ label, value }) {
  return (
    <span style={{ fontSize: 10, fontFamily: MONO }}>
      <span style={{ color: P.officer400, marginRight: 3 }}>{label}</span>
      <span style={{ color: P.officer700 }}>{value}</span>
    </span>
  );
}

function DuplicateModal({ data, onAttach, onSaveAsNew, onCancel }) {
  const { strong = [], linked = [], weak = [], pending } = data;
  const isStrong = strong.length > 0;
  const isLinked = !isStrong && linked.length > 0;

  let mode, title, subtitle, color, bg;
  if (isStrong) {
    mode = 'strong';
    title = 'Looks like a duplicate';
    subtitle = `Found ${strong.length} case${strong.length > 1 ? 's' : ''} with matching identifiers.`;
    color = P.danger; bg = '#FEE2E2';
  } else if (isLinked) {
    mode = 'linked';
    title = 'Linked to existing case(s)';
    subtitle = `${linked.length} existing case${linked.length > 1 ? 's share' : ' shares'} suspect infrastructure with this one — likely part of the same fraud network. This is a SEPARATE case; save as new so both stay tracked.`;
    color = P.warn; bg = '#FEF3C7';
  } else {
    mode = 'weak';
    title = 'Might be related to an existing case';
    subtitle = `Found ${weak.length} case${weak.length > 1 ? 's' : ''} with overlapping details — worth a look.`;
    color = P.warn; bg = '#FEF3C7';
  }
  const candidates = isStrong ? strong : isLinked ? linked : weak;

  return (
    <div className="ct-overlay" onClick={onCancel}>
      <div className="ct-modal" onClick={(e) => e.stopPropagation()} style={{ maxWidth: 640, borderRadius: 12 }}>
        <div style={{ padding: '22px 28px', borderBottom: `0.5px solid ${P.subtle}`, display: 'flex', gap: 16, alignItems: 'flex-start' }}>
          <div style={{
            width: 44, height: 44, borderRadius: 9,
            background: mode === 'strong' ? '#FEE2E2' : mode === 'linked' ? '#FEF3C7' : P.officer50,
            color, flexShrink: 0,
            display: 'flex', alignItems: 'center', justifyContent: 'center',
          }}>
            {mode === 'linked' ? <GitMerge size={20} /> : <AlertTriangle size={20} />}
          </div>
          <div>
            <div style={{ fontSize: 16, fontWeight: 600, color: P.officer900, letterSpacing: '-0.015em' }}>{title}</div>
            <div style={{ marginTop: 4, fontSize: 12, color: P.officer600, lineHeight: 1.55 }}>{subtitle}</div>
          </div>
        </div>
        <div style={{ padding: '18px 28px', background: '#FCFCFC', maxHeight: '60vh', overflow: 'auto' }}>
          <div className="space-y-2" style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
            {candidates.map(({ record: r, reasons }) => (
              <div key={r.id} style={{ border: `0.5px solid ${P.subtle}`, borderRadius: 8, padding: 12, background: '#fff' }}>
                <div className="flex items-baseline justify-between" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start' }}>
                  <div>
                    <span style={{ fontFamily: MONO, fontSize: 12, color: P.officer900, fontWeight: 500 }}>{r.complaint_no || r.id}</span>
                    <span style={{ fontFamily: MONO, fontSize: 10, color: P.officer400, marginLeft: 8 }}>{r.complaint_date || '—'}</span>
                  </div>
                  {mode !== 'linked' && (
                    <button
                      onClick={() => onAttach(r.id)}
                      style={{ fontSize: 10, padding: '5px 12px', background: P.officer900, color: '#fff', borderRadius: 5, display: 'flex', alignItems: 'center', gap: 4, letterSpacing: '0.05em', textTransform: 'uppercase', fontWeight: 500 }}
                    >
                      <GitMerge size={10} /> Attach as update
                    </button>
                  )}
                </div>
                <div style={{ fontSize: 11, color: P.officer600, marginTop: 4 }}>
                  {r.category || '—'} · {[r.city, r.state].filter(Boolean).join(', ') || '—'}
                  {r.amount != null && <> · ₹{r.amount.toLocaleString('en-IN')}</>}
                </div>
                {(r.files || []).length > 0 && (
                  <div style={{ marginTop: 8, display: 'flex', flexDirection: 'column', gap: 4 }}>
                    {r.files.map((f, i) => (
                      <div key={i} style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                        <Paperclip size={10} style={{ color: P.officer400, flexShrink: 0 }} />
                        <span
                          style={{ fontSize: 10, fontFamily: MONO, color: P.officer600, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', flex: 1 }}
                          title={f.original_name && f.original_name !== f.name ? `Originally uploaded as: ${f.original_name}` : undefined}
                        >{f.name}</span>
                        <ViewFileButton hash={f.hash} size="small" />
                      </div>
                    ))}
                  </div>
                )}
                <div style={{ marginTop: 8, display: 'flex', gap: 6, flexWrap: 'wrap' }}>
                  {reasons.map((rz, i) => (
                    <span key={i} style={{ fontSize: 9, textTransform: 'uppercase', letterSpacing: '0.1em', padding: '2px 8px', borderRadius: 3, background: bg, color: mode === 'strong' ? '#991B1B' : '#78350F', fontFamily: MONO }}>
                      {rz}
                    </span>
                  ))}
                </div>
              </div>
            ))}
          </div>
        </div>
        <div style={{ padding: '16px 28px', borderTop: `0.5px solid ${P.subtle}`, display: 'flex', justifyContent: 'flex-end', gap: 8 }}>
          <button onClick={onCancel} style={{ padding: '8px 14px', fontSize: 12, color: P.officer700, letterSpacing: '0.02em' }}>Cancel</button>
          <button onClick={onSaveAsNew} style={{
            padding: '10px 20px', fontSize: 12, fontWeight: 500,
            background: mode === 'linked' ? P.officer900 : '#fff',
            color: mode === 'linked' ? '#fff' : (mode === 'strong' ? P.danger : P.officer800),
            border: `0.5px solid ${mode === 'linked' ? P.officer900 : mode === 'strong' ? P.danger + '55' : P.officer200}`,
            borderRadius: 6, letterSpacing: '0.05em', textTransform: 'uppercase',
          }}>
            {mode === 'linked' ? 'Save as new (auto-linked)' : 'Save as new anyway'}
          </button>
        </div>
      </div>
    </div>
  );
}

function EditConfirmModal({ data, onCancel }) {
  const { changes, hasCrucial, onConfirm } = data;
  const [clickedOnce, setClickedOnce] = useState(false);

  async function handleConfirm() {
    if (hasCrucial && !clickedOnce) {
      setClickedOnce(true);
      return;
    }
    await onConfirm();
  }

  return (
    <div className="ct-overlay" onClick={onCancel}>
      <div className="ct-modal" onClick={(e) => e.stopPropagation()}>
        <div style={{ padding: '16px 20px', borderBottom: `0.5px solid ${P.subtle}` }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: 8, color: hasCrucial ? P.danger : P.officer800, fontSize: 13, fontWeight: 500 }}>
            {hasCrucial ? <Zap size={16} /> : <Edit3 size={16} />}
            {hasCrucial ? 'Crucial fields are being changed' : `Confirm ${changes.length} change${changes.length === 1 ? '' : 's'}`}
          </div>
          {hasCrucial && (
            <div style={{ marginTop: 4, fontSize: 12, color: P.officer600 }}>
              This edit touches identifiers (complaint no / UTR / account / payment ID) or a dramatic value change. Extra care needed.
            </div>
          )}
        </div>
        <div style={{ padding: 16 }}>
          <FieldChangesList changes={changes.map((c) => ({ ...c, crucial: isCrucialChange(c) }))} />
          {hasCrucial && (
            <div style={{ marginTop: 12, padding: 8, background: '#FEF2F2', border: `0.5px solid ${P.danger}33`, fontSize: 11, color: P.danger, borderRadius: 2 }}>
              <AlertTriangle size={11} style={{ display: 'inline', verticalAlign: -1, marginRight: 4 }} />
              Crucial change — button needs two clicks.
            </div>
          )}
        </div>
        <div style={{ padding: '12px 16px', borderTop: `0.5px solid ${P.subtle}`, display: 'flex', justifyContent: 'flex-end', gap: 8 }}>
          <button onClick={onCancel} style={{ padding: '6px 12px', fontSize: 13, color: P.officer700 }}>Cancel</button>
          <button
            onClick={handleConfirm}
            style={{
              padding: '8px 14px', fontSize: 13,
              background: hasCrucial && clickedOnce ? P.danger : hasCrucial ? P.warn : P.officer800,
              color: '#fff', borderRadius: 2,
            }}
          >
            {hasCrucial
              ? (clickedOnce ? 'Yes, really save' : 'Continue')
              : 'Save'}
          </button>
        </div>
      </div>
    </div>
  );
}

/**
 * Shown when a file being attached has a DIFFERENT complaint number than the
 * case it's being attached to. This is a categorically different situation
 * from an ordinary field conflict — it means the file almost certainly
 * belongs to a separate case, even if other details (account, city) overlap.
 * Defaults toward the safe choice: save as its own case.
 */
/**
 * Merge an entire saved case into another saved case — for when a case was
 * saved standalone (e.g. an evidence file with no UTR/complaint number) but
 * turns out to belong to an existing case. Handles field conflicts and
 * duplicate-file detection the same way as attaching a single file, but
 * across the whole source case's fields and files at once. The source case
 * is deleted once its data/files have moved onto the target.
 */
/**
 * Full detail view for a single archived (orphan) file — opened by clicking
 * a row in the Archive page. Lets you view the actual document, add a
 * remark/note for context, and choose what happens to it next: attach it
 * onto an existing case, promote it into a brand new case, or delete it.
 */
function ArchiveItemModal({ item, onClose, onDelete, onPromote, onAttachToExisting, onUpdateNotes }) {
  const [notes, setNotes] = useState(item.notes || '');
  const [savedNotes, setSavedNotes] = useState(item.notes || '');
  const fields = item.fields || {};
  const fieldEntries = EXTRACTED_FIELDS
    .map((k) => [k, fields[k]])
    .filter(([, v]) => v != null && v !== '');

  function saveNotes() {
    if (notes !== savedNotes) {
      onUpdateNotes(notes);
      setSavedNotes(notes);
    }
  }

  return (
    <div className="ct-overlay" onClick={onClose}>
      <div className="ct-modal" onClick={(e) => e.stopPropagation()} style={{ maxWidth: 640 }}>
        <div style={{ padding: '16px 20px', borderBottom: `0.5px solid ${P.subtle}`, display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', gap: 12 }}>
          <div style={{ minWidth: 0 }}>
            <div style={{ fontSize: 10, letterSpacing: '0.18em', textTransform: 'uppercase', color: P.officer600, fontWeight: 500, marginBottom: 4 }}>Archived file</div>
            <div style={{ fontSize: 13, fontFamily: MONO, color: P.officer900, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{item.filename}</div>
            <div style={{ display: 'flex', alignItems: 'center', gap: 8, marginTop: 6, flexWrap: 'wrap' }}>
              <DocumentTypeBadge type={item.document_type} reason={item.document_type_reason} size="small" />
              <span style={{ fontSize: 10, color: P.officer400 }}>Archived {formatDate(item.archived_at)}</span>
            </div>
          </div>
          <button onClick={onClose} style={{ color: P.officer600, flexShrink: 0 }}><X size={16} /></button>
        </div>

        <div style={{ padding: '16px 20px', maxHeight: '55vh', overflow: 'auto' }}>
          <div style={{ marginBottom: 16 }}>
            <ViewFileButton hash={item.hash} />
          </div>

          {fieldEntries.length > 0 ? (
            <div>
              <div style={{ fontSize: 9, letterSpacing: '0.14em', textTransform: 'uppercase', color: P.officer600, fontWeight: 500, marginBottom: 8 }}>Extracted fields</div>
              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 10, marginBottom: 16 }}>
                {fieldEntries.map(([k, v]) => (
                  <div key={k}>
                    <div style={{ fontSize: 9, letterSpacing: '0.1em', textTransform: 'uppercase', color: P.officer400 }}>{FIELD_LABELS[k] || k}</div>
                    <div style={{ fontSize: 12, color: P.officer900, fontFamily: ['utr', 'account_no', 'payment_id', 'complaint_no', 'mobile_number'].includes(k) ? MONO : 'inherit' }}>
                      {formatValue(k, v)}
                    </div>
                  </div>
                ))}
              </div>
            </div>
          ) : (
            <div style={{ fontSize: 12, color: P.officer400, marginBottom: 16 }}>No fields were extracted from this file.</div>
          )}

          <div>
            <label style={{ display: 'block', fontSize: 9, letterSpacing: '0.14em', textTransform: 'uppercase', color: P.officer600, marginBottom: 6 }}>Remarks</label>
            <textarea
              value={notes}
              onChange={(e) => setNotes(e.target.value)}
              onBlur={saveNotes}
              rows={3}
              placeholder="Add a note about this file — why it's parked here, what to check before filing it, etc."
              style={{ width: '100%', border: `0.5px solid ${P.officer200}`, borderRadius: 6, padding: 10, fontSize: 13, outline: 'none', fontFamily: 'inherit' }}
            />
          </div>
        </div>

        <div style={{ padding: '14px 20px', borderTop: `0.5px solid ${P.subtle}`, display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
          <button onClick={onDelete} style={{ fontSize: 12, color: P.danger, display: 'flex', alignItems: 'center', gap: 5 }}>
            <Trash2 size={12} /> Delete
          </button>
          <div style={{ display: 'flex', gap: 8 }}>
            <button onClick={onClose} style={{ fontSize: 12, color: P.officer700, padding: '8px 12px' }}>Close</button>
            <button
              onClick={onAttachToExisting}
              style={{ fontSize: 12, fontWeight: 500, color: P.officer800, border: `0.5px solid ${P.officer200}`, borderRadius: 6, padding: '8px 14px', display: 'flex', alignItems: 'center', gap: 6 }}
            >
              <GitMerge size={13} /> Attach to existing case
            </button>
            <button
              onClick={onPromote}
              style={{ fontSize: 12, fontWeight: 500, background: P.officer900, color: '#fff', borderRadius: 6, padding: '8px 16px', display: 'flex', alignItems: 'center', gap: 6 }}
            >
              <ArrowRight size={13} /> Move to master data
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}

function CaseMergeModal({ data, onConfirm, onCancel }) {
  const { source, target, conflicts, dupFiles, mismatch } = data;

  const [resolutions, setResolutions] = useState(() => {
    const m = new Map();
    conflicts.forEach((c) => m.set(c.field, 'keep'));
    return m;
  });
  const [fileDecisions, setFileDecisions] = useState(() => {
    const m = new Map();
    dupFiles.forEach((d) => m.set(d.newFile.hash, 'both'));
    return m;
  });
  const [ackMismatch, setAckMismatch] = useState(false);
  const [busy, setBusy] = useState(false);

  function setRes(field, val) {
    setResolutions((prev) => { const m = new Map(prev); m.set(field, val); return m; });
  }
  function setFileDec(hash, val) {
    setFileDecisions((prev) => { const m = new Map(prev); m.set(hash, val); return m; });
  }

  async function commit() {
    setBusy(true);
    await onConfirm(resolutions, fileDecisions);
  }

  const blocked = !!mismatch && !ackMismatch;

  return (
    <div className="ct-overlay" onClick={busy ? undefined : onCancel}>
      <div className="ct-modal" onClick={(e) => e.stopPropagation()} style={{ maxWidth: 720, borderRadius: 12 }}>
        <div style={{ padding: '22px 28px', borderBottom: `0.5px solid ${P.subtle}`, display: 'flex', alignItems: 'center', gap: 16 }}>
          <div style={{
            width: 44, height: 44, borderRadius: 9, background: P.officer900, color: '#fff',
            display: 'flex', alignItems: 'center', justifyContent: 'center', flexShrink: 0,
          }}>
            <GitMerge size={20} />
          </div>
          <div>
            <div style={{ fontSize: 16, fontWeight: 600, color: P.officer900, letterSpacing: '-0.015em' }}>
              Merge into {target.complaint_no || target.id}
            </div>
            <div style={{ fontSize: 12, color: P.officer600, marginTop: 3 }}>
              {(source.files || []).length} file{(source.files || []).length === 1 ? '' : 's'} from {source.complaint_no || source.id} will move onto this case, and {source.complaint_no || source.id} will be deleted.
            </div>
          </div>
        </div>

        <div style={{ padding: '20px 28px', display: 'flex', flexDirection: 'column', gap: 20, maxHeight: '60vh', overflow: 'auto', background: '#FCFCFC' }}>
          {mismatch && (
            <div style={{ padding: '14px 16px', background: '#FEE2E2', border: '0.5px solid #FECACA', borderRadius: 8 }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: 8, color: P.danger, fontSize: 13, fontWeight: 500, marginBottom: 6 }}>
                <AlertTriangle size={15} /> These have different complaint numbers
              </div>
              <div style={{ fontSize: 12, color: '#7F1D1D', lineHeight: 1.5, marginBottom: 10 }}>
                <span style={{ fontFamily: MONO }}>{mismatch.existingComplaintNo}</span> (target) vs{' '}
                <span style={{ fontFamily: MONO }}>{mismatch.newComplaintNo}</span> (being merged in). Merging will combine two different complaint numbers onto one record. Only continue if you're sure this is genuinely the same case — e.g. an evidence file that was mistakenly saved under the wrong complaint number.
              </div>
              <label style={{ display: 'flex', alignItems: 'center', gap: 8, fontSize: 12, color: '#7F1D1D', cursor: 'pointer' }}>
                <input type="checkbox" checked={ackMismatch} onChange={(e) => setAckMismatch(e.target.checked)} />
                I understand — merge anyway
              </label>
            </div>
          )}

          {/* Files moving over */}
          <div>
            <SectionLabel icon={Paperclip} color={P.officer600}>Files moving to this case</SectionLabel>
            <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
              {(source.files || []).map((f, i) => (
                <div key={i} style={{ display: 'flex', alignItems: 'center', gap: 8, padding: '8px 12px', background: '#fff', border: `0.5px solid ${P.subtle}`, borderRadius: 6 }}>
                  <Paperclip size={11} style={{ color: P.officer400, flexShrink: 0 }} />
                  <span style={{ fontSize: 12, fontFamily: MONO, color: P.officer900, flex: 1, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{f.name}</span>
                  <DocumentTypeBadge type={f.document_type} reason={f.document_type_reason} size="small" />
                  <ViewFileButton hash={f.hash} size="small" />
                </div>
              ))}
              {(source.files || []).length === 0 && (
                <div style={{ fontSize: 12, color: P.officer400 }}>No files on the case being merged in.</div>
              )}
            </div>
          </div>

          {dupFiles.length > 0 && (
            <div>
              <SectionLabel icon={AlertTriangle} color={P.warn}>Same file content detected ({dupFiles.length})</SectionLabel>
              <div style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>
                {dupFiles.map((d) => (
                  <DupFileCard key={d.newFile.hash} dup={d} decision={fileDecisions.get(d.newFile.hash)} onDecision={(v) => setFileDec(d.newFile.hash, v)} />
                ))}
              </div>
            </div>
          )}

          {conflicts.length > 0 && (
            <div>
              <SectionLabel icon={Zap} color={P.alert}>Field conflicts ({conflicts.length})</SectionLabel>
              <div style={{ fontSize: 11, color: P.officer600, marginBottom: 10 }}>
                The merged-in case has different values for these fields. Pick what to keep for each — default keeps the target's existing value.
              </div>
              <div style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>
                {conflicts.map((c) => (
                  <ConflictRow key={c.field} conflict={c} decision={resolutions.get(c.field)} onDecision={(v) => setRes(c.field, v)} />
                ))}
              </div>
            </div>
          )}
        </div>

        <div style={{ padding: '16px 28px', borderTop: `0.5px solid ${P.subtle}`, display: 'flex', justifyContent: 'flex-end', gap: 8 }}>
          <button onClick={onCancel} disabled={busy} style={{ padding: '8px 14px', fontSize: 12, color: P.officer700 }}>Cancel</button>
          <button
            onClick={commit}
            disabled={busy || blocked}
            title={blocked ? 'Acknowledge the complaint-number difference above to continue' : undefined}
            style={{
              padding: '10px 20px', fontSize: 12, fontWeight: 500,
              background: blocked ? P.officer200 : P.officer900, color: '#fff', borderRadius: 6,
              letterSpacing: '0.05em', textTransform: 'uppercase',
              opacity: busy ? 0.6 : 1, cursor: blocked ? 'not-allowed' : 'pointer',
            }}
          >
            {busy ? 'Merging…' : 'Merge cases'}
          </button>
        </div>
      </div>
    </div>
  );
}

// ============================================================================
// Version conflict — someone else saved this case while you were editing it.
// ============================================================================
// Shows both versions field by field and lets the user pick per field, rather
// than one side silently winning. Deliberately has no plain "cancel": the
// choice is between keeping your edits or taking theirs, because doing
// nothing would leave this browser holding changes the server has rejected.
function VersionConflictModal({ conflicts, onResolve, onKeepTheirs }) {
  // Cases the other person deleted outright can't be field-merged — they're
  // listed separately so the situation is at least visible.
  const mergeable = conflicts.filter((c) => c.theirs);
  const deleted = conflicts.filter((c) => !c.theirs);

  const [choices, setChoices] = useState(() => {
    const m = new Map();
    for (const c of mergeable) {
      for (const d of diffRecordFields(c.mine, c.theirs)) m.set(`${c.id}::${d.field}`, 'mine');
    }
    return m;
  });
  const [busy, setBusy] = useState(false);

  function choose(id, field, which) {
    setChoices((prev) => { const m = new Map(prev); m.set(`${id}::${field}`, which); return m; });
  }
  function chooseAll(which) {
    setChoices((prev) => { const m = new Map(prev); for (const k of m.keys()) m.set(k, which); return m; });
  }

  async function save() {
    setBusy(true);
    // Start from their version (the one actually stored) and lay the
    // user's chosen fields over it.
    const resolved = mergeable.map((c) => {
      const merged = { ...c.theirs };
      for (const d of diffRecordFields(c.mine, c.theirs)) {
        if (choices.get(`${c.id}::${d.field}`) === 'mine') merged[d.field] = d.mine;
      }
      return merged;
    });
    await onResolve(resolved);
  }

  return (
    <div className="ct-overlay">
      <div className="ct-modal" onClick={(e) => e.stopPropagation()} style={{ maxWidth: 760, borderRadius: 12 }}>
        <div style={{ padding: '22px 28px', borderBottom: `0.5px solid ${P.subtle}`, display: 'flex', alignItems: 'center', gap: 16 }}>
          <div style={{
            width: 44, height: 44, borderRadius: 9, background: P.alert, color: '#fff',
            display: 'flex', alignItems: 'center', justifyContent: 'center', flexShrink: 0,
          }}>
            <AlertTriangle size={20} />
          </div>
          <div>
            <div style={{ fontSize: 16, fontWeight: 600, color: P.officer900, letterSpacing: '-0.015em' }}>
              Someone else changed {conflicts.length === 1 ? 'this case' : `${conflicts.length} cases`}
            </div>
            <div style={{ fontSize: 12, color: P.officer600, marginTop: 3 }}>
              Your changes were not saved, because another person saved first. Choose what to keep for each field.
            </div>
          </div>
        </div>

        <div style={{ padding: '20px 28px', display: 'flex', flexDirection: 'column', gap: 20, maxHeight: '60vh', overflow: 'auto', background: '#FCFCFC' }}>
          {deleted.length > 0 && (
            <div style={{ padding: '14px 16px', background: '#FEE2E2', border: '0.5px solid #FECACA', borderRadius: 8, fontSize: 12, color: '#7F1D1D' }}>
              {deleted.length} case{deleted.length === 1 ? ' was' : 's were'} deleted by someone else while you were editing
              {deleted.length === 1 ? ' it' : ' them'}: {deleted.map((c) => c.mine.complaint_no || c.id).join(', ')}.
              Your changes to {deleted.length === 1 ? 'it' : 'them'} cannot be saved.
            </div>
          )}

          {mergeable.length > 0 && (
            <div style={{ display: 'flex', gap: 6 }}>
              <SmallActionButton on={false} onClick={() => chooseAll('mine')}>Use all mine</SmallActionButton>
              <SmallActionButton on={false} onClick={() => chooseAll('theirs')}>Use all theirs</SmallActionButton>
            </div>
          )}

          {mergeable.map((c) => {
            const diffs = diffRecordFields(c.mine, c.theirs);
            return (
              <div key={c.id}>
                <SectionLabel icon={Zap} color={P.alert}>
                  {c.mine.complaint_no || c.id} — {diffs.length} field{diffs.length === 1 ? '' : 's'} differ
                </SectionLabel>
                <div style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>
                  {diffs.map((d) => (
                    <div key={d.field} style={{ border: `0.5px solid ${P.subtle}`, borderRadius: 8, padding: '14px 16px', background: '#fff' }}>
                      <div style={{ fontSize: 10, letterSpacing: '0.14em', textTransform: 'uppercase', color: P.officer600, fontWeight: 500, marginBottom: 10 }}>
                        {FIELD_LABELS[d.field] || d.field}
                      </div>
                      <div style={{ display: 'flex', gap: 12, marginBottom: 12 }}>
                        <ValueBox label="Yours" value={formatValue(d.field, d.mine)} selected={choices.get(`${c.id}::${d.field}`) === 'mine'} />
                        <ValueBox label="Theirs (saved)" value={formatValue(d.field, d.theirs)} selected={choices.get(`${c.id}::${d.field}`) === 'theirs'} />
                      </div>
                      <div style={{ display: 'flex', gap: 6 }}>
                        <SmallActionButton on={choices.get(`${c.id}::${d.field}`) === 'mine'} onClick={() => choose(c.id, d.field, 'mine')}>Keep mine</SmallActionButton>
                        <SmallActionButton on={choices.get(`${c.id}::${d.field}`) === 'theirs'} onClick={() => choose(c.id, d.field, 'theirs')}>Keep theirs</SmallActionButton>
                      </div>
                    </div>
                  ))}
                </div>
              </div>
            );
          })}
        </div>

        <div style={{ padding: '16px 28px', borderTop: `0.5px solid ${P.subtle}`, display: 'flex', justifyContent: 'flex-end', gap: 8 }}>
          <button onClick={onKeepTheirs} disabled={busy} style={{ padding: '8px 14px', fontSize: 12, color: P.officer700 }}>
            Discard my changes
          </button>
          {mergeable.length > 0 && (
            <button
              onClick={save}
              disabled={busy}
              style={{
                padding: '10px 20px', fontSize: 12, fontWeight: 500,
                background: P.officer900, color: '#fff', borderRadius: 6,
                letterSpacing: '0.05em', textTransform: 'uppercase', opacity: busy ? 0.6 : 1,
              }}
            >
              {busy ? 'Saving…' : 'Save resolved'}
            </button>
          )}
        </div>
      </div>
    </div>
  );
}

function CaseIdentityMismatchModal({ data, onSaveAsNew, onAttachAnyway, onCancel }) {
  const { existingRecord, newFields, files, mismatch } = data;
  const [busy, setBusy] = useState(false);

  // Show what DOES overlap, so it's clear why this was suggested as a possible attach target
  const overlaps = [];
  if (newFields.account_no && existingRecord.account_no && normalizeStr(newFields.account_no) === normalizeStr(existingRecord.account_no)) {
    overlaps.push(`Same account no (${newFields.account_no})`);
  }
  if (newFields.mobile_number && existingRecord.mobile_number && normalizeStr(newFields.mobile_number) === normalizeStr(existingRecord.mobile_number)) {
    overlaps.push('Same mobile number');
  }
  if (newFields.merchant_id && existingRecord.merchant_id && normalizeStr(newFields.merchant_id) === normalizeStr(existingRecord.merchant_id)) {
    overlaps.push('Same merchant / VPA');
  }

  async function handleSaveAsNew() {
    setBusy(true);
    await onSaveAsNew();
  }

  return (
    <div className="ct-overlay" onClick={busy ? undefined : onCancel}>
      <div className="ct-modal" onClick={(e) => e.stopPropagation()} style={{ maxWidth: 640, borderRadius: 12 }}>
        <div style={{ padding: '22px 28px', borderBottom: `0.5px solid ${P.subtle}`, display: 'flex', gap: 16, alignItems: 'flex-start' }}>
          <div style={{
            width: 44, height: 44, borderRadius: 9, background: '#FEE2E2', color: P.danger,
            display: 'flex', alignItems: 'center', justifyContent: 'center', flexShrink: 0,
          }}>
            <AlertTriangle size={20} />
          </div>
          <div>
            <div style={{ fontSize: 16, fontWeight: 600, color: P.officer900, letterSpacing: '-0.015em' }}>
              This looks like a different case
            </div>
            <div style={{ marginTop: 4, fontSize: 12, color: P.officer600, lineHeight: 1.55 }}>
              The file you're attaching has a different complaint number than the case you're attaching it to. Attaching it here would incorrectly merge two separate complaints into one record.
            </div>
          </div>
        </div>

        <div style={{ padding: '18px 28px', background: '#FCFCFC' }}>
          <div style={{ display: 'flex', gap: 12, marginBottom: overlaps.length > 0 ? 14 : 0 }}>
            <div style={{ flex: 1, padding: '12px 14px', borderRadius: 8, background: '#fff', border: `0.5px solid ${P.subtle}` }}>
              <div style={{ fontSize: 9, letterSpacing: '0.14em', textTransform: 'uppercase', color: P.officer400, fontWeight: 500, marginBottom: 4 }}>You're attaching to</div>
              <div style={{ fontSize: 13, fontFamily: MONO, color: P.officer900, fontWeight: 500 }}>{mismatch.existingComplaintNo}</div>
              <div style={{ fontSize: 11, color: P.officer600, marginTop: 4 }}>{existingRecord.category || '—'} · {[existingRecord.city, existingRecord.state].filter(Boolean).join(', ') || '—'}</div>
              {(existingRecord.files || []).length > 0 && (
                <div style={{ marginTop: 8, paddingTop: 8, borderTop: `0.5px solid ${P.subtle}`, display: 'flex', flexDirection: 'column', gap: 4 }}>
                  {existingRecord.files.map((f, i) => (
                    <div key={i} style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                      <span
                        style={{ fontSize: 10, fontFamily: MONO, color: P.officer600, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', flex: 1 }}
                        title={f.original_name && f.original_name !== f.name ? `Originally uploaded as: ${f.original_name}` : undefined}
                      >{f.name}</span>
                      <ViewFileButton hash={f.hash} size="small" />
                    </div>
                  ))}
                </div>
              )}
            </div>
            <div style={{ display: 'flex', alignItems: 'center', color: P.officer400 }}>
              <ArrowRight size={16} />
            </div>
            <div style={{ flex: 1, padding: '12px 14px', borderRadius: 8, background: '#FEF2F2', border: '0.5px solid #FECACA' }}>
              <div style={{ fontSize: 9, letterSpacing: '0.14em', textTransform: 'uppercase', color: P.danger, fontWeight: 500, marginBottom: 4 }}>New file says</div>
              <div style={{ fontSize: 13, fontFamily: MONO, color: P.officer900, fontWeight: 500 }}>{mismatch.newComplaintNo}</div>
              <div style={{ fontSize: 11, color: P.officer600, marginTop: 4 }}>{newFields.category || '—'} · {[newFields.city, newFields.state].filter(Boolean).join(', ') || '—'}</div>
              {(files || []).length > 0 && (
                <div style={{ marginTop: 8, paddingTop: 8, borderTop: '0.5px solid #FECACA', display: 'flex', flexDirection: 'column', gap: 4 }}>
                  {files.map((f, i) => (
                    <div key={i} style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                      <span style={{ fontSize: 10, fontFamily: MONO, color: P.officer600, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', flex: 1 }}>{f.name}</span>
                      <ViewFileButton hash={f.hash} size="small" />
                    </div>
                  ))}
                </div>
              )}
            </div>
          </div>

          {overlaps.length > 0 && (
            <div style={{ padding: '10px 14px', background: '#FEF3C7', borderRadius: 8, border: '0.5px solid #FDE68A' }}>
              <div style={{ fontSize: 11, color: '#78350F', marginBottom: 6 }}>
                They do share some suspect infrastructure — this may be a <b>linked case</b> (same fraud network), not the same complaint:
              </div>
              <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
                {overlaps.map((o, i) => (
                  <span key={i} style={{ fontSize: 9, textTransform: 'uppercase', letterSpacing: '0.1em', padding: '2px 8px', background: '#FDE68A', color: '#78350F', borderRadius: 3, fontFamily: MONO }}>{o}</span>
                ))}
              </div>
              <div style={{ fontSize: 11, color: '#78350F', marginTop: 6 }}>
                Saving it as its own case will let both show up as "Linked cases" on each other automatically.
              </div>
            </div>
          )}
        </div>

        <div style={{ padding: '16px 28px', borderTop: `0.5px solid ${P.subtle}`, display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 8 }}>
          <button onClick={onCancel} disabled={busy} style={{ fontSize: 12, color: P.officer600 }}>Cancel</button>
          <div style={{ display: 'flex', gap: 8 }}>
            <button
              onClick={onAttachAnyway}
              disabled={busy}
              style={{ padding: '10px 16px', fontSize: 12, color: P.officer600, border: `0.5px solid ${P.officer200}`, borderRadius: 6, background: '#fff' }}
            >
              Attach anyway (not recommended)
            </button>
            <button
              onClick={handleSaveAsNew}
              disabled={busy}
              style={{ padding: '10px 18px', fontSize: 12, fontWeight: 500, background: P.officer900, color: '#fff', borderRadius: 6, letterSpacing: '0.03em' }}
            >
              {busy ? 'Saving…' : 'Save as separate case (recommended)'}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}

function AttachReviewModal({ data, onCommit, onCancel }) {
  const { existingRecord, newFields, files, conflicts, dupFiles, source } = data;

  // Per-field resolution — default: keep existing (safest)
  const [resolutions, setResolutions] = useState(() => {
    const m = new Map();
    conflicts.forEach((c) => m.set(c.field, 'keep'));
    return m;
  });

  // Per-duplicate-file decision — default: keep both (don't destroy data)
  const [fileDecisions, setFileDecisions] = useState(() => {
    const m = new Map();
    dupFiles.forEach((d) => m.set(d.newFile.hash, 'both'));
    return m;
  });

  function setRes(field, val) {
    setResolutions((prev) => { const m = new Map(prev); m.set(field, val); return m; });
  }
  function setFileDec(hash, val) {
    setFileDecisions((prev) => { const m = new Map(prev); m.set(hash, val); return m; });
  }

  const [busy, setBusy] = useState(false);
  async function commit() {
    setBusy(true);
    await onCommit(resolutions, fileDecisions);
  }

  return (
    <div className="ct-overlay" onClick={busy ? undefined : onCancel}>
      <div className="ct-modal" onClick={(e) => e.stopPropagation()} style={{ maxWidth: 720, borderRadius: 12 }}>
        {/* Header */}
        <div style={{ padding: '22px 28px', borderBottom: `0.5px solid ${P.subtle}`, display: 'flex', alignItems: 'center', gap: 16 }}>
          <div style={{
            width: 44, height: 44, borderRadius: 9,
            background: P.officer900, color: '#fff',
            display: 'flex', alignItems: 'center', justifyContent: 'center', flexShrink: 0,
          }}>
            <GitMerge size={20} />
          </div>
          <div>
            <div style={{ fontSize: 16, fontWeight: 600, color: P.officer900, letterSpacing: '-0.015em' }}>
              Attach to case {existingRecord.complaint_no || existingRecord.id}
            </div>
            <div style={{ fontSize: 12, color: P.officer600, marginTop: 3 }}>
              {conflicts.length > 0 && `${conflicts.length} field conflict${conflicts.length === 1 ? '' : 's'}`}
              {conflicts.length > 0 && dupFiles.length > 0 && ' · '}
              {dupFiles.length > 0 && `${dupFiles.length} duplicate file${dupFiles.length === 1 ? '' : 's'} detected`}
            </div>
          </div>
        </div>

        <div style={{ padding: '20px 28px', display: 'flex', flexDirection: 'column', gap: 24, maxHeight: '65vh', overflow: 'auto', background: '#FCFCFC' }}>
          {/* Duplicate file content section */}
          {dupFiles.length > 0 && (
            <div>
              <SectionLabel icon={AlertTriangle} color={P.warn}>
                Same file content detected ({dupFiles.length})
              </SectionLabel>
              <div style={{ fontSize: 11, color: P.officer600, marginBottom: 10, lineHeight: 1.5 }}>
                The file{dupFiles.length === 1 ? '' : 's'} you're attaching {dupFiles.length === 1 ? 'has' : 'have'} identical content to {dupFiles.length === 1 ? 'a file' : 'files'} already saved on this case. Decide what to do.
              </div>
              <div style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>
                {dupFiles.map((d) => (
                  <DupFileCard
                    key={d.newFile.hash}
                    dup={d}
                    decision={fileDecisions.get(d.newFile.hash)}
                    onDecision={(v) => setFileDec(d.newFile.hash, v)}
                  />
                ))}
              </div>
            </div>
          )}

          {/* Field conflicts */}
          {conflicts.length > 0 && (
            <div>
              <SectionLabel icon={Zap} color={P.alert}>
                Field conflicts ({conflicts.length})
              </SectionLabel>
              <div style={{ fontSize: 11, color: P.officer600, marginBottom: 10, lineHeight: 1.5 }}>
                The new file has different values for these fields. Pick what to keep for each.
              </div>
              <div style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>
                {conflicts.map((c) => (
                  <ConflictRow
                    key={c.field}
                    conflict={c}
                    decision={resolutions.get(c.field)}
                    onDecision={(v) => setRes(c.field, v)}
                  />
                ))}
              </div>
            </div>
          )}
        </div>

        {/* Footer */}
        <div style={{ padding: '18px 28px', borderTop: `0.5px solid ${P.subtle}`, display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
          <button onClick={onCancel} disabled={busy}
            style={{ fontSize: 12, color: P.officer600, display: 'flex', alignItems: 'center', gap: 5, letterSpacing: '0.02em' }}>
            <X size={12} /> Cancel attach
          </button>
          <button
            onClick={commit} disabled={busy}
            style={{
              padding: '11px 22px', fontSize: 12, fontWeight: 500,
              background: P.officer900, color: '#fff', borderRadius: 8,
              letterSpacing: '0.05em', textTransform: 'uppercase',
              opacity: busy ? 0.5 : 1,
            }}
          >
            {busy ? 'Applying…' : 'Apply and save'}
          </button>
        </div>
      </div>
    </div>
  );
}

function ConflictRow({ conflict, decision, onDecision }) {
  const { field, existing, new: newV } = conflict;
  return (
    <div style={{
      border: `0.5px solid ${P.subtle}`, borderRadius: 8, padding: '14px 16px', background: '#fff',
    }}>
      <div style={{ fontSize: 10, letterSpacing: '0.14em', textTransform: 'uppercase', color: P.officer600, fontWeight: 500, marginBottom: 10 }}>
        {FIELD_LABELS[field] || field}
      </div>
      <div style={{ display: 'flex', gap: 12, marginBottom: 12 }}>
        <ValueBox label="Existing" value={formatValue(field, existing)} selected={decision === 'keep'} />
        <ValueBox label="From new file" value={formatValue(field, newV)} selected={decision === 'new'} />
      </div>
      <div style={{ display: 'flex', gap: 6 }}>
        <SmallActionButton on={decision === 'keep'} onClick={() => onDecision('keep')}>Keep existing</SmallActionButton>
        <SmallActionButton on={decision === 'new'} onClick={() => onDecision('new')}>Use new</SmallActionButton>
        <SmallActionButton on={decision === 'both'} onClick={() => onDecision('both')}>Keep both</SmallActionButton>
      </div>
    </div>
  );
}

function ValueBox({ label, value, selected }) {
  return (
    <div style={{
      flex: 1, padding: '10px 12px', borderRadius: 6,
      background: selected ? P.officer50 : '#FAFAF9',
      border: `0.5px solid ${selected ? P.officer400 : P.subtle}`,
    }}>
      <div style={{ fontSize: 9, letterSpacing: '0.14em', textTransform: 'uppercase', color: P.officer400, fontWeight: 500, marginBottom: 4 }}>{label}</div>
      <div style={{ fontSize: 12, color: P.officer900, fontFamily: MONO, wordBreak: 'break-word' }}>{value}</div>
    </div>
  );
}

function DupFileCard({ dup, decision, onDecision }) {
  const { newFile, existingFile } = dup;
  return (
    <div style={{ border: `0.5px solid ${P.subtle}`, borderRadius: 8, padding: '14px 16px', background: '#fff' }}>
      <div style={{ display: 'flex', gap: 12, marginBottom: 12 }}>
        <FileMiniCard label="Already saved" file={existingFile} />
        <FileMiniCard label="New upload" file={newFile} />
      </div>
      <div style={{ fontSize: 11, color: P.officer600, marginBottom: 10 }}>
        <ShieldCheck size={11} style={{ display: 'inline', verticalAlign: -1, marginRight: 4, color: '#10B981' }} />
        Byte-for-byte identical — same content, just different filenames.
      </div>
      <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
        <SmallActionButton on={decision === 'both'} onClick={() => onDecision('both')}>Keep both</SmallActionButton>
        <SmallActionButton on={decision === 'replace'} onClick={() => onDecision('replace')}>Replace old with new name</SmallActionButton>
        <SmallActionButton on={decision === 'discard'} onClick={() => onDecision('discard')} danger>Discard new</SmallActionButton>
      </div>
    </div>
  );
}

function FileMiniCard({ label, file }) {
  return (
    <div style={{ flex: 1, padding: '10px 12px', borderRadius: 6, background: '#FAFAF9', border: `0.5px solid ${P.subtle}` }}>
      <div style={{ fontSize: 9, letterSpacing: '0.14em', textTransform: 'uppercase', color: P.officer400, fontWeight: 500, marginBottom: 4 }}>{label}</div>
      <div style={{ fontSize: 11, color: P.officer900, fontFamily: MONO, wordBreak: 'break-all', marginBottom: 6 }}>{file.name}</div>
      <ViewFileButton hash={file.hash} size="small" />
    </div>
  );
}

/**
 * In-page file viewer. Renders directly inside the current document via blob:
 * URLs (which work fine in <iframe>/<img>/<a> — unlike window.open(), these
 * aren't subject to popup-blocking and work reliably inside a sandboxed frame.
 */
function FileViewerModal({ file, onClose }) {
  const isPdf = file.type === 'application/pdf' || file.name?.toLowerCase().endsWith('.pdf');
  const isImage = file.type?.startsWith('image/');
  const isText = file.type?.startsWith('text/') || file.name?.toLowerCase().endsWith('.txt');

  return (
    <div
      onClick={onClose}
      style={{
        position: 'fixed', inset: 0, background: 'rgba(20,18,16,0.65)',
        display: 'flex', alignItems: 'center', justifyContent: 'center',
        padding: 20, zIndex: 200,
      }}
    >
      <div
        onClick={(e) => e.stopPropagation()}
        style={{
          background: '#fff', borderRadius: 12, width: '100%', maxWidth: 960,
          height: '88vh', display: 'flex', flexDirection: 'column', overflow: 'hidden',
          boxShadow: '0 24px 60px rgba(0,0,0,0.35)',
        }}
      >
        <div style={{
          padding: '12px 18px', borderBottom: `0.5px solid ${P.subtle}`,
          display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 10, flexShrink: 0,
        }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: 8, minWidth: 0 }}>
            <FileText size={14} style={{ color: P.officer600, flexShrink: 0 }} />
            <span style={{ fontSize: 13, fontFamily: MONO, color: P.officer900, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
              {file.name}
            </span>
          </div>
          <div style={{ display: 'flex', alignItems: 'center', gap: 10, flexShrink: 0 }}>
            <a
              href={file.url}
              download={file.name}
              style={{ fontSize: 11, color: P.alert, display: 'flex', alignItems: 'center', gap: 4 }}
            >
              <Download size={12} /> Download
            </a>
            <button onClick={onClose} style={{ color: P.officer600, display: 'flex', alignItems: 'center' }}>
              <X size={16} />
            </button>
          </div>
        </div>

        <div style={{ flex: 1, overflow: 'auto', background: '#F1F5F9' }}>
          {isPdf ? (
            <iframe
              src={file.url}
              title={file.name}
              style={{ width: '100%', height: '100%', border: 'none', display: 'block' }}
            />
          ) : isImage ? (
            <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'center', minHeight: '100%', padding: 16 }}>
              <img src={file.url} alt={file.name} style={{ maxWidth: '100%', maxHeight: '100%', objectFit: 'contain', borderRadius: 4 }} />
            </div>
          ) : (
            <div style={{ padding: 32, textAlign: 'center' }}>
              <FileText size={28} style={{ margin: '0 auto 12px', color: P.officer400 }} />
              <div style={{ fontSize: 13, color: P.officer700, marginBottom: 6 }}>
                Can't preview this file type inline ({file.type || 'unknown type'}).
              </div>
              <div style={{ fontSize: 12, color: P.officer400 }}>
                Use the Download link above to open it in your device's default viewer.
              </div>
            </div>
          )}
        </div>
      </div>
    </div>
  );
}

function ConfirmDialog({ data, onCancel }) {
  const { title, message, confirmLabel, danger, onConfirm } = data;
  const [busy, setBusy] = useState(false);

  async function handle() {
    setBusy(true);
    try { await onConfirm(); } finally { setBusy(false); }
  }

  return (
    <div className="ct-overlay" onClick={busy ? undefined : onCancel}>
      <div className="ct-modal" onClick={(e) => e.stopPropagation()} style={{ maxWidth: 460 }}>
        <div style={{ padding: '16px 20px', borderBottom: `0.5px solid ${P.subtle}` }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: 8, color: danger ? P.danger : P.officer800, fontSize: 13, fontWeight: 500 }}>
            <AlertTriangle size={16} /> {title}
          </div>
          <div style={{ marginTop: 6, fontSize: 12, color: P.officer600, lineHeight: 1.55 }}>{message}</div>
        </div>
        <div style={{ padding: '12px 16px', display: 'flex', justifyContent: 'flex-end', gap: 8 }}>
          <button onClick={onCancel} disabled={busy} style={{ padding: '6px 12px', fontSize: 13, color: P.officer700, borderRadius: 2 }}>Cancel</button>
          <button
            onClick={handle}
            disabled={busy}
            style={{
              padding: '8px 14px', fontSize: 13,
              background: danger ? P.danger : P.officer800,
              color: '#fff', borderRadius: 2,
              opacity: busy ? 0.6 : 1,
            }}
          >
            {busy ? 'Working…' : (confirmLabel || 'Confirm')}
          </button>
        </div>
      </div>
    </div>
  );
}

// ============================================================================
// MasterTable
// ============================================================================

// Column definitions for the Excel-style Master Data grid — single source of truth
// so the letter row, label row, and every data row stay perfectly aligned.
const MASTER_COLUMNS = [
  { letter: 'A', label: 'Unique ID', width: 84, align: 'right' },
  { letter: 'B', label: 'Date', width: 92 },
  { letter: 'C', label: 'Complaint no', width: 132 },
  { letter: 'D', label: 'Category', width: 136 },
  { letter: 'E', label: 'Authority', width: 148 },
  { letter: 'F', label: 'UTR', width: 112 },
  { letter: 'G', label: 'Payment ID', width: 112 },
  { letter: 'H', label: 'Account no', width: 132 },
  { letter: 'I', label: 'Disputed (₹)', width: 104, align: 'right' },
  { letter: 'J', label: 'Police station', width: 148 },
  { letter: 'K', label: 'City / State', width: 148 },
  { letter: 'L', label: 'Merchant lien (₹)', width: 110, align: 'right' },
  { letter: 'M', label: 'Files', width: 56, align: 'center' },
  { letter: 'N', label: 'Status', width: 118 },
  { letter: 'O', label: 'Approval', width: 138 },
];
const MASTER_TABLE_WIDTH = MASTER_COLUMNS.reduce((s, c) => s + c.width, 0);

function MasterTable({ records, loading, selectedId, onSelect }) {
  const [q, setQ] = useState('');
  const [year, setYear] = useState('');
  const [month, setMonth] = useState('');
  const [policeStation, setPoliceStation] = useState('');
  const [category, setCategory] = useState('');
  const [city, setCity] = useState('');
  const [state, setState] = useState('');
  const [approvalStatus, setApprovalStatus] = useState('');
  const [showMoreFilters, setShowMoreFilters] = useState(false);
  const [page, setPage] = useState(0);
  const PAGE_SIZE = 8;

  const filtered = useMemo(() => {
    const needle = q.trim().toLowerCase();
    return records.filter((r) => {
      if (year && r.year !== Number(year)) return false;
      if (month && r.month !== Number(month)) return false;
      if (policeStation && r.police_station !== policeStation) return false;
      if (category && r.category !== category) return false;
      if (city && r.city !== city) return false;
      if (state && r.state !== state) return false;
      if (approvalStatus && (r.approval_status || 'Not reviewed') !== approvalStatus) return false;
      if (!needle) return true;
      const hay = [
        r.complaint_no, r.utr, r.payment_id, r.account_no,
        r.mobile_number, r.merchant_id, r.city, r.state, r.remarks, r.police_station,
      ].filter(Boolean).join(' ').toLowerCase();
      return hay.includes(needle);
    }).sort((a, b) => (b.complaint_date || '').localeCompare(a.complaint_date || ''));
  }, [records, q, year, month, policeStation, category, city, state, approvalStatus]);

  useEffect(() => { setPage(0); }, [q, year, month, policeStation, category, city, state, approvalStatus]);

  const pageCount = Math.max(1, Math.ceil(filtered.length / PAGE_SIZE));
  const pageRecords = filtered.slice(page * PAGE_SIZE, page * PAGE_SIZE + PAGE_SIZE);

  // Distinct values for each dropdown, pulled from whatever's actually in the data
  const distinct = (key) => [...new Set(records.map((r) => r[key]).filter(Boolean))].sort();
  const availableYears = useMemo(() => {
    const s = new Set();
    for (const r of records) if (r.year) s.add(r.year);
    return [...s].sort((a, b) => b - a);
  }, [records]);
  const availablePoliceStations = useMemo(() => distinct('police_station'), [records]);
  const availableCities = useMemo(() => distinct('city'), [records]);
  const availableStates = useMemo(() => distinct('state'), [records]);

  const moreFiltersActive = policeStation || city || state || approvalStatus;
  const anyFilterActive = q || year || month || category || moreFiltersActive;
  function clearFilters() {
    setQ(''); setYear(''); setMonth(''); setPoliceStation(''); setCategory(''); setCity(''); setState(''); setApprovalStatus('');
  }

  return (
    <div style={{ background: '#fff', border: `0.5px solid ${P.subtle}`, borderRadius: 14, boxShadow: '0 1px 2px rgba(13,27,46,0.03)' }}>
      <div style={{ padding: '16px 20px', borderBottom: `0.5px solid ${P.subtle}` }}>
        <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', flexWrap: 'wrap', gap: 12 }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
            <span style={{
              fontSize: 10, fontWeight: 700, letterSpacing: '0.1em', textTransform: 'uppercase',
              color: P.officer700, background: P.officer50, padding: '5px 10px', borderRadius: 6,
            }}>Master records</span>
            <span style={{ fontSize: 12.5, color: P.officer400 }}>{filtered.length} active result{filtered.length === 1 ? '' : 's'}</span>
          </div>
          <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
            <div style={{ position: 'relative', marginRight: 4 }}>
              <Search size={13} style={{ position: 'absolute', left: 9, top: 8, color: P.officer400 }} />
              <input
                value={q}
                onChange={(e) => setQ(e.target.value)}
                placeholder="Search complaint no, UTR, account, city…"
                style={{ border: `0.5px solid ${P.subtle}`, borderRadius: 8, padding: '7px 10px 7px 28px', fontSize: 12.5, width: 220, outline: 'none' }}
              />
            </div>
            <FilterDropdown value={year} onChange={setYear} placeholder="All Years" options={availableYears.map((y) => ({ value: y, label: String(y) }))} />
            <FilterDropdown value={month} onChange={setMonth} placeholder="All Months" options={MONTHS.map((m, i) => ({ value: i + 1, label: m }))} />
            <FilterDropdown value={category} onChange={setCategory} placeholder="All Categories" options={CATEGORIES.map((c) => ({ value: c, label: c }))} />
            <button
              onClick={() => setShowMoreFilters((s) => !s)}
              style={{
                display: 'flex', alignItems: 'center', gap: 7, padding: '8px 14px', borderRadius: 8,
                background: (showMoreFilters || moreFiltersActive) ? P.officer900 : '#fff',
                color: (showMoreFilters || moreFiltersActive) ? '#fff' : P.officer700,
                border: `0.5px solid ${(showMoreFilters || moreFiltersActive) ? P.officer900 : P.subtle}`,
                fontSize: 12.5, fontWeight: 600,
              }}
            >
              <Filter size={13} /> More Filters {moreFiltersActive && !showMoreFilters ? '•' : ''}
            </button>
          </div>
        </div>

        {showMoreFilters && (
          <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap', marginTop: 12, paddingTop: 12, borderTop: `0.5px solid ${P.subtle}` }}>
            <FilterDropdown value={policeStation} onChange={setPoliceStation} placeholder="All Police Stations" options={availablePoliceStations.map((p) => ({ value: p, label: p }))} />
            <FilterDropdown value={city} onChange={setCity} placeholder="All Cities" options={availableCities.map((c) => ({ value: c, label: c }))} />
            <FilterDropdown value={state} onChange={setState} placeholder="All States" options={availableStates.map((s) => ({ value: s, label: s }))} />
            <FilterDropdown value={approvalStatus} onChange={setApprovalStatus} placeholder="All Statuses" options={APPROVAL_STATUSES.map((s) => ({ value: s, label: s }))} />
            {anyFilterActive && (
              <button onClick={clearFilters} style={{ fontSize: 11.5, color: P.alert, display: 'flex', alignItems: 'center', gap: 3, fontWeight: 600 }}>
                <X size={11} /> Clear filters
              </button>
            )}
          </div>
        )}
      </div>

      <div style={{ overflow: 'auto' }}>
        {loading ? (
          <div className="p-8 text-center" style={{ color: P.officer400, fontSize: 13 }}>Loading…</div>
        ) : filtered.length === 0 ? (
          <div className="p-10 text-center">
            <FileText size={20} style={{ margin: '0 auto 8px', color: P.officer400 }} />
            <div style={{ color: P.officer700, fontSize: 13 }}>
              {records.length === 0 ? 'No records yet.' : 'No records match your filters.'}
            </div>
            <div style={{ color: P.officer400, fontSize: 11, marginTop: 4 }}>
              {records.length === 0 ? 'Drop one or more files above to get started.' : 'Try different filters or clear them.'}
            </div>
          </div>
        ) : (
          <div style={{ overflowX: 'auto' }}>
            <ExcelTable records={pageRecords} selectedId={selectedId} onSelect={onSelect} />
          </div>
        )}
      </div>

      {filtered.length > 0 && (
        <div style={{ padding: '12px 20px', borderTop: `0.5px solid ${P.subtle}`, display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
          <span style={{ fontSize: 12, color: P.officer400 }}>
            Displaying {page * PAGE_SIZE + 1}-{Math.min(filtered.length, (page + 1) * PAGE_SIZE)} of {filtered.length} investigation unit{filtered.length === 1 ? '' : 's'}
          </span>
          <div style={{ display: 'flex', gap: 4 }}>
            <button
              onClick={() => setPage((p) => Math.max(0, p - 1))}
              disabled={page === 0}
              style={{ width: 30, height: 30, borderRadius: 7, border: `0.5px solid ${P.subtle}`, background: '#fff', color: page === 0 ? P.officer200 : P.officer700, display: 'flex', alignItems: 'center', justifyContent: 'center' }}
            ><ChevronLeft size={14} /></button>
            <button
              onClick={() => setPage((p) => Math.min(pageCount - 1, p + 1))}
              disabled={page >= pageCount - 1}
              style={{ width: 30, height: 30, borderRadius: 7, border: `0.5px solid ${P.subtle}`, background: '#fff', color: page >= pageCount - 1 ? P.officer200 : P.officer700, display: 'flex', alignItems: 'center', justifyContent: 'center' }}
            ><ChevronRight size={14} /></button>
          </div>
        </div>
      )}
    </div>
  );
}

function FilterDropdown({ value, onChange, placeholder, options }) {
  return (
    <div style={{ position: 'relative' }}>
      <select
        value={value}
        onChange={(e) => onChange(e.target.value)}
        style={{
          appearance: 'none', border: `0.5px solid ${P.subtle}`, borderRadius: 8,
          padding: '8px 28px 8px 12px', fontSize: 12.5, fontWeight: 500, background: '#fff', color: value ? P.officer900 : P.officer600,
          outline: 'none', cursor: 'pointer',
        }}
      >
        <option value="">{placeholder}</option>
        {options.map((o) => <option key={o.value} value={o.value}>{o.label}</option>)}
      </select>
      <ChevronDown size={13} style={{ position: 'absolute', right: 9, top: 9, color: P.officer400, pointerEvents: 'none' }} />
    </div>
  );
}

/**
 * Data grid for Master Data — fixed column widths so every row aligns
 * cleanly, colored dot-pills for category, dense spreadsheet-like rows.
 */
const CATEGORY_COLORS = {
  'Financial Fraud': '#4F46E5', 'Stock Trading Scam': '#DC2626', 'Phishing / Vishing': '#D97706',
  'Investment Fraud': '#7C3AED', 'Crypto Fraud': '#0891B2', 'OTP Scam': '#DB2777',
  'Fake Loan App': '#EA580C', 'Social Media Cyber Crime': '#2563EB', 'Identity Theft': '#BE123C',
  'Job Scam': '#059669', 'Other': '#64748B',
};

function CategoryDotPill({ category }) {
  if (!category) return <span style={{ color: P.officer400 }}>—</span>;
  const color = CATEGORY_COLORS[category] || '#64748B';
  return (
    <span style={{ display: 'inline-flex', alignItems: 'center', gap: 6, fontSize: 11.5, fontWeight: 600, color, whiteSpace: 'nowrap' }}>
      <span style={{ width: 6, height: 6, borderRadius: '50%', background: color, flexShrink: 0 }} />
      {category}
    </span>
  );
}

function ExcelTable({ records, selectedId, onSelect }) {
  return (
    <table style={{ width: MASTER_TABLE_WIDTH, minWidth: '100%', fontSize: 12, borderCollapse: 'collapse', tableLayout: 'fixed' }}>
      <colgroup>
        {MASTER_COLUMNS.map((c) => <col key={c.letter} style={{ width: c.width }} />)}
      </colgroup>
      <thead>
        <tr style={{ borderBottom: `0.5px solid ${P.subtle}` }}>
          {MASTER_COLUMNS.map((c) => (
            <th key={c.letter} style={{
              textAlign: c.align || 'left', padding: '11px 10px', fontSize: 10,
              letterSpacing: '0.06em', textTransform: 'uppercase',
              color: P.officer400, fontWeight: 700,
              whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis',
            }}>{c.label}</th>
          ))}
        </tr>
      </thead>
      <tbody>
        {records.map((r) => (
          <tr
            key={r.id}
            className={`ct-row ${selectedId === r.id ? 'ct-row-selected' : ''}`}
            onClick={() => onSelect(r)}
            style={{ borderBottom: `0.5px solid ${P.subtle}` }}
          >
            <ExcelTd mono align="right" color={P.officer400}>{r.unique_id ?? '—'}</ExcelTd>
            <ExcelTd mono color={P.officer700}>{r.complaint_date || '—'}</ExcelTd>
            <ExcelTd mono color={P.officer900}>{r.complaint_no || '—'}</ExcelTd>
            <ExcelTd><CategoryDotPill category={r.category} /></ExcelTd>
            <ExcelTd color={P.officer700} ellipsis small>{r.authority || '—'}</ExcelTd>
            <ExcelTd mono color={P.officer700} small ellipsis>{r.utr || '—'}</ExcelTd>
            <ExcelTd mono color={P.officer700} small ellipsis>{r.payment_id || '—'}</ExcelTd>
            <ExcelTd mono color={P.officer700} small ellipsis>{r.account_no || '—'}</ExcelTd>
            <ExcelTd mono align="right">{r.amount != null ? `₹${r.amount.toLocaleString('en-IN')}` : '—'}</ExcelTd>
            <ExcelTd color={P.officer700} small ellipsis>{r.police_station || '—'}</ExcelTd>
            <ExcelTd color={P.officer700} small ellipsis>{[r.city, r.state].filter(Boolean).join(', ') || '—'}</ExcelTd>
            <ExcelTd mono align="right" color={r.lien_amount ? P.officer900 : P.officer400}>
              {r.lien_amount != null ? `₹${r.lien_amount.toLocaleString('en-IN')}` : '—'}
            </ExcelTd>
            <ExcelTd align="center">
              {r.files.length === 0 ? <span style={{ color: P.officer400 }}>—</span> : (
                <span style={{ display: 'inline-flex', alignItems: 'center', gap: 3, color: P.officer700 }}>
                  <Paperclip size={10} /> {r.files.length}
                </span>
              )}
            </ExcelTd>
            <ExcelTd><StatusPill status={r.status || 'Pending'} /></ExcelTd>
            <ExcelTd><ApprovalPill status={r.approval_status || 'Not reviewed'} /></ExcelTd>
          </tr>
        ))}
      </tbody>
    </table>
  );
}

function ExcelTd({ children, mono, small, align = 'left', color, ellipsis }) {
  return (
    <td style={{
      padding: '7px 8px', textAlign: align, verticalAlign: 'top',
      fontFamily: mono ? MONO : 'inherit',
      fontSize: small ? 11 : 12,
      color: color || P.ink,
      borderRight: `0.5px solid ${P.subtle}`,
      whiteSpace: ellipsis ? 'nowrap' : 'normal',
      overflow: ellipsis ? 'hidden' : 'visible',
      textOverflow: ellipsis ? 'ellipsis' : 'clip',
      maxWidth: 0, // forces ellipsis to respect column width with table-layout:fixed
    }}>{children}</td>
  );
}

function ArchiveSection({ archive, archivedCases = [], onDelete, onClearAll, onOpenRecord, onUnarchiveCase, onDeleteCase, onOpenDetail }) {
  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 16 }}>
      {/* Section 1: orphan files with no clear case identifier */}
      <div style={{ background: '#fff', border: `0.5px solid ${P.subtle}`, borderRadius: 2 }}>
        <div style={{ padding: '14px 16px', borderBottom: `0.5px solid ${P.subtle}`, display: 'flex', alignItems: 'center', justifyContent: 'space-between' }}>
          <div>
            <div style={{ fontSize: 10, letterSpacing: '0.18em', textTransform: 'uppercase', color: P.officer600, fontWeight: 500 }}>Unidentified files</div>
            <div style={{ fontSize: 11, color: P.officer400, marginTop: 2 }}>
              Files with no clear complaint no, UTR, or account. Move to master data or delete when you're done.
            </div>
          </div>
          {archive.length > 0 && (
            <button onClick={onClearAll} style={{ fontSize: 11, color: P.danger }} className="hover:underline">Empty</button>
          )}
        </div>
        {archive.length === 0 ? (
          <div style={{ padding: 32, textAlign: 'center', color: P.officer400, fontSize: 13 }}>
            <ArchiveIcon size={20} style={{ margin: '0 auto 8px', opacity: 0.5 }} />
            Nothing here.<br />
            <span style={{ fontSize: 11, marginTop: 4, display: 'inline-block' }}>Use "Save to archive" in a batch upload to park files here for later.</span>
          </div>
        ) : (
          <div>
            {archive.map((a) => (
              <ArchiveRow
                key={a.id}
                item={a}
                onDelete={() => onDelete(a.id)}
                onOpen={() => onOpenDetail(a)}
              />
            ))}
          </div>
        )}
      </div>

      {/* Section 2: full cases the user deliberately archived */}
      <div style={{ background: '#fff', border: `0.5px solid ${P.subtle}`, borderRadius: 2 }}>
        <div style={{ padding: '14px 16px', borderBottom: `0.5px solid ${P.subtle}` }}>
          <div style={{ fontSize: 10, letterSpacing: '0.18em', textTransform: 'uppercase', color: P.officer600, fontWeight: 500 }}>Archived cases</div>
          <div style={{ fontSize: 11, color: P.officer400, marginTop: 2 }}>
            Full cases set aside from Master Data, Lien Tracker, and Duplicate Records — nothing is deleted, everything is recoverable.
          </div>
        </div>
        {archivedCases.length === 0 ? (
          <div style={{ padding: 32, textAlign: 'center', color: P.officer400, fontSize: 13 }}>
            <ArchiveIcon size={20} style={{ margin: '0 auto 8px', opacity: 0.5 }} />
            No archived cases.<br />
            <span style={{ fontSize: 11, marginTop: 4, display: 'inline-block' }}>Open any case and use "Archive this case" to park it here.</span>
          </div>
        ) : (
          <div>
            {archivedCases.map((r) => (
              <ArchivedCaseRow
                key={r.id}
                record={r}
                onOpen={() => onOpenRecord(r)}
                onUnarchive={() => onUnarchiveCase(r.id)}
                onDelete={() => onDeleteCase(r)}
              />
            ))}
          </div>
        )}
      </div>
    </div>
  );
}

function ArchivedCaseRow({ record, onOpen, onUnarchive, onDelete }) {
  return (
    <div style={{
      padding: '12px 16px', borderBottom: `0.5px solid ${P.subtle}`,
      display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 12, flexWrap: 'wrap',
    }}>
      <div onClick={onOpen} style={{ cursor: 'pointer', flex: 1, minWidth: 0 }} className="ct-row">
        <div style={{ display: 'flex', alignItems: 'baseline', gap: 8, flexWrap: 'wrap' }}>
          <span style={{ fontFamily: MONO, fontSize: 12, color: P.officer900, fontWeight: 500 }}>{record.complaint_no || record.id}</span>
          <span style={{ fontSize: 11, color: P.officer600 }}>{record.category || '—'}</span>
          {record.amount != null && <span style={{ fontSize: 11, fontFamily: MONO, color: P.officer600 }}>₹{record.amount.toLocaleString('en-IN')}</span>}
        </div>
        <div style={{ fontSize: 10, color: P.officer400, marginTop: 3, display: 'flex', alignItems: 'center', gap: 8 }}>
          <span style={{ display: 'inline-flex', alignItems: 'center', gap: 3 }}><Paperclip size={9} /> {(record.files || []).length} file{(record.files || []).length === 1 ? '' : 's'}</span>
          <StatusPill status={record.status || 'Pending'} />
        </div>
      </div>
      <div style={{ display: 'flex', gap: 6, flexShrink: 0 }}>
        <button
          onClick={onOpen}
          style={{ fontSize: 11, padding: '4px 10px', border: `0.5px solid ${P.officer200}`, borderRadius: 2, background: '#fff', color: P.officer800, display: 'flex', alignItems: 'center', gap: 4 }}
        >
          <ExternalLink size={11} /> View
        </button>
        <button
          onClick={onUnarchive}
          style={{ fontSize: 11, padding: '4px 10px', border: `0.5px solid ${P.officer200}`, borderRadius: 2, background: '#fff', color: P.officer800, display: 'flex', alignItems: 'center', gap: 4 }}
        >
          <ArchiveRestore size={11} /> Unarchive
        </button>
        <button
          onClick={onDelete}
          style={{ fontSize: 11, padding: '4px 10px', border: `0.5px solid ${P.subtle}`, borderRadius: 2, background: '#fff', color: P.danger, display: 'flex', alignItems: 'center', gap: 4 }}
        >
          <Trash2 size={11} />
        </button>
      </div>
    </div>
  );
}

// ============================================================================
// CheckerQueueView — dedicated page for the Maker/Checker approval workflow
// ============================================================================

function CheckerQueueView({ records, onOpenRecord }) {
  const [filter, setFilter] = useState('pending'); // 'pending' | 'flagged' | 'approved' | 'rejected' | 'not_reviewed' | 'all'

  const counts = useMemo(() => ({
    all: records.length,
    pending: records.filter((r) => r.approval_status === 'Pending Checker review').length,
    flagged: records.filter((r) => r.checker_verdict === 'FLAGGED_WARNINGS' || r.checker_verdict === 'FAILED_AUDIT').length,
    approved: records.filter((r) => r.approval_status === 'Approved').length,
    rejected: records.filter((r) => r.approval_status === 'Rejected').length,
    not_reviewed: records.filter((r) => r.approval_status === 'Not reviewed' || !r.approval_status).length,
  }), [records]);

  const filtered = useMemo(() => {
    const list = records.filter((r) => {
      if (filter === 'all') return true;
      if (filter === 'pending') return r.approval_status === 'Pending Checker review';
      if (filter === 'flagged') return r.checker_verdict === 'FLAGGED_WARNINGS' || r.checker_verdict === 'FAILED_AUDIT';
      if (filter === 'approved') return r.approval_status === 'Approved';
      if (filter === 'rejected') return r.approval_status === 'Rejected';
      if (filter === 'not_reviewed') return r.approval_status === 'Not reviewed' || !r.approval_status;
      return true;
    });
    // Worst verdict first so the cases needing most attention float to the top
    const severity = { FAILED_AUDIT: 0, FLAGGED_WARNINGS: 1, PASSED: 2 };
    return [...list].sort((a, b) => {
      const sa = a.checker_verdict != null ? (severity[a.checker_verdict] ?? 3) : 3;
      const sb = b.checker_verdict != null ? (severity[b.checker_verdict] ?? 3) : 3;
      if (sa !== sb) return sa - sb;
      return (b.updated_at || '').localeCompare(a.updated_at || '');
    });
  }, [records, filter]);

  const FILTERS = [
    { id: 'pending', label: 'Pending review', count: counts.pending },
    { id: 'flagged', label: 'Flagged by Checker', count: counts.flagged },
    { id: 'approved', label: 'Approved', count: counts.approved },
    { id: 'rejected', label: 'Rejected', count: counts.rejected },
    { id: 'not_reviewed', label: 'Not reviewed', count: counts.not_reviewed },
    { id: 'all', label: 'All', count: counts.all },
  ];

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 16 }}>
      <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
        {FILTERS.map((f) => (
          <button
            key={f.id}
            onClick={() => setFilter(f.id)}
            style={{
              padding: '8px 14px', fontSize: 12, borderRadius: 6,
              background: filter === f.id ? P.officer900 : '#fff',
              color: filter === f.id ? '#fff' : P.officer700,
              border: `0.5px solid ${filter === f.id ? P.officer900 : P.subtle}`,
              display: 'flex', alignItems: 'center', gap: 6,
            }}
          >
            {f.label}
            <span style={{
              fontSize: 10, fontFamily: MONO, padding: '1px 6px', borderRadius: 8,
              background: filter === f.id ? 'rgba(255,255,255,0.2)' : P.officer50,
              color: filter === f.id ? '#fff' : P.officer600,
            }}>{f.count}</span>
          </button>
        ))}
      </div>

      <div style={{ background: '#fff', border: `0.5px solid ${P.subtle}`, borderRadius: 8 }}>
        {filtered.length === 0 ? (
          <div style={{ padding: 48, textAlign: 'center' }}>
            <UserCheck size={22} style={{ margin: '0 auto 10px', color: P.officer400, opacity: 0.6 }} />
            <div style={{ fontSize: 13, color: P.officer700 }}>Nothing in this view.</div>
            <div style={{ fontSize: 11, color: P.officer400, marginTop: 4 }}>
              Cases show up here after Agent 1 (Maker) extracts them and Agent 2 (Checker) audits the result.
            </div>
          </div>
        ) : (
          <div>
            {filtered.map((r) => (
              <div
                key={r.id}
                onClick={() => onOpenRecord(r)}
                className="ct-row"
                style={{ padding: '14px 18px', borderBottom: `0.5px solid ${P.subtle}`, cursor: 'pointer' }}
              >
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', gap: 16, flexWrap: 'wrap' }}>
                  <div style={{ minWidth: 0, flex: 1 }}>
                    <div style={{ display: 'flex', alignItems: 'baseline', gap: 10, flexWrap: 'wrap' }}>
                      <span style={{ fontFamily: MONO, fontSize: 13, color: P.officer900, fontWeight: 500 }}>{r.complaint_no || r.id}</span>
                      <span style={{ fontSize: 11, color: P.officer600 }}>{r.category || '—'}</span>
                      {r.checker_score != null && (
                        <span style={{ fontSize: 10, fontFamily: MONO, color: P.officer400 }}>{r.checker_score}/100</span>
                      )}
                    </div>
                    {r.checker_summary && (
                      <div style={{ fontSize: 11, color: P.officer600, marginTop: 4 }}>{r.checker_summary}</div>
                    )}
                    {(r.checker_issues || []).length > 0 && (
                      <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', marginTop: 6 }}>
                        {r.checker_issues.slice(0, 3).map((issue, i) => (
                          <span key={i} style={{ fontSize: 9, padding: '2px 7px', background: '#FEF3C7', color: '#92400E', borderRadius: 3 }}>{issue}</span>
                        ))}
                      </div>
                    )}
                  </div>
                  <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'flex-end', gap: 6, flexShrink: 0 }}>
                    <ApprovalPill status={r.approval_status || 'Not reviewed'} />
                    <span style={{ fontSize: 10, color: P.officer400 }}>Maker: {r.maker_name || '—'}</span>
                  </div>
                </div>
              </div>
            ))}
          </div>
        )}
      </div>
    </div>
  );
}

// ============================================================================
// LienTrackerView — dedicated page for active bank freezes + expiry countdown
// ============================================================================

function LienTrackerView({ records, onOpenRecord }) {
  const [filter, setFilter] = useState('active'); // 'active' | 'expiring' | 'expired' | 'released' | 'all'

  const lienRecords = useMemo(() => {
    return records
      .map((r) => ({ record: r, info: computeLienInfo(r) }))
      .filter((x) => x.info != null);
  }, [records]);

  const filtered = useMemo(() => {
    return lienRecords.filter(({ info }) => {
      if (filter === 'all') return true;
      if (filter === 'released') return info.released;
      if (filter === 'expired') return !info.released && info.isExpired;
      if (filter === 'expiring') return !info.released && !info.isExpired && info.daysRemaining != null && info.daysRemaining <= 14;
      if (filter === 'active') return !info.released;
      return true;
    }).sort((a, b) => {
      // Most urgent first: expired > expiring soon > most days remaining last
      const da = a.info.released ? Infinity : (a.info.daysRemaining ?? Infinity);
      const db = b.info.released ? Infinity : (b.info.daysRemaining ?? Infinity);
      return da - db;
    });
  }, [lienRecords, filter]);

  const counts = useMemo(() => ({
    all: lienRecords.length,
    active: lienRecords.filter((x) => !x.info.released).length,
    expiring: lienRecords.filter((x) => !x.info.released && !x.info.isExpired && x.info.daysRemaining != null && x.info.daysRemaining <= 14).length,
    expired: lienRecords.filter((x) => !x.info.released && x.info.isExpired).length,
    released: lienRecords.filter((x) => x.info.released).length,
  }), [lienRecords]);

  const FILTERS = [
    { id: 'active', label: 'Active', count: counts.active },
    { id: 'expiring', label: 'Expiring soon', count: counts.expiring },
    { id: 'expired', label: 'Expired', count: counts.expired },
    { id: 'released', label: 'Released', count: counts.released },
    { id: 'all', label: 'All', count: counts.all },
  ];

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 16 }}>
      <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
        {FILTERS.map((f) => (
          <button
            key={f.id}
            onClick={() => setFilter(f.id)}
            style={{
              padding: '8px 14px', fontSize: 12, borderRadius: 6,
              background: filter === f.id ? P.officer900 : '#fff',
              color: filter === f.id ? '#fff' : P.officer700,
              border: `0.5px solid ${filter === f.id ? P.officer900 : P.subtle}`,
              display: 'flex', alignItems: 'center', gap: 6,
            }}
          >
            {f.label}
            <span style={{
              fontSize: 10, fontFamily: MONO, padding: '1px 6px', borderRadius: 8,
              background: filter === f.id ? 'rgba(255,255,255,0.2)' : P.officer50,
              color: filter === f.id ? '#fff' : P.officer600,
            }}>{f.count}</span>
          </button>
        ))}
      </div>

      <div style={{ background: '#fff', border: `0.5px solid ${P.subtle}`, borderRadius: 8 }}>
        {filtered.length === 0 ? (
          <div style={{ padding: 48, textAlign: 'center' }}>
            <ShieldCheck size={22} style={{ margin: '0 auto 10px', color: P.officer400, opacity: 0.6 }} />
            <div style={{ fontSize: 13, color: P.officer700 }}>No liens in this view.</div>
            <div style={{ fontSize: 11, color: P.officer400, marginTop: 4 }}>
              Mark a case's status as "Lien Marked" and set a lien amount to start tracking it here.
            </div>
          </div>
        ) : (
          <div>
            {filtered.map(({ record: r, info }) => (
              <div
                key={r.id}
                onClick={() => onOpenRecord(r)}
                className="ct-row"
                style={{ padding: '14px 18px', borderBottom: `0.5px solid ${P.subtle}`, cursor: 'pointer' }}
              >
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', gap: 16, marginBottom: 10, flexWrap: 'wrap' }}>
                  <div>
                    <div style={{ display: 'flex', alignItems: 'baseline', gap: 10 }}>
                      <span style={{ fontFamily: MONO, fontSize: 13, color: P.officer900, fontWeight: 500 }}>{r.complaint_no || r.id}</span>
                      <span style={{ fontSize: 11, color: P.officer600 }}>{r.category || '—'}</span>
                    </div>
                    <div style={{ fontSize: 11, color: P.officer400, marginTop: 2 }}>
                      {r.account_no ? <span style={{ fontFamily: MONO }}>A/c {r.account_no}</span> : 'No account on file'}
                      {r.lien_amount != null && <> · Lien ₹{r.lien_amount.toLocaleString('en-IN')}</>}
                    </div>
                  </div>
                  <StatusPill status={r.status || 'Pending'} />
                </div>
                <LienProgressBar info={info} />
              </div>
            ))}
          </div>
        )}
      </div>
    </div>
  );
}

// ============================================================================
// DuplicateRecordsView — non-destructive scan across all saved cases
// ============================================================================

function DuplicateRecordsView({ records, sensitivity, onOpenRecord }) {
  const groups = useMemo(() => {
    // Pairwise compare every record against every other; cluster by union-find
    // so a chain of matches (A~B, B~C) surfaces as one group.
    const n = records.length;
    const parent = Array.from({ length: n }, (_, i) => i);
    function find(x) { while (parent[x] !== x) { parent[x] = parent[parent[x]]; x = parent[x]; } return x; }
    function union(a, b) { parent[find(a)] = find(b); }

    const pairReasons = new Map(); // "i-j" -> {strength, reasons}
    for (let i = 0; i < n; i++) {
      for (let j = i + 1; j < n; j++) {
        const cmp = compareRecords(records[i], records[j], sensitivity);
        if (cmp.strength) {
          pairReasons.set(`${i}-${j}`, cmp);
          union(i, j);
        }
      }
    }

    const clusterMap = new Map();
    for (let i = 0; i < n; i++) {
      const root = find(i);
      if (!clusterMap.has(root)) clusterMap.set(root, []);
      clusterMap.get(root).push(i);
    }

    const result = [];
    for (const indices of clusterMap.values()) {
      if (indices.length < 2) continue;
      // Collect the strongest strength + all reasons seen within this cluster
      let strength = 'weak';
      const allReasons = new Set();
      for (let a = 0; a < indices.length; a++) {
        for (let b = a + 1; b < indices.length; b++) {
          const key1 = `${Math.min(indices[a], indices[b])}-${Math.max(indices[a], indices[b])}`;
          const cmp = pairReasons.get(key1);
          if (cmp) {
            if (cmp.strength === 'strong') strength = 'strong';
            else if (cmp.strength === 'linked' && strength !== 'strong') strength = 'linked';
            cmp.reasons.forEach((r) => allReasons.add(r));
          }
        }
      }
      result.push({
        records: indices.map((i) => records[i]),
        strength,
        reasons: [...allReasons],
      });
    }
    // Strong first, then linked, then weak
    const order = { strong: 0, linked: 1, weak: 2 };
    result.sort((a, b) => order[a.strength] - order[b.strength]);
    return result;
  }, [records, sensitivity]);

  const strongCount = groups.filter((g) => g.strength === 'strong').length;
  const linkedCount = groups.filter((g) => g.strength === 'linked').length;
  const weakCount = groups.filter((g) => g.strength === 'weak').length;

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 16 }}>
      <div style={{ display: 'flex', gap: 10, flexWrap: 'wrap' }}>
        <CountPill label="Likely duplicates" count={strongCount} color={P.danger} bg="#FEE2E2" />
        <CountPill label="Linked cases" count={linkedCount} color="#92400E" bg="#FEF3C7" />
        <CountPill label="Possibly related" count={weakCount} color={P.officer700} bg={P.officer50} />
      </div>

      <div style={{ fontSize: 11, color: P.officer400, lineHeight: 1.5 }}>
        This is a read-only scan — nothing here is merged or changed automatically. Open any case to attach an update, edit fields, or investigate further.
      </div>

      {groups.length === 0 ? (
        <div style={{ background: '#fff', border: `0.5px solid ${P.subtle}`, borderRadius: 8, padding: 48, textAlign: 'center' }}>
          <Copy size={22} style={{ margin: '0 auto 10px', color: P.officer400, opacity: 0.6 }} />
          <div style={{ fontSize: 13, color: P.officer700 }}>No overlaps found.</div>
          <div style={{ fontSize: 11, color: P.officer400, marginTop: 4 }}>Every case in your master data looks distinct.</div>
        </div>
      ) : (
        <div style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
          {groups.map((g, gi) => (
            <div key={gi} style={{ background: '#fff', border: `0.5px solid ${P.subtle}`, borderRadius: 8, overflow: 'hidden' }}>
              <div style={{
                padding: '10px 16px',
                background: g.strength === 'strong' ? '#FEF2F2' : g.strength === 'linked' ? '#FEF3C7' : P.officer50,
                borderBottom: `0.5px solid ${P.subtle}`,
                display: 'flex', alignItems: 'center', justifyContent: 'space-between', flexWrap: 'wrap', gap: 8,
              }}>
                <span style={{
                  fontSize: 10, letterSpacing: '0.14em', textTransform: 'uppercase', fontWeight: 500,
                  color: g.strength === 'strong' ? P.danger : g.strength === 'linked' ? '#92400E' : P.officer700,
                }}>
                  {g.strength === 'strong' ? 'Likely duplicate' : g.strength === 'linked' ? 'Linked cases' : 'Possibly related'} · {g.records.length} cases
                </span>
                <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
                  {g.reasons.map((r, i) => (
                    <span key={i} style={{
                      fontSize: 9, textTransform: 'uppercase', letterSpacing: '0.1em', padding: '2px 8px',
                      borderRadius: 3, fontFamily: MONO,
                      background: g.strength === 'strong' ? '#FEE2E2' : '#FDE68A',
                      color: g.strength === 'strong' ? '#991B1B' : '#78350F',
                    }}>{r}</span>
                  ))}
                </div>
              </div>
              <div>
                {g.records.map((r) => (
                  <div
                    key={r.id}
                    onClick={() => onOpenRecord(r)}
                    className="ct-row"
                    style={{ padding: '10px 16px', borderBottom: `0.5px solid ${P.subtle}`, cursor: 'pointer', display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 12 }}
                  >
                    <div>
                      <span style={{ fontFamily: MONO, fontSize: 12, color: P.officer900, fontWeight: 500 }}>{r.complaint_no || r.id}</span>
                      <span style={{ fontSize: 11, color: P.officer600, marginLeft: 10 }}>
                        {r.category || '—'} · {[r.city, r.state].filter(Boolean).join(', ') || '—'}
                      </span>
                    </div>
                    <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
                      {r.amount != null && <span style={{ fontFamily: MONO, fontSize: 12, color: P.officer700 }}>₹{r.amount.toLocaleString('en-IN')}</span>}
                      <StatusPill status={r.status || 'Pending'} />
                    </div>
                  </div>
                ))}
              </div>
            </div>
          ))}
        </div>
      )}
    </div>
  );
}

function CountPill({ label, count, color, bg }) {
  return (
    <div style={{
      display: 'flex', alignItems: 'center', gap: 8, padding: '10px 16px',
      background: bg, borderRadius: 8, flex: 1, minWidth: 160,
    }}>
      <span style={{ fontSize: 20, fontWeight: 600, color, fontFamily: MONO }}>{count}</span>
      <span style={{ fontSize: 11, color, opacity: 0.85 }}>{label}</span>
    </div>
  );
}

// ============================================================================
// SettingsView
// ============================================================================

function SettingsView({ records, archive, sensitivity, onSensitivityChange, onExport, onResetAll, canReset, companyAccountCount, onGotoCompanyAccounts }) {
  const totalFiles = records.reduce((s, r) => s + (r.files?.length || 0), 0) + archive.length;
  const totalLiens = records.filter((r) => computeLienInfo(r) != null).length;

  const SENSITIVITY_OPTIONS = [
    { id: 'strict', label: 'Strict', desc: 'Only flag when very confident — same complaint no, UTR, or payment ID.' },
    { id: 'balanced', label: 'Balanced', desc: 'Flags strong matches automatically; softer overlaps (similar date/amount/location) need a 14-day, 1.2× window.' },
    { id: 'loose', label: 'Loose', desc: 'Widest net — flags anything that might be related within a 30-day, 1.5× window. More popups, less chance anything slips through.' },
  ];

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 16 }}>
      {/* Dataset overview */}
      <SettingsCard title="Dataset" subtitle="What's currently stored in this browser session">
        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(4, 1fr)', gap: 12, padding: 16 }}>
          <StatBlock label="Cases" value={records.length} />
          <StatBlock label="Archived files" value={archive.length} />
          <StatBlock label="Total files" value={totalFiles} />
          <StatBlock label="Tracked liens" value={totalLiens} />
        </div>
      </SettingsCard>

      {/* Duplicate detection sensitivity */}
      <SettingsCard title="Duplicate & linked-case detection" subtitle="Controls how aggressively overlapping cases get flagged at save time and in Duplicate Records">
        <div style={{ padding: 16, display: 'flex', flexDirection: 'column', gap: 10 }}>
          {SENSITIVITY_OPTIONS.map((opt) => (
            <button
              key={opt.id}
              onClick={() => onSensitivityChange(opt.id)}
              style={{
                textAlign: 'left', padding: 14, borderRadius: 8,
                border: `1px solid ${sensitivity === opt.id ? P.officer800 : P.subtle}`,
                background: sensitivity === opt.id ? P.officer50 : '#fff',
                display: 'flex', alignItems: 'flex-start', gap: 12,
              }}
            >
              <div style={{
                width: 18, height: 18, borderRadius: 9, flexShrink: 0, marginTop: 2,
                border: `2px solid ${sensitivity === opt.id ? P.officer800 : P.officer200}`,
                display: 'flex', alignItems: 'center', justifyContent: 'center',
              }}>
                {sensitivity === opt.id && <div style={{ width: 8, height: 8, borderRadius: 4, background: P.officer800 }} />}
              </div>
              <div>
                <div style={{ fontSize: 13, fontWeight: 500, color: P.officer900 }}>{opt.label}</div>
                <div style={{ fontSize: 11, color: P.officer600, marginTop: 3, lineHeight: 1.5 }}>{opt.desc}</div>
              </div>
            </button>
          ))}
        </div>
      </SettingsCard>

      {/* Company bank accounts — now its own dedicated page */}
      <SettingsCard title="Company bank accounts" subtitle="Register your organization's own accounts — Agent 1 and Agent 2 cross-check every case's account number against these (last 6 digits) to flag when a case touches your own money">
        <div style={{ padding: 16, display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 12 }}>
          <div style={{ fontSize: 12, color: P.officer600 }}>
            {companyAccountCount} account{companyAccountCount === 1 ? '' : 's'} registered
          </div>
          <button
            onClick={onGotoCompanyAccounts}
            style={{
              fontSize: 12, fontWeight: 500, padding: '8px 16px', background: P.officer900, color: '#fff',
              borderRadius: 6, display: 'flex', alignItems: 'center', gap: 6,
            }}
          >
            <Landmark size={13} /> Manage company accounts
          </button>
        </div>
      </SettingsCard>

      {/* Export */}
      <SettingsCard title="Export" subtitle="Download everything as a multi-sheet Excel workbook">
        <div style={{ padding: 16 }}>
          <button
            onClick={onExport}
            disabled={records.length === 0 && archive.length === 0}
            style={{
              padding: '10px 18px', fontSize: 13, fontWeight: 500,
              background: P.officer900, color: '#fff', borderRadius: 6,
              display: 'flex', alignItems: 'center', gap: 8,
              opacity: (records.length === 0 && archive.length === 0) ? 0.5 : 1,
            }}
          >
            <Download size={14} /> Export to Excel (.xlsx)
          </button>
          <div style={{ fontSize: 11, color: P.officer400, marginTop: 8 }}>
            Includes Master Data, Archive, Audit Trail, and Lien Tracker as separate sheets.
          </div>
        </div>
      </SettingsCard>

      {/* Danger zone */}
      <SettingsCard title="Danger zone" subtitle="Irreversible actions" danger>
        <div style={{ padding: 16 }}>
          <button
            onClick={onResetAll}
            disabled={!canReset}
            style={{
              padding: '10px 18px', fontSize: 13, fontWeight: 500,
              background: '#fff', color: P.danger, border: `1px solid ${P.danger}55`, borderRadius: 6,
              display: 'flex', alignItems: 'center', gap: 8,
              opacity: canReset ? 1 : 0.5,
            }}
          >
            <RotateCcw size={14} /> Reset all data
          </button>
          <div style={{ fontSize: 11, color: P.officer400, marginTop: 8 }}>
            Permanently deletes every case and archived file. Cannot be undone.
          </div>
        </div>
      </SettingsCard>

      <div style={{ fontSize: 11, color: P.officer400, textAlign: 'center', padding: '8px 0' }}>
        Demo runs in-chat · persistent per user · files read by Claude but not stored on disk (the real desktop app archives them)
      </div>
    </div>
  );
}

/**
 * Parses pasted batch text — one account per line, in any of:
 *   "Label, 1234567890123"   "Label: 1234567890123"   "1234567890123" (bare)
 */
function parseBatchAccountsText(text) {
  return text.split('\n').map((line) => line.trim()).filter(Boolean).map((line) => {
    // Preferred format: Label | Account Number | Company Name (name optional)
    if (line.includes('|')) {
      const parts = line.split('|').map((p) => p.trim());
      const account_no = (parts[1] || '').replace(/\s+/g, '');
      if (!/^\d{4,}$/.test(account_no)) return null;
      return { label: parts[0] || '', account_no, company_name: parts[2] || '' };
    }
    // Backward-compatible formats: "Label, AccountNumber" / "Label: AccountNumber" / bare digits
    const sepMatch = line.match(/^(.*?)[,:]\s*([\d\s]{4,})$/);
    if (sepMatch && sepMatch[1].trim()) {
      return { label: sepMatch[1].trim(), account_no: sepMatch[2].replace(/\s+/g, ''), company_name: '' };
    }
    const digitsOnly = line.replace(/\s+/g, '');
    if (/^\d{4,}$/.test(digitsOnly)) {
      return { label: '', account_no: digitsOnly, company_name: '' };
    }
    return null;
  }).filter(Boolean);
}

function CompanyAccountsView({ accounts, onAdd, onAddBatch, onUpdate, onDelete }) {
  const [mode, setMode] = useState('single'); // 'single' | 'batch' | 'file'

  // Single-entry form state
  const [label, setLabel] = useState('');
  const [companyName, setCompanyName] = useState('');
  const [accountNo, setAccountNo] = useState('');
  const [bankName, setBankName] = useState('');
  const [ifsc, setIfsc] = useState('');

  // Batch-paste state
  const [batchText, setBatchText] = useState('');
  const batchPreview = useMemo(() => parseBatchAccountsText(batchText), [batchText]);

  // From-file state
  const [fileBusy, setFileBusy] = useState(false);
  const [fileError, setFileError] = useState(null);
  const [filePreview, setFilePreview] = useState(null); // array of {label, account_no, bank_name, ifsc}
  const fileInputRef = useRef(null);

  function resetSingle() { setLabel(''); setCompanyName(''); setAccountNo(''); setBankName(''); setIfsc(''); }

  function submitSingle() {
    if (!label.trim() || !accountNo.trim()) return;
    onAdd({ label: label.trim(), company_name: companyName.trim(), account_no: accountNo.trim(), bank_name: bankName.trim(), ifsc: ifsc.trim() });
    resetSingle();
  }

  async function submitBatch() {
    if (batchPreview.length === 0) return;
    await onAddBatch(batchPreview);
    setBatchText('');
  }

  async function handleFileUpload(file) {
    setFileBusy(true);
    setFileError(null);
    setFilePreview(null);
    try {
      const accts = await extractAccountsFromFile(file);
      setFilePreview(accts.map((a) => ({ label: a.label || '', account_no: a.account_no || '', bank_name: a.bank_name || '', ifsc: a.ifsc || '' })));
    } catch (e) {
      setFileError(e.message);
    } finally {
      setFileBusy(false);
    }
  }

  function updateFilePreviewRow(i, patch) {
    setFilePreview((prev) => prev.map((row, idx) => (idx === i ? { ...row, ...patch } : row)));
  }
  function removeFilePreviewRow(i) {
    setFilePreview((prev) => prev.filter((_, idx) => idx !== i));
  }
  async function confirmFileImport() {
    const valid = filePreview.filter((a) => a.account_no.trim());
    if (valid.length === 0) return;
    await onAddBatch(valid);
    setFilePreview(null);
  }

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 16 }}>
      <div style={{
        background: '#EFF6FF', border: '0.5px solid #BFDBFE', borderRadius: 8,
        padding: '10px 14px', fontSize: 12, color: '#1E3A5F', display: 'flex', alignItems: 'flex-start', gap: 8,
      }}>
        <ShieldCheck size={14} style={{ color: '#1E40AF', flexShrink: 0, marginTop: 1 }} />
        <span>For security, only the <b>last 6 digits</b> of any account number are ever stored — everything before that is replaced with x's the moment you add it. The full number is never saved.</span>
      </div>

      <div style={{ background: '#fff', border: `0.5px solid ${P.subtle}`, borderRadius: 8 }}>
        <div style={{ display: 'flex', borderBottom: `0.5px solid ${P.subtle}` }}>
          {[
            { id: 'single', label: 'Add one' },
            { id: 'batch', label: 'Paste a batch' },
            { id: 'file', label: 'Upload a file' },
          ].map((t) => (
            <button
              key={t.id}
              onClick={() => setMode(t.id)}
              style={{
                flex: 1, padding: '12px 16px', fontSize: 12, fontWeight: 500,
                color: mode === t.id ? P.officer900 : P.officer400,
                borderBottom: mode === t.id ? `2px solid ${P.officer900}` : '2px solid transparent',
              }}
            >{t.label}</button>
          ))}
        </div>

        <div style={{ padding: 16 }}>
          {mode === 'single' && (
            <div>
              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 10, marginBottom: 10 }}>
                <div>
                  <label style={{ display: 'block', fontSize: 9, letterSpacing: '0.14em', textTransform: 'uppercase', color: P.officer600, marginBottom: 4 }}>Label *</label>
                  <input value={label} onChange={(e) => setLabel(e.target.value)} placeholder="e.g. Main Company Account"
                    style={{ width: '100%', border: `0.5px solid ${P.officer200}`, borderRadius: 4, padding: '6px 8px', fontSize: 13, outline: 'none' }} />
                </div>
                <div>
                  <label style={{ display: 'block', fontSize: 9, letterSpacing: '0.14em', textTransform: 'uppercase', color: P.officer600, marginBottom: 4 }}>Company name</label>
                  <input value={companyName} onChange={(e) => setCompanyName(e.target.value)} placeholder="Legal entity name, e.g. QUICKSUN TECHNOLOGIES PVT LTD"
                    style={{ width: '100%', border: `0.5px solid ${P.officer200}`, borderRadius: 4, padding: '6px 8px', fontSize: 13, outline: 'none' }} />
                </div>
                <div>
                  <label style={{ display: 'block', fontSize: 9, letterSpacing: '0.14em', textTransform: 'uppercase', color: P.officer600, marginBottom: 4 }}>Account number *</label>
                  <input value={accountNo} onChange={(e) => setAccountNo(e.target.value)} placeholder="Full account number"
                    style={{ width: '100%', border: `0.5px solid ${P.officer200}`, borderRadius: 4, padding: '6px 8px', fontSize: 13, outline: 'none', fontFamily: MONO }} />
                </div>
                <div>
                  <label style={{ display: 'block', fontSize: 9, letterSpacing: '0.14em', textTransform: 'uppercase', color: P.officer600, marginBottom: 4 }}>Bank name</label>
                  <input value={bankName} onChange={(e) => setBankName(e.target.value)} placeholder="Optional"
                    style={{ width: '100%', border: `0.5px solid ${P.officer200}`, borderRadius: 4, padding: '6px 8px', fontSize: 13, outline: 'none' }} />
                </div>
                <div>
                  <label style={{ display: 'block', fontSize: 9, letterSpacing: '0.14em', textTransform: 'uppercase', color: P.officer600, marginBottom: 4 }}>IFSC</label>
                  <input value={ifsc} onChange={(e) => setIfsc(e.target.value)} placeholder="Optional"
                    style={{ width: '100%', border: `0.5px solid ${P.officer200}`, borderRadius: 4, padding: '6px 8px', fontSize: 13, outline: 'none', fontFamily: MONO }} />
                </div>
              </div>
              <div style={{ fontSize: 10, color: P.officer400, marginBottom: 10 }}>
                Only the last 6 digits will be saved — the rest is masked immediately. Company name lets a case match even when the account number isn't cleanly extracted.
              </div>
              <button
                onClick={submitSingle}
                disabled={!label.trim() || !accountNo.trim()}
                style={{ fontSize: 12, fontWeight: 500, background: P.officer900, color: '#fff', borderRadius: 6, padding: '8px 18px', opacity: (!label.trim() || !accountNo.trim()) ? 0.5 : 1 }}
              >
                Add account
              </button>
            </div>
          )}

          {mode === 'batch' && (
            <div>
              <textarea
                value={batchText}
                onChange={(e) => setBatchText(e.target.value)}
                rows={6}
                placeholder={'One per line. Include a company name with pipes:\nMain Account | 1234567890123 | QUICKSUN TECHNOLOGIES PRIVATE LIMITED\nOr without a name:\nBranch Escrow: 9876543210987\n5566778899001'}
                style={{ width: '100%', border: `0.5px solid ${P.officer200}`, borderRadius: 6, padding: 10, fontSize: 13, fontFamily: MONO, outline: 'none', marginBottom: 10 }}
              />
              {batchText.trim() && (
                <div style={{ fontSize: 11, color: P.officer600, marginBottom: 10 }}>
                  {batchPreview.length} account{batchPreview.length === 1 ? '' : 's'} recognized
                  {batchPreview.length > 0 && (
                    <div style={{ marginTop: 6, display: 'flex', flexDirection: 'column', gap: 3 }}>
                      {batchPreview.slice(0, 8).map((a, i) => (
                        <div key={i} style={{ fontFamily: MONO, fontSize: 11, color: P.officer700 }}>
                          {a.label || '(auto-labeled)'} — {maskAccountNumber(a.account_no)}{a.company_name && ` — ${a.company_name}`}
                        </div>
                      ))}
                      {batchPreview.length > 8 && <div style={{ fontSize: 10, color: P.officer400 }}>+ {batchPreview.length - 8} more</div>}
                    </div>
                  )}
                </div>
              )}
              <button
                onClick={submitBatch}
                disabled={batchPreview.length === 0}
                style={{ fontSize: 12, fontWeight: 500, background: P.officer900, color: '#fff', borderRadius: 6, padding: '8px 18px', opacity: batchPreview.length === 0 ? 0.5 : 1 }}
              >
                Add {batchPreview.length || ''} account{batchPreview.length === 1 ? '' : 's'}
              </button>
            </div>
          )}

          {mode === 'file' && (
            <div>
              {!filePreview && (
                <div
                  onClick={() => !fileBusy && fileInputRef.current?.click()}
                  style={{
                    padding: '28px 20px', border: `1px dashed ${P.officer200}`, borderRadius: 8,
                    textAlign: 'center', cursor: fileBusy ? 'wait' : 'pointer', marginBottom: 10,
                  }}
                >
                  <input
                    ref={fileInputRef} type="file" style={{ display: 'none' }}
                    accept=".pdf,.png,.jpg,.jpeg,.gif,.webp,.txt,.csv"
                    onChange={(e) => { const f = e.target.files?.[0]; if (f) handleFileUpload(f); e.target.value = ''; }}
                  />
                  {fileBusy ? (
                    <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'center', gap: 8, color: P.officer700, fontSize: 13 }}>
                      <Loader2 size={14} className="animate-spin" /> Reading accounts from file…
                    </div>
                  ) : (
                    <>
                      <Upload size={18} style={{ color: P.officer400, margin: '0 auto 8px' }} />
                      <div style={{ fontSize: 13, color: P.officer700 }}>Drop a file or click to browse</div>
                      <div style={{ fontSize: 11, color: P.officer400, marginTop: 4 }}>A statement, register, or list of accounts — PDF, image, or text</div>
                    </>
                  )}
                </div>
              )}
              {fileError && (
                <div style={{ fontSize: 12, color: P.danger, marginBottom: 10 }}>Couldn't read that file: {fileError}</div>
              )}
              {filePreview && (
                <div>
                  <div style={{ fontSize: 11, color: P.officer600, marginBottom: 8 }}>
                    Found {filePreview.length} account{filePreview.length === 1 ? '' : 's'} — review before adding:
                  </div>
                  <div style={{ display: 'flex', flexDirection: 'column', gap: 6, marginBottom: 12 }}>
                    {filePreview.map((a, i) => (
                      <div key={i} style={{ display: 'flex', gap: 6, alignItems: 'center', border: `0.5px solid ${P.subtle}`, borderRadius: 6, padding: 8 }}>
                        <input
                          value={a.label} onChange={(e) => updateFilePreviewRow(i, { label: e.target.value })}
                          placeholder="Label" style={{ flex: 1, border: `0.5px solid ${P.officer200}`, borderRadius: 4, padding: '4px 8px', fontSize: 12, outline: 'none' }}
                        />
                        <input
                          value={a.company_name || ''} onChange={(e) => updateFilePreviewRow(i, { company_name: e.target.value })}
                          placeholder="Company name" style={{ flex: 1, border: `0.5px solid ${P.officer200}`, borderRadius: 4, padding: '4px 8px', fontSize: 12, outline: 'none' }}
                        />
                        <input
                          value={a.account_no} onChange={(e) => updateFilePreviewRow(i, { account_no: e.target.value })}
                          placeholder="Account number" style={{ flex: 1, border: `0.5px solid ${P.officer200}`, borderRadius: 4, padding: '4px 8px', fontSize: 12, outline: 'none', fontFamily: MONO }}
                        />
                        <button onClick={() => removeFilePreviewRow(i)} style={{ color: P.danger, flexShrink: 0 }}><X size={14} /></button>
                      </div>
                    ))}
                  </div>
                  <div style={{ display: 'flex', gap: 8 }}>
                    <button onClick={() => setFilePreview(null)} style={{ fontSize: 12, color: P.officer600, padding: '8px 14px' }}>Cancel</button>
                    <button
                      onClick={confirmFileImport}
                      disabled={filePreview.filter((a) => a.account_no.trim()).length === 0}
                      style={{ fontSize: 12, fontWeight: 500, background: P.officer900, color: '#fff', borderRadius: 6, padding: '8px 18px' }}
                    >
                      Add {filePreview.filter((a) => a.account_no.trim()).length} account{filePreview.length === 1 ? '' : 's'}
                    </button>
                  </div>
                </div>
              )}
            </div>
          )}
        </div>
      </div>

      {/* Registered accounts list */}
      <div style={{ background: '#fff', border: `0.5px solid ${P.subtle}`, borderRadius: 8 }}>
        <div style={{ padding: '12px 16px', borderBottom: `0.5px solid ${P.subtle}`, fontSize: 10, letterSpacing: '0.18em', textTransform: 'uppercase', color: P.officer600, fontWeight: 500 }}>
          Registered accounts ({accounts.length})
        </div>
        {accounts.length === 0 ? (
          <div style={{ padding: 32, textAlign: 'center', color: P.officer400, fontSize: 13 }}>
            <Landmark size={20} style={{ margin: '0 auto 8px', opacity: 0.5 }} />
            No company accounts registered yet.
          </div>
        ) : (
          <div>
            {accounts.map((a) => (
              <CompanyAccountRow key={a.id} account={a} onUpdate={(patch) => onUpdate(a.id, patch)} onDelete={() => onDelete(a.id)} />
            ))}
          </div>
        )}
      </div>
    </div>
  );
}

function CompanyAccountRow({ account, onUpdate, onDelete }) {
  const [editing, setEditing] = useState(false);
  const [label, setLabel] = useState(account.label || '');
  const [companyName, setCompanyName] = useState(account.company_name || '');
  const [accountNo, setAccountNo] = useState(''); // blank — never pre-fill a masked value into an editable number field
  const [bankName, setBankName] = useState(account.bank_name || '');
  const [ifsc, setIfsc] = useState(account.ifsc || '');

  function startEdit() {
    setLabel(account.label || '');
    setCompanyName(account.company_name || '');
    setAccountNo('');
    setBankName(account.bank_name || '');
    setIfsc(account.ifsc || '');
    setEditing(true);
  }

  function save() {
    const patch = { label: label.trim(), company_name: companyName.trim(), bank_name: bankName.trim(), ifsc: ifsc.trim() };
    if (accountNo.trim()) patch.account_no = accountNo.trim(); // only re-masks if a new number was actually entered
    onUpdate(patch);
    setEditing(false);
  }

  if (editing) {
    return (
      <div style={{ padding: '12px 16px', borderBottom: `0.5px solid ${P.subtle}`, background: '#FAFAF9' }}>
        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 8, marginBottom: 8 }}>
          <input value={label} onChange={(e) => setLabel(e.target.value)} placeholder="Label"
            style={{ border: `0.5px solid ${P.officer200}`, borderRadius: 4, padding: '6px 8px', fontSize: 12, outline: 'none' }} />
          <input value={companyName} onChange={(e) => setCompanyName(e.target.value)} placeholder="Company name"
            style={{ border: `0.5px solid ${P.officer200}`, borderRadius: 4, padding: '6px 8px', fontSize: 12, outline: 'none' }} />
          <input value={accountNo} onChange={(e) => setAccountNo(e.target.value)} placeholder={`Current: ...${account.account_no.slice(-6)} — enter a new number to change it`}
            style={{ border: `0.5px solid ${P.officer200}`, borderRadius: 4, padding: '6px 8px', fontSize: 12, outline: 'none', fontFamily: MONO }} />
          <input value={bankName} onChange={(e) => setBankName(e.target.value)} placeholder="Bank name"
            style={{ border: `0.5px solid ${P.officer200}`, borderRadius: 4, padding: '6px 8px', fontSize: 12, outline: 'none' }} />
          <input value={ifsc} onChange={(e) => setIfsc(e.target.value)} placeholder="IFSC"
            style={{ border: `0.5px solid ${P.officer200}`, borderRadius: 4, padding: '6px 8px', fontSize: 12, outline: 'none', fontFamily: MONO }} />
        </div>
        <div style={{ display: 'flex', gap: 8 }}>
          <button onClick={() => setEditing(false)} style={{ fontSize: 12, color: P.officer600, padding: '6px 12px' }}>Cancel</button>
          <button onClick={save} disabled={!label.trim()} style={{ fontSize: 12, fontWeight: 500, background: P.officer900, color: '#fff', borderRadius: 5, padding: '6px 16px' }}>
            Save changes
          </button>
        </div>
      </div>
    );
  }

  return (
    <div style={{
      display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 12,
      padding: '12px 16px', borderBottom: `0.5px solid ${P.subtle}`,
    }}>
      <div style={{ minWidth: 0 }}>
        <div style={{ fontSize: 13, fontWeight: 500, color: P.officer900 }}>
          {account.label}
          {account.company_name && <span style={{ fontWeight: 400, color: P.officer600 }}> · {account.company_name}</span>}
        </div>
        <div style={{ fontSize: 11, color: P.officer600, fontFamily: MONO, marginTop: 2 }}>
          {account.account_no}
          {account.bank_name && <span style={{ color: P.officer400 }}> · {account.bank_name}</span>}
          {account.ifsc && <span style={{ color: P.officer400 }}> · {account.ifsc}</span>}
        </div>
      </div>
      <div style={{ display: 'flex', gap: 6, flexShrink: 0 }}>
        <button onClick={startEdit} style={{ fontSize: 11, color: P.officer700, display: 'flex', alignItems: 'center', gap: 4 }}>
          <Edit3 size={11} /> Edit
        </button>
        <button onClick={onDelete} style={{ fontSize: 11, color: P.danger, display: 'flex', alignItems: 'center', gap: 4 }}>
          <Trash2 size={11} /> Remove
        </button>
      </div>
    </div>
  );
}

function RegistriesView({ authorityTypes, onAddAuthorityType, onDeleteAuthorityType, merchants, onAddMerchant, onUpdateMerchant, onDeleteMerchant }) {
  const [tab, setTab] = useState('authority'); // 'authority' | 'merchants'

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 16 }}>
      <div style={{ display: 'flex', gap: 8 }}>
        <TabButton on={tab === 'authority'} onClick={() => setTab('authority')}>Authority types</TabButton>
        <TabButton on={tab === 'merchants'} onClick={() => setTab('merchants')}>Merchants</TabButton>
      </div>
      {tab === 'authority' ? (
        <AuthorityTypesPanel types={authorityTypes} onAdd={onAddAuthorityType} onDelete={onDeleteAuthorityType} />
      ) : (
        <MerchantsPanel merchants={merchants} onAdd={onAddMerchant} onUpdate={onUpdateMerchant} onDelete={onDeleteMerchant} />
      )}
    </div>
  );
}

// ============================================================================
// Documents browser — navigates the real Year/Month/ComplaintNo folder tree
// on the server (see /api/files/list and /api/files/download in
// server/server.js), so a user can find a document by where it's filed
// instead of only from within a case record. Read-only.
// ============================================================================

// `initialPath` lets the Excel export's Files column deep-link straight to a
// case's folder (?documents=2023/Aug/12345) instead of making the user drill
// down by hand.
function DocumentsBrowser({ initialPath = [] }) {
  const [path, setPath] = useState(initialPath); // [] = years, ['2023'] = months, ['2023','Aug'] = complaint nos, ...
  const [entries, setEntries] = useState([]);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState(null);
  const [busyName, setBusyName] = useState(null); // file currently being fetched for View/Download

  useEffect(() => {
    let cancelled = false;
    setLoading(true);
    setError(null);
    fetch(`/api/files/list?${new URLSearchParams({ path: path.join('/') })}`)
      .then((r) => r.json())
      .then((data) => { if (!cancelled) setEntries(data.entries || []); })
      .catch(() => { if (!cancelled) setError('Could not reach the server to list documents.'); })
      .finally(() => { if (!cancelled) setLoading(false); });
    return () => { cancelled = true; };
  }, [path.join('/')]);

  const depth = path.length; // 0 = years, 1 = months, 2 = complaint nos, 3 = files
  const sorted = useMemo(() => {
    const dirs = entries.filter((e) => e.type === 'dir');
    const files = entries.filter((e) => e.type === 'file');
    if (depth === 0) {
      dirs.sort((a, b) => b.name.localeCompare(a.name)); // years, newest first
    } else if (depth === 1) {
      dirs.sort((a, b) => { // calendar order, not alphabetical
        const ai = MONTHS.indexOf(a.name), bi = MONTHS.indexOf(b.name);
        if (ai === -1 && bi === -1) return a.name.localeCompare(b.name);
        if (ai === -1) return 1;
        if (bi === -1) return -1;
        return ai - bi;
      });
    } else {
      dirs.sort((a, b) => a.name.localeCompare(b.name));
    }
    files.sort((a, b) => a.name.localeCompare(b.name));
    return [...dirs, ...files];
  }, [entries, depth]);

  async function fetchFileBlob(name) {
    const fullPath = [...path, name].join('/');
    const res = await fetch(`/api/files/download?${new URLSearchParams({ path: fullPath })}`);
    if (!res.ok) throw new Error('download failed');
    return res.blob();
  }

  async function handleView(name) {
    setBusyName(name);
    try {
      const blob = await fetchFileBlob(name);
      const url = URL.createObjectURL(blob);
      // Reuses the same in-page viewer already wired up for case-record
      // attachments (see viewBlob() and the ct-view-file listener).
      window.dispatchEvent(new CustomEvent('ct-view-file', { detail: { url, type: blob.type || '', name } }));
    } catch {
      setError(`Could not open "${name}".`);
    } finally {
      setBusyName(null);
    }
  }

  async function handleDownload(name) {
    setBusyName(name);
    try {
      const blob = await fetchFileBlob(name);
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = name;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    } catch {
      setError(`Could not download "${name}".`);
    } finally {
      setBusyName(null);
    }
  }

  return (
    <div>
      <div style={{ display: 'flex', alignItems: 'center', gap: 4, marginBottom: 16, fontSize: 13, flexWrap: 'wrap' }}>
        <span
          onClick={() => setPath([])}
          role="button" tabIndex={0}
          style={{ color: path.length === 0 ? P.officer900 : P.officer400, fontWeight: path.length === 0 ? 600 : 400, cursor: 'pointer' }}
        >
          All documents
        </span>
        {path.map((seg, i) => (
          <React.Fragment key={i}>
            <ChevronRight size={12} style={{ color: P.officer200 }} />
            <span
              onClick={() => setPath(path.slice(0, i + 1))}
              role="button" tabIndex={0}
              style={{ color: i === path.length - 1 ? P.officer900 : P.officer400, fontWeight: i === path.length - 1 ? 600 : 400, cursor: 'pointer', fontFamily: MONO }}
            >
              {seg}
            </span>
          </React.Fragment>
        ))}
      </div>

      {error && (
        <div style={{ padding: '10px 14px', marginBottom: 12, background: '#FEE2E2', color: '#991B1B', borderRadius: 6, fontSize: 12 }}>
          {error}
        </div>
      )}

      <div style={{ background: '#fff', border: `0.5px solid ${P.subtle}`, borderRadius: 10, overflow: 'hidden' }}>
        {loading ? (
          <div style={{ padding: 40, textAlign: 'center', color: P.officer400 }}>
            <Loader2 size={18} className="animate-spin" style={{ margin: '0 auto 8px' }} />
            <div style={{ fontSize: 12 }}>Loading…</div>
          </div>
        ) : sorted.length === 0 ? (
          <div style={{ padding: 40, textAlign: 'center', color: P.officer400, fontSize: 12 }}>
            No documents saved {path.length > 0 ? 'in this folder' : 'yet'}.
          </div>
        ) : (
          sorted.map((e) => (
            <div
              key={e.name}
              onClick={() => e.type === 'dir' && setPath([...path, e.name])}
              style={{
                display: 'flex', alignItems: 'center', gap: 10, padding: '11px 16px',
                borderBottom: `0.5px solid ${P.subtle}`, cursor: e.type === 'dir' ? 'pointer' : 'default', fontSize: 13,
              }}
            >
              {e.type === 'dir'
                ? <Folder size={15} style={{ color: P.officer400, flexShrink: 0 }} />
                : <FileText size={15} style={{ color: P.officer400, flexShrink: 0 }} />}
              <span style={{ flex: 1, minWidth: 0, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', fontFamily: e.type === 'dir' ? 'inherit' : MONO, color: P.officer900 }}>
                {e.name}
              </span>
              {e.type === 'dir' ? (
                <ChevronRight size={14} style={{ color: P.officer200, flexShrink: 0 }} />
              ) : (
                <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexShrink: 0 }}>
                  <span style={{ fontSize: 11, color: P.officer400, fontFamily: MONO }}>
                    {e.size != null ? `${Math.max(1, Math.round(e.size / 1024))} KB` : ''}
                  </span>
                  <button
                    onClick={(ev) => { ev.stopPropagation(); handleView(e.name); }}
                    disabled={busyName === e.name}
                    style={{ display: 'flex', alignItems: 'center', gap: 4, fontSize: 11, padding: '4px 9px', background: '#fff', color: P.alert, border: `0.5px solid ${P.officer200}`, borderRadius: 4 }}
                  >
                    <ExternalLink size={11} /> View
                  </button>
                  <button
                    onClick={(ev) => { ev.stopPropagation(); handleDownload(e.name); }}
                    disabled={busyName === e.name}
                    style={{ display: 'flex', alignItems: 'center', gap: 4, fontSize: 11, padding: '4px 9px', background: '#fff', color: P.officer600, border: `0.5px solid ${P.officer200}`, borderRadius: 4 }}
                  >
                    <Download size={11} /> Download
                  </button>
                </div>
              )}
            </div>
          ))
        )}
      </div>
    </div>
  );
}

function AuthorityTypesPanel({ types, onAdd, onDelete }) {
  const [input, setInput] = useState('');

  function submit() {
    if (!input.trim()) return;
    onAdd(input.trim());
    setInput('');
  }

  return (
    <div style={{ background: '#fff', border: `0.5px solid ${P.subtle}`, borderRadius: 8 }}>
      <div style={{ padding: '14px 16px', borderBottom: `0.5px solid ${P.subtle}` }}>
        <div style={{ fontSize: 10, letterSpacing: '0.18em', textTransform: 'uppercase', color: P.officer600, fontWeight: 500 }}>Authority types</div>
        <div style={{ fontSize: 11, color: P.officer400, marginTop: 2 }}>
          Classifies who's handling a case — LEA, MHA, Police Notice, Cyber Complaint, Bank Notice, etc. Agent 1 classifies every new extraction against whatever's registered here.
        </div>
      </div>
      <div style={{ padding: 16 }}>
        <div style={{ display: 'flex', gap: 8, marginBottom: 14 }}>
          <input
            value={input} onChange={(e) => setInput(e.target.value)}
            onKeyDown={(e) => e.key === 'Enter' && submit()}
            placeholder="e.g. RBI Ombudsman"
            style={{ flex: 1, border: `0.5px solid ${P.officer200}`, borderRadius: 6, padding: '8px 10px', fontSize: 13, outline: 'none' }}
          />
          <button
            onClick={submit}
            disabled={!input.trim()}
            style={{ fontSize: 12, fontWeight: 500, background: P.officer900, color: '#fff', borderRadius: 6, padding: '8px 18px', opacity: !input.trim() ? 0.5 : 1, display: 'flex', alignItems: 'center', gap: 6 }}
          >
            <Plus size={13} /> Add
          </button>
        </div>
        <div style={{ display: 'flex', flexWrap: 'wrap', gap: 8 }}>
          {types.map((t) => (
            <span key={t} style={{
              display: 'inline-flex', alignItems: 'center', gap: 6,
              padding: '6px 10px', background: P.officer50, borderRadius: 6, fontSize: 12, color: P.officer800,
            }}>
              {t}
              <button onClick={() => onDelete(t)} style={{ color: P.officer400, display: 'flex' }}><X size={12} /></button>
            </span>
          ))}
        </div>
      </div>
    </div>
  );
}

function MerchantsPanel({ merchants, onAdd, onUpdate, onDelete }) {
  const [showForm, setShowForm] = useState(false);
  const [name, setName] = useState('');
  const [merchantId, setMerchantId] = useState('');
  const [registerNo, setRegisterNo] = useState('');
  const [lienStatus, setLienStatus] = useState('None');
  const [claimant, setClaimant] = useState('');

  function reset() {
    setName(''); setMerchantId(''); setRegisterNo(''); setLienStatus('None'); setClaimant(''); setShowForm(false);
  }

  function submit() {
    if (!name.trim() || !merchantId.trim()) return;
    onAdd({ merchant_name: name.trim(), merchant_id: merchantId.trim(), register_number: registerNo.trim(), lien_status: lienStatus, claimant_name: claimant.trim() });
    reset();
  }

  return (
    <div style={{ background: '#fff', border: `0.5px solid ${P.subtle}`, borderRadius: 8 }}>
      <div style={{ padding: '14px 16px', borderBottom: `0.5px solid ${P.subtle}`, display: 'flex', alignItems: 'center', justifyContent: 'space-between' }}>
        <div>
          <div style={{ fontSize: 10, letterSpacing: '0.18em', textTransform: 'uppercase', color: P.officer600, fontWeight: 500 }}>Merchants</div>
          <div style={{ fontSize: 11, color: P.officer400, marginTop: 2 }}>Track merchant accounts, their registration, lien status, and who's claiming a disputed transaction.</div>
        </div>
        {!showForm && (
          <button
            onClick={() => setShowForm(true)}
            style={{ fontSize: 12, fontWeight: 500, background: P.officer900, color: '#fff', borderRadius: 6, padding: '8px 16px', display: 'flex', alignItems: 'center', gap: 6, flexShrink: 0 }}
          >
            <Plus size={13} /> Add merchant
          </button>
        )}
      </div>

      {showForm && (
        <div style={{ padding: 16, borderBottom: `0.5px solid ${P.subtle}`, background: '#FAFAF9' }}>
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 10, marginBottom: 10 }}>
            <div>
              <label style={{ display: 'block', fontSize: 9, letterSpacing: '0.14em', textTransform: 'uppercase', color: P.officer600, marginBottom: 4 }}>Merchant name *</label>
              <input value={name} onChange={(e) => setName(e.target.value)} style={{ width: '100%', border: `0.5px solid ${P.officer200}`, borderRadius: 4, padding: '6px 8px', fontSize: 13, outline: 'none' }} />
            </div>
            <div>
              <label style={{ display: 'block', fontSize: 9, letterSpacing: '0.14em', textTransform: 'uppercase', color: P.officer600, marginBottom: 4 }}>Merchant ID / VPA *</label>
              <input value={merchantId} onChange={(e) => setMerchantId(e.target.value)} style={{ width: '100%', border: `0.5px solid ${P.officer200}`, borderRadius: 4, padding: '6px 8px', fontSize: 13, outline: 'none', fontFamily: MONO }} />
            </div>
            <div>
              <label style={{ display: 'block', fontSize: 9, letterSpacing: '0.14em', textTransform: 'uppercase', color: P.officer600, marginBottom: 4 }}>Register number</label>
              <input value={registerNo} onChange={(e) => setRegisterNo(e.target.value)} placeholder="Optional" style={{ width: '100%', border: `0.5px solid ${P.officer200}`, borderRadius: 4, padding: '6px 8px', fontSize: 13, outline: 'none', fontFamily: MONO }} />
            </div>
            <div>
              <label style={{ display: 'block', fontSize: 9, letterSpacing: '0.14em', textTransform: 'uppercase', color: P.officer600, marginBottom: 4 }}>Lien status</label>
              <select value={lienStatus} onChange={(e) => setLienStatus(e.target.value)} style={{ width: '100%', border: `0.5px solid ${P.officer200}`, borderRadius: 4, padding: '6px 8px', fontSize: 13, outline: 'none', background: '#fff' }}>
                {MERCHANT_LIEN_STATUSES.map((s) => <option key={s} value={s}>{s}</option>)}
              </select>
            </div>
            <div style={{ gridColumn: '1 / -1' }}>
              <label style={{ display: 'block', fontSize: 9, letterSpacing: '0.14em', textTransform: 'uppercase', color: P.officer600, marginBottom: 4 }}>Claimant name</label>
              <input value={claimant} onChange={(e) => setClaimant(e.target.value)} placeholder="Who is claiming this transaction" style={{ width: '100%', border: `0.5px solid ${P.officer200}`, borderRadius: 4, padding: '6px 8px', fontSize: 13, outline: 'none' }} />
            </div>
          </div>
          <div style={{ display: 'flex', gap: 8 }}>
            <button onClick={reset} style={{ fontSize: 12, color: P.officer600, padding: '6px 12px' }}>Cancel</button>
            <button onClick={submit} disabled={!name.trim() || !merchantId.trim()} style={{ fontSize: 12, fontWeight: 500, background: P.officer900, color: '#fff', borderRadius: 5, padding: '6px 16px', opacity: (!name.trim() || !merchantId.trim()) ? 0.5 : 1 }}>
              Add merchant
            </button>
          </div>
        </div>
      )}

      {merchants.length === 0 ? (
        <div style={{ padding: 32, textAlign: 'center', color: P.officer400, fontSize: 13 }}>
          <BookOpen size={20} style={{ margin: '0 auto 8px', opacity: 0.5 }} />
          No merchants registered yet.
        </div>
      ) : (
        <div>
          {merchants.map((m) => (
            <MerchantRow key={m.id} merchant={m} onUpdate={(patch) => onUpdate(m.id, patch)} onDelete={() => onDelete(m.id)} />
          ))}
        </div>
      )}
    </div>
  );
}

function MerchantRow({ merchant, onUpdate, onDelete }) {
  const statusStyle = {
    None: { bg: P.officer50, fg: P.officer600 },
    Requested: { bg: '#FEF3C7', fg: '#92400E' },
    Active: { bg: '#FEE2E2', fg: '#991B1B' },
    Released: { bg: '#D1FAE5', fg: '#065F46' },
  }[merchant.lien_status] || { bg: P.officer50, fg: P.officer600 };

  return (
    <div style={{ padding: '12px 16px', borderBottom: `0.5px solid ${P.subtle}`, display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 12, flexWrap: 'wrap' }}>
      <div style={{ minWidth: 0, flex: 1 }}>
        <div style={{ display: 'flex', alignItems: 'baseline', gap: 8, flexWrap: 'wrap' }}>
          <span style={{ fontSize: 13, fontWeight: 500, color: P.officer900 }}>{merchant.merchant_name}</span>
          <span style={{ fontSize: 11, fontFamily: MONO, color: P.officer600 }}>{merchant.merchant_id}</span>
        </div>
        <div style={{ fontSize: 11, color: P.officer400, marginTop: 2, display: 'flex', gap: 10, flexWrap: 'wrap' }}>
          {merchant.register_number && <span>Reg: {merchant.register_number}</span>}
          {merchant.claimant_name && <span>Claimant: {merchant.claimant_name}</span>}
        </div>
      </div>
      <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexShrink: 0 }}>
        <select
          value={merchant.lien_status}
          onChange={(e) => onUpdate({ lien_status: e.target.value })}
          style={{
            fontSize: 11, fontWeight: 500, padding: '4px 8px', borderRadius: 6, border: 'none',
            background: statusStyle.bg, color: statusStyle.fg, outline: 'none',
          }}
        >
          {MERCHANT_LIEN_STATUSES.map((s) => <option key={s} value={s}>{s}</option>)}
        </select>
        <button onClick={onDelete} style={{ fontSize: 11, color: P.danger, display: 'flex', alignItems: 'center', gap: 4 }}>
          <Trash2 size={11} /> Remove
        </button>
      </div>
    </div>
  );
}

function SettingsCard({ title, subtitle, children, danger }) {
  return (
    <div style={{ background: '#fff', border: `0.5px solid ${danger ? P.danger + '33' : P.subtle}`, borderRadius: 8 }}>
      <div style={{ padding: '14px 16px', borderBottom: `0.5px solid ${danger ? P.danger + '22' : P.subtle}` }}>
        <div style={{ fontSize: 13, fontWeight: 500, color: danger ? P.danger : P.officer900 }}>{title}</div>
        {subtitle && <div style={{ fontSize: 11, color: P.officer400, marginTop: 2 }}>{subtitle}</div>}
      </div>
      {children}
    </div>
  );
}

function StatBlock({ label, value }) {
  return (
    <div style={{ textAlign: 'center', padding: '10px 8px', background: P.officer50, borderRadius: 6 }}>
      <div style={{ fontSize: 20, fontWeight: 600, color: P.officer900, fontFamily: MONO }}>{value}</div>
      <div style={{ fontSize: 10, color: P.officer600, marginTop: 2, letterSpacing: '0.05em', textTransform: 'uppercase' }}>{label}</div>
    </div>
  );
}

function ArchiveRow({ item, onDelete, onOpen }) {
  const hasAnyField = [item.fields.utr, item.fields.amount, item.fields.mobile_number, item.fields.city].some(Boolean);
  return (
    <div
      onClick={onOpen}
      className="ct-row"
      style={{ display: 'flex', alignItems: 'flex-start', gap: 12, padding: '10px 16px', borderBottom: `0.5px solid ${P.subtle}`, cursor: 'pointer' }}
    >
      <Paperclip size={12} style={{ color: P.officer400, marginTop: 3, flexShrink: 0 }} />
      <div style={{ flex: 1, minWidth: 0 }}>
        <div style={{ display: 'flex', alignItems: 'baseline', gap: 8, flexWrap: 'wrap' }}>
          <span style={{ fontFamily: MONO, fontSize: 12, color: P.officer900, overflow: 'hidden', textOverflow: 'ellipsis' }}>{item.filename}</span>
          <span style={{ fontFamily: MONO, fontSize: 10, color: P.officer400 }}>· {item.id}</span>
          <span style={{ fontSize: 10, color: P.officer400 }}>· {formatDate(item.archived_at)}</span>
        </div>
        <div style={{ marginTop: 4 }}>
          <DocumentTypeBadge type={item.document_type} reason={item.document_type_reason} size="small" />
        </div>
        {hasAnyField && (
          <div style={{ marginTop: 4, display: 'flex', gap: 12, flexWrap: 'wrap' }}>
            {item.fields.utr && <MiniKV label="UTR" value={item.fields.utr} />}
            {item.fields.amount != null && <MiniKV label="₹" value={Number(item.fields.amount).toLocaleString('en-IN')} />}
            {item.fields.mobile_number && <MiniKV label="Mob" value={item.fields.mobile_number} />}
            {item.fields.city && <MiniKV label="City" value={item.fields.city} />}
          </div>
        )}
        {!hasAnyField && (
          <div style={{ marginTop: 4, fontSize: 11, color: P.officer400 }}>No fields extracted.</div>
        )}
        {item.notes && (
          <div style={{ marginTop: 4, fontSize: 11, color: P.officer600, fontStyle: 'italic' }}>"{item.notes}"</div>
        )}
      </div>
      <div style={{ display: 'flex', gap: 6, flexShrink: 0 }} onClick={(e) => e.stopPropagation()}>
        <button
          onClick={onOpen}
          style={{ fontSize: 11, padding: '4px 10px', border: `0.5px solid ${P.officer200}`, borderRadius: 2, background: '#fff', color: P.officer800, display: 'flex', alignItems: 'center', gap: 4 }}
        >
          Open
        </button>
        <button
          onClick={onDelete}
          style={{ fontSize: 11, padding: '4px 10px', border: `0.5px solid ${P.subtle}`, borderRadius: 2, background: '#fff', color: P.danger, display: 'flex', alignItems: 'center', gap: 4 }}
        >
          <Trash2 size={11} />
        </button>
      </div>
    </div>
  );
}

function StatusPill({ status }) {
  const styles = {
    'Pending':          { bg: '#FEF3C7', fg: '#92400E', border: '#FDE68A' },
    'Investigation':    { bg: '#DBEAFE', fg: '#1E40AF', border: '#BFDBFE' },
    'Bank Follow-up':   { bg: '#E0E7FF', fg: '#3730A3', border: '#C7D2FE' },
    'Lien Marked':      { bg: '#FCE7F3', fg: '#9F1239', border: '#FBCFE8' },
    'NOC Received':     { bg: '#D1FAE5', fg: '#065F46', border: '#A7F3D0' },
    'Closed':           { bg: '#F1F5F9', fg: '#334155', border: '#E2E8F0' },
  }[status] || { bg: '#F1F5F9', fg: '#334155', border: '#E2E8F0' };
  return (
    <span style={{
      display: 'inline-block', padding: '3px 10px',
      background: styles.bg, color: styles.fg, border: `0.5px solid ${styles.border}`,
      borderRadius: 6, fontSize: 10, fontWeight: 700, letterSpacing: '0.04em', textTransform: 'uppercase',
      whiteSpace: 'nowrap',
    }}>{status}</span>
  );
}

function ApprovalPill({ status }) {
  const styles = {
    'Not reviewed':            { bg: '#F1F5F9', fg: '#64748B', border: '#E2E8F0' },
    'Pending Checker review':  { bg: '#FEF3C7', fg: '#92400E', border: '#FDE68A' },
    'Approved':                { bg: '#D1FAE5', fg: '#065F46', border: '#A7F3D0' },
    'Rejected':                { bg: '#FEE2E2', fg: '#991B1B', border: '#FECACA' },
  }[status] || { bg: '#F1F5F9', fg: '#64748B', border: '#E2E8F0' };
  return (
    <span style={{
      display: 'inline-block', padding: '3px 10px',
      background: styles.bg, color: styles.fg, border: `0.5px solid ${styles.border}`,
      borderRadius: 6, fontSize: 10, fontWeight: 700, letterSpacing: '0.04em', textTransform: 'uppercase',
      whiteSpace: 'nowrap',
    }}>{status}</span>
  );
}

/**
 * Per-file document classification badge — shown on an individual file entry
 * (RecordDetail's attached files list, Archive rows, batch review previews),
 * never in the master list view. A case can hold several files of different
 * types (original complaint, later closure notice, evidence) and each file
 * carries its own classification independently.
 */
function DocumentTypeBadge({ type, reason, size = 'normal' }) {
  if (!type) {
    return (
      <span style={{
        display: 'inline-flex', alignItems: 'center', gap: 3,
        padding: size === 'small' ? '1px 7px' : '2px 8px',
        background: '#F1F5F9', color: P.officer400,
        borderRadius: 8, fontSize: size === 'small' ? 9 : 10, fontWeight: 500,
        whiteSpace: 'nowrap', fontStyle: 'italic',
      }} title="Not classified">Unclassified</span>
    );
  }
  const style = DOCUMENT_TYPE_STYLES[type] || DOCUMENT_TYPE_STYLES['Unknown'];
  return (
    <span
      style={{
        display: 'inline-flex', alignItems: 'center', gap: 3,
        padding: size === 'small' ? '1px 7px' : '2px 8px',
        background: style.bg, color: style.fg,
        borderRadius: 8, fontSize: size === 'small' ? 9 : 10, fontWeight: 500,
        whiteSpace: 'nowrap',
      }}
      title={reason || type}
    >
      <FileText size={size === 'small' ? 9 : 10} /> {type}
    </span>
  );
}
