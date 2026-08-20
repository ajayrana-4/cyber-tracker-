// Minimal proxy so the frontend never needs to hold a real API key. The key
// lives ONLY here, in a server-side environment variable — never in the
// built frontend JS, which anyone can view via browser dev tools / view
// source.
//
// Run with: node server.js   (after `npm install` in this /server folder)
// Requires an OPENAI_API_KEY environment variable — see .env.example.

require('dotenv').config();
const express = require('express');
const cors = require('cors');
const fs = require('fs/promises');
const fsSync = require('fs'); // only for the one-off existsSync check when serving dist/
const path = require('path');

const app = express();
app.use(cors()); // permissive by default — tighten to your actual domain in production, see README
// OLD: app.use(express.json({ limit: '15mb' }));
// NEW — 40mb. A scanned PDF now travels as base64 page images rendered at
// 2200px (see the PDF routing section in src/App.jsx), which is several times
// larger than the source PDF was. 15mb was enough for the PDF, not for the
// images that replace it.
app.use(express.json({ limit: '40mb' })); // generous limit since documents get base64-embedded in requests

const PORT = process.env.PORT || 8787;

// ============================================================================
// Local file storage — saves each case's attached documents to a real
// Year/Month/ComplaintNo folder on disk, mirroring the convention already
// used by the frontend's ZIP export and Excel hyperlink (see caseFolderPath()
// in src/App.jsx — this is that placeholder path made real).
//
// Fixed default: C:\Complaints — same predictable location on every
// Windows machine regardless of where the project itself is cloned, so
// every teammate finds their saved case files in the same place. Created
// automatically (mkdir -p equivalent) on first save; no manual setup
// required. Override with FILES_ROOT in server/.env for a different
// drive/path.
// ============================================================================
const FILES_ROOT = process.env.FILES_ROOT
  ? path.resolve(process.env.FILES_ROOT)
  : 'C:\\Complaints';

// Strips characters that are invalid (or risky) in a filesystem path segment,
// and collapses '.'/'..' so a segment can never escape FILES_ROOT.
function sanitizeSegment(segment) {
  const cleaned = String(segment || '').replace(/[\\/:*?"<>|]/g, '-').trim();
  if (!cleaned || cleaned === '.' || cleaned === '..') return 'unknown';
  return cleaned;
}

// Frontend sends { folderPath: "2026/Aug/32902260012534", filename, data },
// where folderPath is caseFolderPath(record) — the same string already used
// to build the ZIP export and Excel hyperlink, so all three stay in sync.
app.post('/api/files/save', async (req, res) => {
  const { folderPath, filename, data } = req.body;
  if (!folderPath || !filename || !data) {
    return res.status(400).json({ error: 'Missing folderPath, filename, or data (base64 file content).' });
  }
  try {
    const segments = String(folderPath).split('/').map(sanitizeSegment);
    const dir = path.join(FILES_ROOT, ...segments);
    // Defense in depth — sanitizeSegment already blocks '..', this just
    // guarantees the resolved path never ends up outside FILES_ROOT.
    if (!dir.startsWith(FILES_ROOT)) {
      return res.status(400).json({ error: 'Invalid folderPath.' });
    }
    await fs.mkdir(dir, { recursive: true });
    const filePath = path.join(dir, sanitizeSegment(filename));
    await fs.writeFile(filePath, Buffer.from(data, 'base64'));
    res.json({ ok: true, path: path.relative(FILES_ROOT, filePath) });
  } catch (err) {
    console.error('File save error:', err);
    res.status(500).json({ error: 'Failed to save file to disk', detail: String(err) });
  }
});

// ============================================================================
// Documents browser — read-only endpoints powering the app's "Documents" tab,
// which lets any user navigate the same Year/Month/ComplaintNo tree that
// /api/files/save writes to (rather than only viewing a file already attached
// to a case record loaded into that browser's memory).
// ============================================================================

// Extension -> Content-Type for /api/files/download below. Anything not
// listed still downloads/opens fine as generic binary.
const MIME_TYPES = {
  '.pdf': 'application/pdf', '.png': 'image/png', '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg', '.gif': 'image/gif', '.webp': 'image/webp', '.txt': 'text/plain',
};

// Turns a "2023/Aug/20248230024986" style query param into a resolved path
// under FILES_ROOT, reusing the same per-segment sanitizing as
// /api/files/save so this can never read outside FILES_ROOT. Returns null on
// an invalid path.
function resolveUnderFilesRoot(relativePath) {
  const segments = String(relativePath || '').split('/').filter(Boolean).map(sanitizeSegment);
  const resolved = path.join(FILES_ROOT, ...segments);
  return resolved.startsWith(FILES_ROOT) ? resolved : null;
}

// Lists one level of the tree: years at the root (?path= or omitted), months
// inside a year (?path=2023), complaint numbers inside a month
// (?path=2023/Aug), files inside a complaint folder (?path=2023/Aug/12345).
// The frontend decides display order (e.g. calendar month order) — this just
// reports what's actually on disk.
app.get('/api/files/list', async (req, res) => {
  const dir = resolveUnderFilesRoot(req.query.path);
  if (dir === null) return res.status(400).json({ error: 'Invalid path.' });
  try {
    const dirEntries = await fs.readdir(dir, { withFileTypes: true });
    const entries = await Promise.all(dirEntries.map(async (e) => {
      if (e.isDirectory()) return { name: e.name, type: 'dir' };
      const stat = await fs.stat(path.join(dir, e.name));
      return { name: e.name, type: 'file', size: stat.size };
    }));
    res.json({ ok: true, entries });
  } catch (err) {
    // Nothing saved at this level yet — an empty folder, not an error.
    if (err.code === 'ENOENT') return res.json({ ok: true, entries: [] });
    console.error('File list error:', err);
    res.status(500).json({ error: 'Failed to list files', detail: String(err) });
  }
});

// Serves one file's bytes for the Documents tab's View/Download buttons.
// ?path=2023/Aug/12345/12345_complaint_copy.pdf
app.get('/api/files/download', async (req, res) => {
  const filePath = resolveUnderFilesRoot(req.query.path);
  if (filePath === null) return res.status(400).json({ error: 'Invalid path.' });
  try {
    const data = await fs.readFile(filePath);
    res.type(MIME_TYPES[path.extname(filePath).toLowerCase()] || 'application/octet-stream');
    res.send(data);
  } catch (err) {
    if (err.code === 'ENOENT') return res.status(404).json({ error: 'File not found.' });
    console.error('File download error:', err);
    res.status(500).json({ error: 'Failed to read file', detail: String(err) });
  }
});

// ============================================================================
// Shared storage — replaces the browser-local localStorage that case data
// used to live in, so every user of this server sees the same records.
// Backed by MySQL (see db.js). The frontend calls these via
// src/storage-shim.js; App.jsx itself is unchanged.
//
// NOTE: documents are NOT stored here — they remain real files on disk under
// FILES_ROOT, served by the /api/files/* endpoints above.
// ============================================================================
const db = require('./db');

// Guard so a missing/unreachable DATABASE_URL gives a clear message rather
// than an opaque crash, and never takes down the AI or file endpoints.
function requireDb(res) {
  if (!db.isConfigured()) {
    res.status(500).json({ error: 'Server is not configured with a DATABASE_URL.' });
    return false;
  }
  return true;
}

// `shared` mirrors the original window.storage API's namespacing. The app
// only uses personal keys today, but the flag is kept so behaviour matches.
function isShared(req) {
  return req.query.shared === 'true' || req.body?.shared === true;
}

app.get('/api/storage/list', async (req, res) => {
  if (!requireDb(res)) return;
  try {
    const keys = await db.listKeys(req.query.prefix || '', isShared(req));
    res.json({ ok: true, keys });
  } catch (err) {
    console.error('Storage list error:', err);
    res.status(500).json({ error: 'Failed to list keys', detail: String(err) });
  }
});

app.get('/api/storage/:key', async (req, res) => {
  if (!requireDb(res)) return;
  try {
    const value = await db.getValue(req.params.key, isShared(req));
    // null (rather than 404) mirrors localStorage.getItem's "not set yet",
    // which the app already treats as "nothing saved".
    res.json({ ok: true, value });
  } catch (err) {
    console.error('Storage get error:', err);
    res.status(500).json({ error: 'Failed to read value', detail: String(err) });
  }
});

app.put('/api/storage/:key', async (req, res) => {
  if (!requireDb(res)) return;
  try {
    await db.setValue(req.params.key, req.body.value, isShared(req));
    res.json({ ok: true });
  } catch (err) {
    console.error('Storage set error:', err);
    res.status(500).json({ error: 'Failed to save value', detail: String(err) });
  }
});

// ---- Cases: one row per case (see the block comment in db.js) ------------
// Saving a case now touches only that case's row, so two people saving
// different cases can no longer overwrite each other. The five small config
// keys stay on /api/storage/* above, unchanged.

// Without ?since= this returns every case (the initial page load). With
// ?since=<timestamp from a previous response> it returns only what changed —
// the live-sync poll — plus the ids of anything deleted meanwhile.
app.get('/api/cases', async (req, res) => {
  if (!requireDb(res)) return;
  try {
    const result = req.query.since
      ? await db.getChangedSince(req.query.since)
      : await db.getAllCases();
    res.json({ ok: true, ...result });
  } catch (err) {
    console.error('Cases list error:', err);
    res.status(500).json({ error: 'Failed to load cases', detail: String(err) });
  }
});

// Body: { record, version }. `version` is what the client last saw for this
// case; omit it for a brand-new case. A 409 means someone else saved first —
// the response carries their current version so the client can show both and
// let the user decide, rather than one side silently winning.
app.put('/api/cases/:id', async (req, res) => {
  if (!requireDb(res)) return;
  const { record, version } = req.body;
  if (!record || record.id !== req.params.id) {
    return res.status(400).json({ error: 'Missing record, or its id does not match the URL.' });
  }
  try {
    const result = await db.saveCase(record, version ?? null);
    if (!result.ok) {
      return res.status(409).json({
        conflict: true,
        current: result.current,   // null if the case was deleted by someone else
        version: result.version,
      });
    }
    res.json({ ok: true, version: result.version });
  } catch (err) {
    console.error('Case save error:', err);
    res.status(500).json({ error: 'Failed to save case', detail: String(err) });
  }
});

app.delete('/api/cases/:id', async (req, res) => {
  if (!requireDb(res)) return;
  try {
    res.json({ ok: true, deleted: await db.deleteCase(req.params.id) });
  } catch (err) {
    console.error('Case delete error:', err);
    res.status(500).json({ error: 'Failed to delete case', detail: String(err) });
  }
});

app.delete('/api/storage/:key', async (req, res) => {
  if (!requireDb(res)) return;
  try {
    const deleted = await db.deleteValue(req.params.key, isShared(req));
    res.json({ ok: true, deleted });
  } catch (err) {
    console.error('Storage delete error:', err);
    res.status(500).json({ error: 'Failed to delete value', detail: String(err) });
  }
});

// ============================================================================
// ORIGINAL — Anthropic (Claude) proxy. Commented out while trying OpenAI.
// To revert: uncomment this block, delete the OpenAI section below, and set
// ANTHROPIC_API_KEY instead of OPENAI_API_KEY in server/.env.
// ============================================================================
// const ANTHROPIC_API_KEY = process.env.ANTHROPIC_API_KEY;
//
// if (!ANTHROPIC_API_KEY) {
//   console.error('\n⚠️  ANTHROPIC_API_KEY is not set. Every request to /api/claude will fail until it is.\n' +
//     '   Set it as a real environment variable before starting this server — see .env.example.\n');
// }
//
// app.post('/api/claude', async (req, res) => {
//   if (!ANTHROPIC_API_KEY) {
//     return res.status(500).json({ error: 'Server is not configured with an ANTHROPIC_API_KEY.' });
//   }
//   try {
//     const response = await fetch('https://api.anthropic.com/v1/messages', {
//       method: 'POST',
//       headers: {
//         'Content-Type': 'application/json',
//         'x-api-key': ANTHROPIC_API_KEY,
//         'anthropic-version': '2023-06-01',
//       },
//       body: JSON.stringify(req.body),
//     });
//     const data = await response.json();
//     res.status(response.status).json(data);
//   } catch (err) {
//     console.error('Claude proxy error:', err);
//     res.status(502).json({ error: 'Failed to reach Anthropic API', detail: String(err) });
//   }
// });

// ============================================================================
// NEW — OpenAI proxy
// ============================================================================
const API_KEY = process.env.OPENAI_API_KEY;

if (!API_KEY) {
  console.error('\n⚠️  OPENAI_API_KEY is not set. Every request to /api/openai/* will fail until it is.\n' +
    '   Set it as a real environment variable before starting this server — see .env.example.\n');
}

// Per-1M-token prices in USD. Update if the model or OpenAI's rates change.
const PRICING = {
  'gpt-4o': { input: 2.50, output: 10.00 },
  'gpt-4o-mini': { input: 0.15, output: 0.60 },
};
let totalCostUsd = 0; // running total for this server process — resets on restart

let callCount = 0;

// Describes the user content blocks without dumping base64 into the terminal.
function summarizeContent(content) {
  if (typeof content === 'string') return `text (${content.length} chars)`;
  if (!Array.isArray(content)) return '(unknown)';
  return content.map((b) => {
    if (b.type === 'text') return `text(${b.text.length} chars)`;
    if (b.type === 'image_url') return `image(~${Math.round((b.image_url?.url?.length || 0) * 0.75 / 1024)} KB)`;
    if (b.type === 'file') return `pdf(file_id=${b.file?.file_id})`;
    return b.type;
  }).join(', ');
}

// Chat Completions proxy — the frontend sends { model, max_tokens, messages }
// in OpenAI's shape (system/user messages, image_url / file content blocks).
app.post('/api/openai/chat', async (req, res) => {
  if (!API_KEY) {
    return res.status(500).json({ error: 'Server is not configured with an OPENAI_API_KEY.' });
  }

  // `_label` is added by the frontend purely so this log can name which agent
  // made the call. OpenAI doesn't know that field, so strip it before sending.
  const { _label: label = 'LLM', ...payload } = req.body;
  const n = ++callCount;
  const startedAt = Date.now();

  const systemMsg = (payload.messages || []).find((m) => m.role === 'system');
  const userMsg = (payload.messages || []).find((m) => m.role === 'user');

  console.log(`\n┌─ #${n} ${label} ─────────────────────────────────`);
  console.log(`│ API      : POST https://api.openai.com/v1/chat/completions`);
  console.log(`│ Model    : ${payload.model}   (max output ${payload.max_tokens} tokens)`);
  console.log(`│ System   : ${systemMsg ? systemMsg.content.length + ' chars of instructions' : '(none)'}`);
  console.log(`│ Input    : ${userMsg ? summarizeContent(userMsg.content) : '(none)'}`);

  try {
    const response = await fetch('https://api.openai.com/v1/chat/completions', {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        'Authorization': `Bearer ${API_KEY}`,
      },
      body: JSON.stringify(payload),
    });
    const data = await response.json();
    const ms = Date.now() - startedAt;

    if (data.error) {
      console.log(`│ ❌ ERROR : ${response.status} — ${data.error.message}`);
      console.log(`└────────────────────────────────────────────────\n`);
      return res.status(response.status).json(data);
    }

    const out = data.choices?.[0]?.message?.content || '';
    console.log(`│ Output   : ${out.length} chars, finish=${data.choices?.[0]?.finish_reason}  (${ms} ms)`);
    console.log(`│ Returned : ${out.replace(/\s+/g, ' ').slice(0, 300)}${out.length > 300 ? '…' : ''}`);

    if (data.usage) {
      const rates = PRICING[data.model] || PRICING[payload.model] || PRICING['gpt-4o'];
      const inCost = (data.usage.prompt_tokens / 1_000_000) * rates.input;
      const outCost = (data.usage.completion_tokens / 1_000_000) * rates.output;
      const cost = inCost + outCost;
      totalCostUsd += cost;
      console.log(`│ Tokens   : input=${data.usage.prompt_tokens} ($${inCost.toFixed(5)})  output=${data.usage.completion_tokens} ($${outCost.toFixed(5)})  total=${data.usage.total_tokens}`);
      // Uses callCount (the running total), not n (this call's own index) —
      // with concurrent calls the one that finishes last would otherwise
      // report a lower count than had actually been made.
      console.log(`│ Cost     : $${cost.toFixed(5)}  →  session total $${totalCostUsd.toFixed(5)} across ${callCount} call(s)`);
    }
    console.log(`└────────────────────────────────────────────────\n`);

    res.status(response.status).json(data);
  } catch (err) {
    console.log(`│ ❌ NETWORK ERROR: ${err}`);
    console.log(`└────────────────────────────────────────────────\n`);
    res.status(502).json({ error: 'Failed to reach OpenAI API', detail: String(err) });
  }
});

// File upload proxy — OpenAI's Chat Completions API needs PDFs uploaded to
// the Files API first, then referenced by file_id (unlike Claude, which
// takes inline base64 PDFs directly in the message content).
app.post('/api/openai/files', async (req, res) => {
  if (!API_KEY) {
    return res.status(500).json({ error: 'Server is not configured with an OPENAI_API_KEY.' });
  }
  const { media_type, data } = req.body;
  if (!data) {
    return res.status(400).json({ error: 'Missing "data" (base64 file content) in request body.' });
  }
  try {
    const bytes = Buffer.from(data, 'base64');
    console.log(`\n┌─ FILE UPLOAD ──────────────────────────────────`);
    console.log(`│ API   : POST https://api.openai.com/v1/files`);
    console.log(`│ Why   : OpenAI can't read inline PDFs — it must be uploaded first, then referenced by file_id`);
    console.log(`│ File  : ${media_type || 'unknown type'}, ${(bytes.length / 1024).toFixed(1)} KB`);

    const form = new FormData();
    form.append('purpose', 'user_data');
    form.append('file', new Blob([bytes], { type: media_type || 'application/octet-stream' }), 'upload.pdf');

    const response = await fetch('https://api.openai.com/v1/files', {
      method: 'POST',
      headers: { 'Authorization': `Bearer ${API_KEY}` },
      body: form,
    });
    const uploaded = await response.json();
    if (!response.ok) {
      console.log(`│ ❌ ERROR: ${response.status} — ${uploaded.error?.message || 'upload failed'}`);
      console.log(`└────────────────────────────────────────────────\n`);
      return res.status(response.status).json(uploaded);
    }
    console.log(`│ ✅ OK  : file_id=${uploaded.id}  (free — uploads are not billed as tokens)`);
    console.log(`└────────────────────────────────────────────────\n`);
    res.json({ file_id: uploaded.id });
  } catch (err) {
    console.log(`│ ❌ NETWORK ERROR: ${err}`);
    console.log(`└────────────────────────────────────────────────\n`);
    res.status(502).json({ error: 'Failed to reach OpenAI Files API', detail: String(err) });
  }
});

// OLD: app.get('/api/health', (req, res) => res.json({ ok: true, apiKeyConfigured: !!API_KEY }));
// NEW — also reports whether the database is configured, so a misconfigured
// DATABASE_URL is visible from one request instead of only when a save fails.
app.get('/api/health', (req, res) => res.json({
  ok: true,
  apiKeyConfigured: !!API_KEY,
  databaseConfigured: db.isConfigured(),
}));

// ============================================================================
// Serve the built frontend (production)
// ============================================================================
// In development the frontend is served by Vite on port 5173, which proxies
// /api/* to this server. Vite's dev server is not meant for production and
// does not survive a reboot, so in production this same process serves the
// built files from ../dist instead — one process, one port, and one Windows
// service to set up rather than two.
//
// Registered last, after every /api route, so it can never shadow them.
// Silently skipped when dist/ does not exist (i.e. during development, before
// `npm run build`), leaving the dev setup exactly as it was.
const DIST_DIR = path.join(__dirname, '..', 'dist');
if (fsSync.existsSync(path.join(DIST_DIR, 'index.html'))) {
  app.use(express.static(DIST_DIR));
  // Single-page app: any non-/api path returns index.html, so a deep link
  // like /?documents=2024/Aug/123 works on a fresh page load.
  app.get(/^(?!\/api\/).*/, (req, res) => res.sendFile(path.join(DIST_DIR, 'index.html')));
  console.log(`Serving the built frontend from ${DIST_DIR}`);
} else {
  console.log('No dist/ build found — running API only.\n' +
    '   For production: run "npm run build" in the project root, then restart.\n' +
    '   For development: use "npm run dev" (Vite serves the frontend on :5173).');
}

// app.listen(PORT, () => {
//   console.log(`OpenAI API proxy listening on http://localhost:${PORT}`);
// });
app.listen(PORT, "0.0.0.0", async () => {
    console.log(`OpenAI API proxy listening on http://0.0.0.0:${PORT}`);
    // Creates storage_kv on first run. Failure is logged, not fatal — the AI
    // and file endpoints stay usable even if MySQL is down or not set up
    // yet, matching how a missing OPENAI_API_KEY is handled above.
    if (db.isConfigured()) {
      try {
        await db.ensureSchema();
        console.log('MySQL connected — shared storage ready.');
      } catch (err) {
        // Distinguish "can't talk to the database at all" from "connected, but
        // this account may not create tables" — the latter is expected and
        // harmless when a DBA provisioned the schema with schema.sql and the
        // app runs on a least-privilege account.
        if (err.code === 'ER_TABLEACCESS_DENIED_ERROR' || err.code === 'ER_DBACCESS_DENIED_ERROR') {
          console.error('⚠️  Connected, but this database user lacks the rights to create/alter tables.\n' +
            '   If the schema was already created (see server/schema.sql), this is safe to ignore.\n' +
            '   If not, run schema.sql as an admin user first. Detail:', err.message);
        } else {
          console.error('⚠️  MySQL not reachable — /api/storage/* will fail:', err.message);
        }
      }
    } else {
      console.error('⚠️  DATABASE_URL is not set — /api/storage/* will fail until it is.');
    }
});