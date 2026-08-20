// MySQL storage — the server-side half of moving case data off each user's
// browser and onto one shared database.
//
// WHY THIS EXISTS
// Until now every save went to the browser's own localStorage (see
// src/storage-shim.js), which meant each teammate had their own private,
// disconnected copy of the data. This module backs those same reads/writes
// with MySQL instead, so everyone hitting the same server sees the same
// records.
//
// WHAT IS *NOT* STORED HERE
// The uploaded documents themselves. Those stay as real files on disk under
// FILES_ROOT (C:\Complaints\Year\Month\ComplaintNo\...), written by
// /api/files/save and browsed via /api/files/list. Some are several MB each;
// putting them in the database would bloat every backup for no benefit. This
// table only ever holds the small, structured, extracted fields.
//
// SHAPE
// One generic key/value table mirroring the get/set/delete/list API the app
// already calls, so App.jsx itself needs no changes — only the shim does.
// The six keys in use: complaints-all, archive-all, merchants-all,
// company-accounts, authority-types, settings-sensitivity.

const mysql = require('mysql2/promise');

const DATABASE_URL = process.env.DATABASE_URL;

// Created even when DATABASE_URL is missing — the pool connects lazily, so
// the server still starts and /api/openai/* and /api/files/* keep working.
// Only /api/storage/* fails, with a clear error, until it is configured.
const pool = DATABASE_URL ? mysql.createPool(DATABASE_URL) : null;

function isConfigured() {
  return pool !== null;
}

// Called once at startup. Safe to re-run — CREATE TABLE IF NOT EXISTS means
// an existing database is left untouched, so no migration step is needed.
//
// Two MySQL-specific choices worth noting:
//  - `key` is a reserved word in MySQL, hence the backticks throughout.
//  - value is LONGTEXT, not TEXT. MySQL's TEXT caps at 64KB, which the
//    complaints-all JSON array would exceed with a few hundred cases.
// Reading information_schema needs no special privilege — it only ever shows
// objects the connected user can already see.
async function tableExists(name) {
  const [rows] = await pool.query(
    'SELECT COUNT(*) AS n FROM information_schema.tables WHERE table_schema = DATABASE() AND table_name = ?',
    [name]
  );
  return rows[0].n > 0;
}

async function columnExists(table, column) {
  const [rows] = await pool.query(
    'SELECT COUNT(*) AS n FROM information_schema.columns WHERE table_schema = DATABASE() AND table_name = ? AND column_name = ?',
    [table, column]
  );
  return rows[0].n > 0;
}

/**
 * Brings the schema up to date, creating only what is genuinely missing.
 *
 * Deliberately checks information_schema before issuing any DDL, rather than
 * relying on CREATE TABLE IF NOT EXISTS. MySQL evaluates privileges BEFORE it
 * evaluates IF NOT EXISTS, so a restricted application user (SELECT/INSERT/
 * UPDATE/DELETE only — the recommended production setup, see schema.sql) gets
 * "CREATE command denied" even when the statement would do nothing at all.
 *
 * With these checks, a database provisioned in advance by a DBA means the app
 * issues no DDL whatsoever and starts cleanly on a least-privilege account.
 * A database that does not exist yet is still created automatically, so local
 * development needs no setup step.
 */
async function ensureSchema() {
  if (!(await tableExists('storage_kv'))) {
    await createStorageKvTable();
  }
  if (!(await tableExists('cases'))) {
    await createCasesTable();
  } else {
    // Only reached on databases created before these columns existed.
    if (!(await columnExists('cases', 'version'))) {
      await pool.query('ALTER TABLE cases ADD COLUMN version INT NOT NULL DEFAULT 1');
      console.log('Added version column to cases (optimistic locking enabled).');
    }
    if (!(await columnExists('cases', 'deleted_at'))) {
      await pool.query('ALTER TABLE cases ADD COLUMN deleted_at TIMESTAMP NULL DEFAULT NULL');
      console.log('Added deleted_at column to cases (live sync enabled).');
    }
  }
  await migrateCasesFromBlob();
}

async function createStorageKvTable() {
  await pool.query(`
    CREATE TABLE IF NOT EXISTS storage_kv (
      \`key\`     VARCHAR(255) NOT NULL,
      shared     BOOLEAN      NOT NULL DEFAULT false,
      value      LONGTEXT,
      updated_at TIMESTAMP    NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
      PRIMARY KEY (\`key\`, shared)
    )
  `);
}

// One row per case — see the block comment above getAllCases().
// Identity/filter fields are promoted to real indexed columns; everything
// else stays in `data` as JSON so the app's record shape is unchanged.
async function createCasesTable() {
  await pool.query(`
    CREATE TABLE IF NOT EXISTS cases (
      id             VARCHAR(64)  NOT NULL,
      unique_id      INT,
      complaint_no   VARCHAR(64),
      complaint_date DATE,
      year           INT,
      month          INT,
      archived       BOOLEAN      NOT NULL DEFAULT false,
      data           LONGTEXT     NOT NULL,
      version        INT          NOT NULL DEFAULT 1,
      deleted_at     TIMESTAMP    NULL DEFAULT NULL,
      updated_at     TIMESTAMP    NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
      PRIMARY KEY (id),
      INDEX idx_complaint_no (complaint_no),
      INDEX idx_year_month (year, month),
      INDEX idx_updated_at (updated_at)
    )
  `);
}

// ============================================================================
// Cases — one row per case.
// ============================================================================
// The storage_kv row `complaints-all` held EVERY case as a single JSON blob,
// so saving anything rewrote all of them. Two people (or two browser tabs)
// saving from state loaded at different times meant the later write silently
// destroyed the earlier one's cases — the classic lost update.
//
// One row per case removes that: saving a case touches only its own row, so
// concurrent saves of different cases cannot collide regardless of timing.
//
// storage_kv is still used for the small config keys (archive, merchants,
// company accounts, authority types, settings), which are not subject to the
// same race and are left exactly as they were.

// MySQL DATE rejects '' and malformed values, and the extractor can produce
// either, so anything that isn't a clean YYYY-MM-DD is stored as NULL. The
// original value is still present inside `data`; these columns exist only for
// indexing and querying.
function toDateOrNull(v) {
  return /^\d{4}-\d{2}-\d{2}$/.test(String(v || '')) ? v : null;
}

function toIntOrNull(v) {
  return Number.isFinite(Number(v)) && v !== null && v !== '' ? Number(v) : null;
}

async function getAllCases() {
  // unique_id ASC matches the order the app previously got from the JSON
  // array, so Master data's default ordering is unchanged.
  const [rows] = await pool.query(
    'SELECT data, version FROM cases WHERE deleted_at IS NULL ORDER BY unique_id IS NULL, unique_id, id'
  );
  return {
    records: rows.map((r) => JSON.parse(r.data)),
    // Kept alongside the records rather than inside them: a version bump must
    // never make a record look "changed" to the client's save-diff, which
    // compares records by value.
    versions: Object.fromEntries(rows.map((r) => [JSON.parse(r.data).id, r.version])),
    now: await serverNow(),
  };
}

// The client passes this back as `since` on its next poll. Taken from the
// database rather than the browser so clock differences between machines
// cannot cause changes to be missed.
async function serverNow() {
  // DATE_FORMAT, not CURRENT_TIMESTAMP on its own: a bare timestamp comes back
  // as a JS Date, which serialises to UTC ("...Z") and is then compared against
  // updated_at values stored in the database's LOCAL time. That offset made
  // every poll match every row. Returning a plain 'YYYY-MM-DD HH:MM:SS' string
  // keeps the value in the database's own frame of reference all the way
  // round-trip, so the comparison is exact.
  const [[row]] = await pool.query("SELECT DATE_FORMAT(CURRENT_TIMESTAMP, '%Y-%m-%d %H:%i:%s') AS now");
  return row.now;
}

/**
 * Everything that changed at or after `since`, for the live-sync poll.
 *
 * Uses >= rather than > because TIMESTAMP has one-second resolution: with >,
 * a second change landing in the same second as the previous poll would be
 * missed forever. >= can re-send a row occasionally, which is harmless since
 * applying the same record twice changes nothing.
 *
 * Soft-deleted rows are reported separately so other browsers know to drop
 * them — a hard delete would leave nothing to report, and every other session
 * would keep showing a case that no longer exists.
 */
async function getChangedSince(since) {
  const [rows] = await pool.query(
    'SELECT data, version, deleted_at FROM cases WHERE updated_at >= ? ORDER BY unique_id IS NULL, unique_id, id',
    [since]
  );
  const live = rows.filter((r) => r.deleted_at === null);
  return {
    records: live.map((r) => JSON.parse(r.data)),
    versions: Object.fromEntries(live.map((r) => [JSON.parse(r.data).id, r.version])),
    deletedIds: rows.filter((r) => r.deleted_at !== null).map((r) => JSON.parse(r.data).id),
    now: await serverNow(),
  };
}

// Soft-deleted rows read as "gone" everywhere, so a case another user deleted
// still reports as deleted during conflict resolution rather than being
// silently resurrected by a stale save.
async function getCase(id) {
  const [rows] = await pool.query('SELECT data, version FROM cases WHERE id = ? AND deleted_at IS NULL', [id]);
  if (rows.length === 0) return null;
  return { record: JSON.parse(rows[0].data), version: rows[0].version };
}

function caseColumns(record) {
  return [
    toIntOrNull(record.unique_id),
    record.complaint_no || null,
    toDateOrNull(record.complaint_date),
    toIntOrNull(record.year),
    toIntOrNull(record.month),
    !!record.archived,
    JSON.stringify(record),
  ];
}

/**
 * Optimistic-locking save.
 *
 * `expectedVersion` is the version the client had when it loaded this case.
 * The UPDATE only matches while the row is still at that version, so if
 * someone else saved in the meantime it affects 0 rows and we report a
 * conflict along with the current server state — instead of silently
 * overwriting their work, which is what an unconditional upsert did.
 *
 * expectedVersion == null means "this is a new case": an INSERT that fails if
 * the id already exists (also reported as a conflict).
 */
async function saveCase(record, expectedVersion) {
  if (expectedVersion == null) {
    try {
      await pool.query(
        `INSERT INTO cases (id, unique_id, complaint_no, complaint_date, year, month, archived, data)
         VALUES (?, ?, ?, ?, ?, ?, ?, ?)`,
        [record.id, ...caseColumns(record)]
      );
      return { ok: true, version: 1 };
    } catch (err) {
      if (err.code !== 'ER_DUP_ENTRY') throw err;
      const current = await getCase(record.id);
      return { ok: false, conflict: true, current: current?.record ?? null, version: current?.version ?? null };
    }
  }

  const [result] = await pool.query(
    `UPDATE cases
        SET unique_id = ?, complaint_no = ?, complaint_date = ?, year = ?, month = ?, archived = ?, data = ?,
            version = version + 1
      WHERE id = ? AND version = ? AND deleted_at IS NULL`,
    [...caseColumns(record), record.id, expectedVersion]
  );

  if (result.affectedRows === 0) {
    // Either someone else saved (version moved on) or the case was deleted.
    const current = await getCase(record.id);
    return { ok: false, conflict: true, current: current?.record ?? null, version: current?.version ?? null };
  }
  return { ok: true, version: expectedVersion + 1 };
}

// Used by the blob migration only, where there is no concurrency to guard
// against and versions all start at 1.
async function upsertCase(record) {
  const cols = caseColumns(record);
  await pool.query(
    `INSERT INTO cases (id, unique_id, complaint_no, complaint_date, year, month, archived, data)
     VALUES (?, ?, ?, ?, ?, ?, ?, ?)
     ON DUPLICATE KEY UPDATE
       unique_id = ?, complaint_no = ?, complaint_date = ?, year = ?, month = ?, archived = ?, data = ?`,
    [record.id, ...cols, ...cols]
  );
}

// OLD — a hard DELETE, which left nothing for the live-sync delta to report,
// so other browsers kept showing cases that no longer existed:
//   const [result] = await pool.query('DELETE FROM cases WHERE id = ?', [id]);
// NEW — soft delete. The row stays (invisible to every read path) purely so
// getChangedSince() can tell other sessions to drop it. version is bumped so a
// stale save from someone still holding this case fails its version check.
async function deleteCase(id) {
  const [result] = await pool.query(
    'UPDATE cases SET deleted_at = CURRENT_TIMESTAMP, version = version + 1 WHERE id = ? AND deleted_at IS NULL',
    [id]
  );
  return result.affectedRows > 0;
}

/**
 * One-time, automatic move of any existing `complaints-all` blob into the
 * cases table. Runs only when cases is empty and the old blob exists, so it
 * is a no-op on every subsequent start. The old blob is deliberately left in
 * place — it costs nothing and is a free rollback if anything looks wrong.
 */
async function migrateCasesFromBlob() {
  const [[{ count }]] = await pool.query('SELECT COUNT(*) AS count FROM cases');
  if (count > 0) return;

  const blob = await getValue('complaints-all', false);
  if (!blob) return;

  let records;
  try {
    records = JSON.parse(blob);
  } catch {
    console.error('⚠️  Could not parse the existing complaints-all blob — skipping migration.');
    return;
  }
  if (!Array.isArray(records) || records.length === 0) return;

  for (const record of records) {
    if (record && record.id) await upsertCase(record);
  }
  console.log(`Migrated ${records.length} case(s) from complaints-all into the cases table.`);
}

async function getValue(key, shared) {
  const [rows] = await pool.query(
    'SELECT value FROM storage_kv WHERE `key` = ? AND shared = ?',
    [key, shared]
  );
  return rows.length > 0 ? rows[0].value : null;
}

// Upsert — the app always writes the whole value for a key (e.g. the entire
// records array), exactly as localStorage.setItem did. `value` is passed
// twice rather than using VALUES(value), which MySQL 8.0.20+ deprecates.
async function setValue(key, value, shared) {
  await pool.query(
    'INSERT INTO storage_kv (`key`, shared, value) VALUES (?, ?, ?) ON DUPLICATE KEY UPDATE value = ?',
    [key, shared, value, value]
  );
}

async function deleteValue(key, shared) {
  const [result] = await pool.query(
    'DELETE FROM storage_kv WHERE `key` = ? AND shared = ?',
    [key, shared]
  );
  return result.affectedRows > 0;
}

async function listKeys(prefix, shared) {
  // Escapes LIKE wildcards so a key containing % or _ is matched literally.
  const escaped = String(prefix || '').replace(/[\\%_]/g, '\\$&');
  const [rows] = await pool.query(
    'SELECT `key` FROM storage_kv WHERE shared = ? AND `key` LIKE ? ESCAPE \'\\\\\' ORDER BY `key`',
    [shared, `${escaped}%`]
  );
  return rows.map((r) => r.key);
}

module.exports = {
  isConfigured, ensureSchema, getValue, setValue, deleteValue, listKeys,
  getAllCases, getChangedSince, getCase, saveCase, deleteCase,
};
