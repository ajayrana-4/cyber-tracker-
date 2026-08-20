-- ===========================================================================
-- Cyber Tracker — MySQL schema
-- ===========================================================================
-- Creates the database and both tables the application uses.
--
-- Run once on the server, as a MySQL admin user:
--     mysql -u root -p < schema.sql
--
-- Safe to re-run: every statement is IF NOT EXISTS, so running it against an
-- existing database changes nothing and destroys nothing.
--
-- NOTE: the application also creates these tables automatically on startup
-- (see ensureSchema() in db.js), so this script is not strictly required —
-- it exists so a DBA can provision the database up front, review it, or
-- create it with restricted permissions where the app user is not allowed to
-- run DDL.
--
-- Requires MySQL 5.7+ (developed and tested against MySQL 8.0).
-- ===========================================================================


-- ---------------------------------------------------------------------------
-- 1. Database
-- ---------------------------------------------------------------------------
-- utf8mb4 so Indian names, addresses and any other non-ASCII text in the
-- extracted case data are stored correctly.
CREATE DATABASE IF NOT EXISTS cyber_tracker
  CHARACTER SET utf8mb4
  COLLATE utf8mb4_unicode_ci;

USE cyber_tracker;


-- ---------------------------------------------------------------------------
-- 2. cases — one row per complaint case
-- ---------------------------------------------------------------------------
-- The full case record is held as JSON in `data`. The columns above it are
-- promoted copies of key fields, kept as real columns so they can be indexed
-- and queried directly (SELECT ... WHERE complaint_no = '...').
--
-- `version` implements optimistic locking: every update must supply the
-- version it read, and increments it. If two people edit the same case, the
-- second update matches 0 rows and the application asks the user to resolve
-- the conflict rather than silently overwriting the first person's work.
--
-- `data` is LONGTEXT, not TEXT — TEXT caps at 64KB, which a case with many
-- files and history entries can exceed. Exceeding it truncates silently.
CREATE TABLE IF NOT EXISTS cases (
  id             VARCHAR(64)  NOT NULL,               -- app-generated id, e.g. CC-MSR7K2DG-BQ3O
  unique_id      INT          NULL,                   -- human-facing sequential number
  complaint_no   VARCHAR(64)  NULL,                   -- acknowledgement / FIR number
  complaint_date DATE         NULL,                   -- NULL when the document had no usable date
  year           INT          NULL,                   -- derived from complaint_date; drives the folder path
  month          INT          NULL,                   -- 1-12, derived from complaint_date
  archived       BOOLEAN      NOT NULL DEFAULT FALSE,
  data           LONGTEXT     NOT NULL,               -- the complete case record as JSON
  version        INT          NOT NULL DEFAULT 1,     -- optimistic locking counter
  deleted_at     TIMESTAMP    NULL DEFAULT NULL,      -- soft delete; see note below
  updated_at     TIMESTAMP    NOT NULL DEFAULT CURRENT_TIMESTAMP
                                        ON UPDATE CURRENT_TIMESTAMP,
  PRIMARY KEY (id),
  INDEX idx_complaint_no (complaint_no),
  INDEX idx_year_month (year, month),
  INDEX idx_updated_at (updated_at)      -- supports the live-sync "changed since" query
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

-- Deletes are soft: the row stays with deleted_at set, and every read path
-- filters it out. This exists so browsers polling for changes can be told a
-- case was removed — a hard DELETE leaves nothing to report, and other open
-- sessions would keep showing a case that no longer exists.
--
-- To purge soft-deleted rows permanently (optional housekeeping):
--   DELETE FROM cases WHERE deleted_at IS NOT NULL AND deleted_at < NOW() - INTERVAL 90 DAY;


-- ---------------------------------------------------------------------------
-- 3. storage_kv — small configuration lists
-- ---------------------------------------------------------------------------
-- Key/value store for the five settings collections that are not per-case:
--   archive-all, merchants-all, company-accounts,
--   authority-types, settings-sensitivity
-- Each is a single row holding a small JSON value. These are edited rarely and
-- by one person at a time, so they do not need the per-row treatment `cases`
-- has.
--
-- `shared` is part of the primary key because the application's storage API
-- namespaces personal and shared values separately.
CREATE TABLE IF NOT EXISTS storage_kv (
  `key`      VARCHAR(255) NOT NULL,
  shared     BOOLEAN      NOT NULL DEFAULT FALSE,
  value      LONGTEXT     NULL,
  updated_at TIMESTAMP    NOT NULL DEFAULT CURRENT_TIMESTAMP
                                    ON UPDATE CURRENT_TIMESTAMP,
  PRIMARY KEY (`key`, shared)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;


-- ---------------------------------------------------------------------------
-- 4. Application user (recommended for production)
-- ---------------------------------------------------------------------------
-- The application does not need to create or drop tables at runtime once this
-- script has been run, so it should not connect as root. Uncomment, set a
-- strong password, and use these credentials in server/.env:
--
--     DATABASE_URL=mysql://cybertracker:THE_PASSWORD@localhost:3306/cyber_tracker
--
-- 'localhost' restricts this account to connections from the server itself,
-- which is correct: only the application's Node process talks to MySQL.
--
-- CREATE USER IF NOT EXISTS 'cybertracker'@'localhost'
--   IDENTIFIED BY 'CHANGE_ME_TO_A_STRONG_PASSWORD';
--
-- GRANT SELECT, INSERT, UPDATE, DELETE
--   ON cyber_tracker.* TO 'cybertracker'@'localhost';
--
-- FLUSH PRIVILEGES;
--
-- NOTE: if you create this restricted user, the application can no longer add
-- columns on startup. Any future schema change must then be applied by an
-- admin running the updated script first.


-- ---------------------------------------------------------------------------
-- 5. Verify
-- ---------------------------------------------------------------------------
SELECT 'Tables created:' AS status;
SHOW TABLES;
