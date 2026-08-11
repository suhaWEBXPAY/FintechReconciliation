
import os
import re
from pathlib import Path
from datetime import datetime, timedelta
from typing import Optional, Any, Iterable, List, Tuple

import pandas as pd
from werkzeug.security import generate_password_hash, check_password_hash

# -------------------- MODE TABLES (Channel + Bank) --------------------
# We KEEP the existing per-mode open_* tables so the reconciliation logic + exports
# remain unchanged, but we ALSO write to global MySQL tables:
#   unreconciled_portal / unreconciled_bank
#   reconciled_portal / reconciled_bank
#
# Additional existing tables (recon_runs, recon_deleted_*) remain to preserve undo logic.

ALLOWED_CHANNELS = {"pos", "ipg"}
ALLOWED_BANKS = {"dfcc", "hnb", "hnb_monthly",
                 "hnb_ipg_gmv",  # HNB IPG GMV: auto-splits into SLT/LKR/USD
                 "seylan_test",  # Seylan Test: 1 portal vs many bank files, Seylan/Google gateways
                 "seylan_justpay",
                 "sampath",  # Sampath IPG GMV: date + amount matching
                 "commercial", "ntb", "hnb_usd_usd",
                 "seylan_mpgs_revenue", "hnb_revenue"}  # hnb_revenue: HNB revenue calculation

POS_BANKS = {"dfcc", "hnb", "hnb_monthly"}
# IPG GMV + IPG Revenue
# GMV: hnb_ipg_gmv (auto-splits into SLT/LKR/USD), commercial, ntb, seylan_test, seylan_justpay
# Revenue: hnb_usd_usd, commercial, seylan_justpay, seylan_revenue
IPG_BANKS = {"hnb_ipg_gmv",  # HNB: auto-splits into SLT/LKR/USD
             "seylan_test",  # Seylan Test (GMV): Seylan/Google gateways, multi bank files
             "commercial", "ntb",
             "seylan_justpay",
             "sampath",  # Sampath IPG GMV: date + amount matching
             "hnb_usd_usd", "seylan_mpgs_revenue", "hnb_revenue"}

# ✅ Summary-mode reconciliations (do NOT use open_* tables)
# hnb_monthly = HNB POS summary (domestic+foreign+DCC); hnb = HNB POS daily (transaction-level)
SUMMARY_MODES = {("pos", "hnb_monthly")}

def _norm_mode_value(v: str) -> str:
  return (v or "").strip().lower()

def validate_mode(channel: str, bank: str) -> tuple[str, str]:
  ch = _norm_mode_value(channel)
  bk = _norm_mode_value(bank)
  if ch not in ALLOWED_CHANNELS:
    raise ValueError(f"Invalid channel: {channel}")
  if bk not in ALLOWED_BANKS:
    raise ValueError(f"Invalid bank: {bank}")
  if ch == "pos" and bk not in POS_BANKS:
    raise ValueError(f"Bank '{bank}' is not enabled under POS")
  if ch == "ipg" and bk not in IPG_BANKS:
    raise ValueError(f"Bank '{bank}' is not enabled under IPG")
  return ch, bk

def is_summary_mode(channel: str, bank: str) -> bool:
  ch, bk = validate_mode(channel, bank)
  return (ch, bk) in SUMMARY_MODES

def mode_key(channel: str, bank: str) -> str:
  ch, bk = validate_mode(channel, bank)
  return f"{ch}_{bk}"

def open_portal_table(channel: str, bank: str) -> str:
  return f"open_portal_{mode_key(channel, bank)}"

def open_bank_table(channel: str, bank: str) -> str:
  return f"open_bank_{mode_key(channel, bank)}"

# -------------------- MySQL wrapper (keeps SQLite-like API) --------------------

_SQL_REPLACEMENTS = [
  (re.compile(r"\bINSERT\s+OR\s+REPLACE\b", re.I), "REPLACE"),
  (re.compile(r"\bINSERT\s+OR\s+IGNORE\b", re.I), "INSERT IGNORE"),
  (re.compile(r"datetime\(\s*'now'\s*\)", re.I), "CURRENT_TIMESTAMP"),
]

def _translate_sql(sql: str) -> str:
  s = sql
  for rgx, rep in _SQL_REPLACEMENTS:
    s = rgx.sub(rep, s)
  # sqlite uses ? placeholders; mysql-connector uses %s
  # naive replace is fine for this project because you do not use '?' in literals.
  s = s.replace("?", "%s")
  return s

def _mysql_param(value: Any) -> Any:
  """Convert pandas/NumPy missing values and scalars for mysql-connector."""
  if pd.api.types.is_scalar(value):
    try:
      if pd.isna(value):
        return None
    except (TypeError, ValueError):
      pass

  # mysql-connector does not consistently accept NumPy scalar types.
  if hasattr(value, "item"):
    try:
      return value.item()
    except (TypeError, ValueError):
      pass
  return value

def _mysql_params(params: Any) -> Any:
  if params is None:
    return ()
  if isinstance(params, dict):
    return {key: _mysql_param(value) for key, value in params.items()}
  return tuple(_mysql_param(value) for value in params)

class CursorResult:
  def __init__(self, cursor):
    self._cursor = cursor

  def fetchall(self):
    rows = self._cursor.fetchall()
    # mysql-connector with dictionary=True already returns dicts
    return rows

  def fetchone(self):
    return self._cursor.fetchone()

  @property
  def lastrowid(self):
    return self._cursor.lastrowid

  @property
  def rowcount(self):
    return self._cursor.rowcount

class MySQLConn:
  def __init__(self, conn):
    self._conn = conn

  def close(self):
    try:
      self._conn.close()
    except Exception:
      pass

  def commit(self):
    self._conn.commit()

  def rollback(self):
    self._conn.rollback()

  def read_sql(self, sql: str, params=None) -> pd.DataFrame:
    return pd.read_sql_query(_translate_sql(sql), self._conn, params=params or ())

  def execute(self, sql: str, params: Any = None):
    cur = self._conn.cursor(dictionary=True)
    cur.execute(_translate_sql(sql), _mysql_params(params))
    return CursorResult(cur)

  def executemany(self, sql: str, seq: Iterable[tuple], chunk_size: int = 500):
    rows = [_mysql_params(row) for row in seq]
    if not rows:
      cur = self._conn.cursor(dictionary=True)
      return CursorResult(cur)
    translated = _translate_sql(sql)
    cur = self._conn.cursor(dictionary=True)
    for i in range(0, len(rows), chunk_size):
      cur.executemany(translated, rows[i : i + chunk_size])
    return CursorResult(cur)

  def executescript(self, script: str):
    # Split on semicolons (schema in this project does not contain ';' inside strings)
    statements = [s.strip() for s in script.split(";") if s.strip()]
    cur = self._conn.cursor(dictionary=True)
    for st in statements:
      try:
        cur.execute(_translate_sql(st))
      except Exception as e:
        msg = str(e).lower()
        # Ignore harmless "already exists" errors for idempotent schema/index creation
        if ("already exists" in msg) or ("duplicate key name" in msg) or ("duplicate column" in msg) or ("exists" in msg and "index" in msg):
          # DDL causes an implicit commit on the MySQL server, but mysql-connector
          # (especially v9) doesn't know that — it still thinks the transaction is
          # in an error state.  rollback() resets the connector's internal state
          # without touching already-committed data.  A fresh cursor is needed
          # because the old one is bound to the failed statement.
          self._conn.rollback()
          cur = self._conn.cursor(dictionary=True)
          continue
        raise
    return CursorResult(cur)

# -------------------- Connection / Schema --------------------

def connect() -> MySQLConn:
  """
  Requires these env vars (set in .env):
    MYSQL_HOST, MYSQL_PORT (optional), MYSQL_USER, MYSQL_PASSWORD, MYSQL_DB
  """
  try:
    import mysql.connector  # type: ignore
  except Exception as e:
    raise RuntimeError(
      "Missing dependency: mysql-connector-python. Install it with:\n"
      "  pip install mysql-connector-python\n"
      f"Original error: {e}"
    )

  host = os.environ.get("MYSQL_HOST", "127.0.0.1")
  port = int(os.environ.get("MYSQL_PORT", "3306"))
  user = os.environ.get("MYSQL_USER", "root")
  password = os.environ.get("MYSQL_PASSWORD", "")
  database = os.environ.get("MYSQL_DB", "recon")

  conn = mysql.connector.connect(
    host=host, port=port, user=user, password=password, database=database,
    autocommit=False
  )
  return MySQLConn(conn)

SCHEMA_SQL = r"""
CREATE TABLE IF NOT EXISTS meta_user (
  user_id BIGINT NOT NULL,
  k VARCHAR(255) NOT NULL,
  v TEXT,
  PRIMARY KEY(user_id, k)
);

CREATE TABLE IF NOT EXISTS users (
  id BIGINT PRIMARY KEY AUTO_INCREMENT,
  email VARCHAR(255) NOT NULL UNIQUE,
  password_hash VARCHAR(255) NOT NULL,
  created_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP
);

CREATE TABLE IF NOT EXISTS recon_runs (
  id BIGINT PRIMARY KEY AUTO_INCREMENT,
  user_id BIGINT NOT NULL,
  channel VARCHAR(32),
  bank VARCHAR(128),
  started_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
  finished_at DATETIME NULL,
  portal_files_json LONGTEXT,
  bank_files_json LONGTEXT,
  stats_json LONGTEXT,
  status LONGTEXT,
  undone_at DATETIME NULL,
  KEY idx_runs_lookup (user_id, channel, bank(32))
);


CREATE TABLE IF NOT EXISTS recon_deleted_portal (
  id BIGINT PRIMARY KEY AUTO_INCREMENT,
  run_id BIGINT NOT NULL,
  user_id BIGINT NOT NULL,
  channel VARCHAR(32),
  bank VARCHAR(128),
  open_table VARCHAR(255),
  orig_id BIGINT,
  match_key TEXT,
  mid TEXT,
  tid TEXT,
  card_raw TEXT,
  card_first4 TEXT,
  card_last4 TEXT,
  amount DOUBLE,
  source_file TEXT,
  raw_cols LONGTEXT,
  raw_json LONGTEXT,
  transaction_date TEXT NULL,
  inserted_at DATETIME NULL
);

CREATE TABLE IF NOT EXISTS recon_deleted_bank (
  id BIGINT PRIMARY KEY AUTO_INCREMENT,
  run_id BIGINT NOT NULL,
  user_id BIGINT NOT NULL,
  channel VARCHAR(32),
  bank VARCHAR(128),
  open_table VARCHAR(255),
  orig_id BIGINT,
  match_key TEXT,
  merchantid TEXT,
  tid TEXT,
  card_masked TEXT,
  card_first4 TEXT,
  card_last4 TEXT,
  amount DOUBLE,
  source_file TEXT,
  raw_cols LONGTEXT,
  raw_json LONGTEXT,
  transaction_date TEXT NULL,
  inserted_at DATETIME NULL
);



-- revenue daily (used by revenue dashboards + undo)
CREATE TABLE IF NOT EXISTS revenue_daily (
  run_id BIGINT NOT NULL,
  user_id BIGINT NOT NULL,
  channel VARCHAR(32) NOT NULL,
  bank VARCHAR(128) NOT NULL,
  day VARCHAR(10) NOT NULL,
  gateway VARCHAR(128) NOT NULL DEFAULT '',
  revenue DOUBLE NOT NULL DEFAULT 0,
  PRIMARY KEY (run_id, day, gateway),
  KEY idx_revenue_daily_lookup (user_id, channel, bank(32), day, gateway),
  KEY idx_revenue_daily_run (run_id)
);

-- ✅ NEW: global unreconciled tables (all banks/modes)
CREATE TABLE IF NOT EXISTS unreconciled_portal (
  id BIGINT PRIMARY KEY AUTO_INCREMENT,
  user_id BIGINT NOT NULL,
  channel VARCHAR(32) NOT NULL,
  bank VARCHAR(128) NOT NULL,
  open_table VARCHAR(255) NOT NULL,
  run_id BIGINT NULL,
  match_key TEXT NOT NULL,
  mid TEXT,
  tid TEXT,
  card_raw TEXT,
  card_first4 TEXT,
  card_last4 TEXT,
  amount DOUBLE,
  gateway VARCHAR(255) DEFAULT '',
  source_file TEXT,
  raw_cols LONGTEXT,
  raw_json LONGTEXT,
  transaction_date TEXT NULL,
  inserted_at DATETIME NOT NULL,
  `type` VARCHAR(32) NOT NULL DEFAULT 'gmv'
);

CREATE INDEX idx_unrec_p_lookup ON unreconciled_portal(user_id, channel, bank(32));

CREATE TABLE IF NOT EXISTS unreconciled_bank (
  id BIGINT PRIMARY KEY AUTO_INCREMENT,
  user_id BIGINT NOT NULL,
  channel VARCHAR(32) NOT NULL,
  bank VARCHAR(128) NOT NULL,
  open_table VARCHAR(255) NOT NULL,
  run_id BIGINT NULL,
  match_key TEXT NOT NULL,
  merchantid TEXT,
  tid TEXT,
  card_masked TEXT,
  card_first4 TEXT,
  card_last4 TEXT,
  amount DOUBLE,
  source_file TEXT,
  raw_cols LONGTEXT,
  raw_json LONGTEXT,
  transaction_date TEXT NULL,
  inserted_at DATETIME NOT NULL,
  `type` VARCHAR(32) NOT NULL DEFAULT 'gmv'
);

CREATE INDEX idx_unrec_b_lookup ON unreconciled_bank(user_id, channel, bank(32));

-- ✅ NEW: reconciled split tables
CREATE TABLE IF NOT EXISTS reconciled_portal (
  id BIGINT PRIMARY KEY AUTO_INCREMENT,
  user_id BIGINT NOT NULL,
  run_id BIGINT NULL,
  channel VARCHAR(32) NOT NULL,
  bank VARCHAR(128) NOT NULL,
  match_key TEXT NOT NULL,
  mid TEXT,
  tid TEXT,
  card_raw TEXT,
  card_first4 TEXT,
  card_last4 TEXT,
  amount DOUBLE,
  gateway VARCHAR(255) DEFAULT '',
  source_file TEXT,
  raw_cols LONGTEXT,
  raw_json LONGTEXT,
  transaction_date TEXT NULL,
  reconciled_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
  `type` VARCHAR(32) NOT NULL DEFAULT 'gmv'
);

CREATE INDEX idx_rec_p_totals ON reconciled_portal(user_id, channel, bank(32), reconciled_at);

CREATE TABLE IF NOT EXISTS reconciled_bank (
  id BIGINT PRIMARY KEY AUTO_INCREMENT,
  user_id BIGINT NOT NULL,
  run_id BIGINT NULL,
  channel VARCHAR(32) NOT NULL,
  bank VARCHAR(128) NOT NULL,
  match_key TEXT NOT NULL,
  merchantid TEXT,
  tid TEXT,
  card_masked TEXT,
  card_first4 TEXT,
  card_last4 TEXT,
  amount DOUBLE,
  source_file TEXT,
  raw_cols LONGTEXT,
  raw_json LONGTEXT,
  transaction_date TEXT NULL,
  reconciled_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
  `type` VARCHAR(32) NOT NULL DEFAULT 'gmv'
);

CREATE INDEX idx_rec_b_totals ON reconciled_bank(user_id, channel, bank(32), reconciled_at);

-- Migration: add transaction_date to existing tables (duplicate column errors are silently ignored)
ALTER TABLE reconciled_portal ADD COLUMN transaction_date TEXT NULL;
ALTER TABLE reconciled_bank ADD COLUMN transaction_date TEXT NULL;
ALTER TABLE unreconciled_portal ADD COLUMN transaction_date TEXT NULL;
ALTER TABLE unreconciled_bank ADD COLUMN transaction_date TEXT NULL;
ALTER TABLE recon_deleted_portal ADD COLUMN transaction_date TEXT NULL;
ALTER TABLE recon_deleted_bank ADD COLUMN transaction_date TEXT NULL;

-- HNB POS per-transaction revenue stored directly on reconciled/unreconciled rows
ALTER TABLE reconciled_portal ADD COLUMN revenue DOUBLE NULL;
ALTER TABLE unreconciled_portal ADD COLUMN revenue DOUBLE NULL;
ALTER TABLE reconciled_bank ADD COLUMN revenue DOUBLE NULL;
ALTER TABLE unreconciled_bank ADD COLUMN revenue DOUBLE NULL;

-- Performance indexes for transaction_date filtering
CREATE INDEX idx_rec_p_txn_date ON reconciled_portal(user_id, channel, bank(32), transaction_date(10));
CREATE INDEX idx_rec_b_txn_date ON reconciled_bank(user_id, channel, bank(32), transaction_date(10));
CREATE INDEX idx_unrec_p_txn_date ON unreconciled_portal(user_id, channel, bank(32), transaction_date(10));
CREATE INDEX idx_unrec_b_txn_date ON unreconciled_bank(user_id, channel, bank(32), transaction_date(10));

-- HNB & DFCC POS MDR configuration (one file per upload, date-effective)
CREATE TABLE IF NOT EXISTS mdr_config (
  id BIGINT PRIMARY KEY AUTO_INCREMENT,
  user_id BIGINT NOT NULL,
  mid VARCHAR(64) NOT NULL,
  mdr_pct DOUBLE NOT NULL,
  bank_cost DOUBLE NOT NULL,
  bank VARCHAR(16) NOT NULL DEFAULT 'hnb',
  effective_from DATE NULL,
  uploaded_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
  source_file TEXT,
  KEY idx_hnb_mdr_lookup (user_id, `mid`(32), uploaded_at),
  KEY idx_mdr_bank (user_id, bank, `mid`(32)),
  KEY idx_mdr_effective (user_id, bank, `mid`(32), effective_from)
);

-- Migration: add bank column to mdr_config
ALTER TABLE mdr_config ADD COLUMN bank VARCHAR(16) NOT NULL DEFAULT 'hnb';

-- Migration: add effective_from column to mdr_config
ALTER TABLE mdr_config ADD COLUMN effective_from DATE NULL;

-- HNB POS per-transaction revenue (recalculated after each upload or reconcile)
CREATE TABLE IF NOT EXISTS hnb_pos_revenue (
  id BIGINT PRIMARY KEY AUTO_INCREMENT,
  user_id BIGINT NOT NULL,
  reconciled_portal_id BIGINT NOT NULL,
  run_id BIGINT NULL,
  mid VARCHAR(64) NOT NULL,
  transaction_date TEXT NULL,
  amount DOUBLE NOT NULL,
  mdr_pct DOUBLE NOT NULL,
  bank_cost DOUBLE NOT NULL,
  revenue DOUBLE NOT NULL,
  mdr_config_uploaded_at DATETIME NULL,
  calculated_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
  KEY idx_hnb_pos_rev_user (user_id),
  KEY idx_hnb_pos_rev_run (run_id),
  KEY idx_hnb_pos_rev_date (user_id, transaction_date(10))
);

-- DFCC per-transaction revenue (recalculated after each upload or reconcile)
CREATE TABLE IF NOT EXISTS dfcc_pos_revenue (
  id BIGINT PRIMARY KEY AUTO_INCREMENT,
  user_id BIGINT NOT NULL,
  reconciled_portal_id BIGINT NOT NULL,
  run_id BIGINT NULL,
  mid VARCHAR(64) NOT NULL,
  transaction_date TEXT NULL,
  amount DOUBLE NOT NULL,
  mdr_pct DOUBLE NOT NULL,
  bank_cost DOUBLE NOT NULL,
  revenue DOUBLE NOT NULL,
  mdr_config_uploaded_at DATETIME NULL,
  calculated_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
  KEY idx_dfcc_pos_rev_user (user_id),
  KEY idx_dfcc_pos_rev_run (run_id),
  KEY idx_dfcc_pos_rev_date (user_id, transaction_date(10))
);
"""

def init_db():
  conn = connect()
  conn.executescript(SCHEMA_SQL)

  # Add gateway column migrations for existing tables
  try:
    conn.execute("ALTER TABLE revenue_daily ADD COLUMN gateway VARCHAR(128) NOT NULL DEFAULT ''")
  except Exception:
    pass  # Column already exists

  try:
    conn.execute("ALTER TABLE unreconciled_portal ADD COLUMN gateway VARCHAR(255) DEFAULT ''")
  except Exception:
    pass  # Column already exists

  try:
    conn.execute("ALTER TABLE reconciled_portal ADD COLUMN gateway VARCHAR(255) DEFAULT ''")
  except Exception:
    pass  # Column already exists

  # Increase type column size to support 'possible_match' (14 chars)
  try:
    conn.execute("ALTER TABLE reconciled_portal MODIFY COLUMN `type` VARCHAR(32) NOT NULL DEFAULT 'gmv'")
  except Exception:
    pass  # Column already modified or doesn't exist

  try:
    conn.execute("ALTER TABLE unreconciled_portal MODIFY COLUMN `type` VARCHAR(32) NOT NULL DEFAULT 'gmv'")
  except Exception:
    pass  # Column already modified or doesn't exist

  try:
    conn.execute("ALTER TABLE reconciled_bank MODIFY COLUMN `type` VARCHAR(32) NOT NULL DEFAULT 'gmv'")
  except Exception:
    pass  # Column already modified or doesn't exist

  try:
    conn.execute("ALTER TABLE unreconciled_bank MODIFY COLUMN `type` VARCHAR(32) NOT NULL DEFAULT 'gmv'")
  except Exception:
    pass  # Column already modified or doesn't exist

  conn.commit()
  conn.close()

def ensure_mode_tables(conn, channel: str, bank: str) -> tuple[str, str]:
  pt = open_portal_table(channel, bank)
  bt = open_bank_table(channel, bank)

  conn.executescript(f"""
  CREATE TABLE IF NOT EXISTS {pt} (
    id BIGINT PRIMARY KEY AUTO_INCREMENT,
    user_id BIGINT NOT NULL,
    run_id BIGINT NULL,
    match_key TEXT NOT NULL,
    alt_match_key TEXT NULL,
    mid TEXT,
    tid TEXT,
    card_raw TEXT,
    card_first4 TEXT,
    card_last4 TEXT,
    amount DOUBLE,
    source_file TEXT,
    raw_cols LONGTEXT,
    raw_json LONGTEXT,
    transaction_date TEXT NULL,
    inserted_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP
  );
  CREATE INDEX idx_{pt}_user_key ON {pt}(user_id, match_key(64));
  ALTER TABLE {pt} ADD COLUMN transaction_date TEXT NULL;
  ALTER TABLE {pt} ADD COLUMN alt_match_key TEXT NULL;

  CREATE TABLE IF NOT EXISTS {bt} (
    id BIGINT PRIMARY KEY AUTO_INCREMENT,
    user_id BIGINT NOT NULL,
    run_id BIGINT NULL,
    match_key TEXT NOT NULL,
    merchantid TEXT,
    tid TEXT,
    card_masked TEXT,
    card_first4 TEXT,
    card_last4 TEXT,
    amount DOUBLE,
    source_file TEXT,
    raw_cols LONGTEXT,
    raw_json LONGTEXT,
    transaction_date TEXT NULL,
    inserted_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP
  );
  CREATE INDEX idx_{bt}_user_key ON {bt}(user_id, match_key(64));
  ALTER TABLE {bt} ADD COLUMN transaction_date TEXT NULL;
  """)
  # DDL causes an implicit commit on the MySQL server regardless of whether
  # individual statements succeed or fail.  mysql-connector (especially v9)
  # does not track that automatically, so the connector's transaction state
  # can become stale.  An explicit commit here re-syncs the connector so that
  # the next DML (e.g. the INSERTs in reconcile_and_update_db) starts in a
  # clean transaction.  (init_db already does the same thing.)
  conn.commit()
  return pt, bt

# -------------------- Users --------------------

def create_user(email: str, password: str) -> int:
  conn = connect()
  pw = generate_password_hash(password)
  conn.execute("INSERT INTO users(email, password_hash) VALUES(?,?)", (email, pw))
  conn.commit()
  uid = conn.execute("SELECT id FROM users WHERE email=?", (email,)).fetchone()["id"]
  conn.close()
  return int(uid)

def get_user_by_email(email: str) -> Optional[dict]:
  conn = connect()
  row = conn.execute("SELECT * FROM users WHERE email=?", (email,)).fetchone()
  conn.close()
  return dict(row) if row else None

def verify_user(email: str, password: str) -> Optional[dict]:
  user = get_user_by_email(email)
  if not user:
    return None
  if check_password_hash(user["password_hash"], password):
    return user
  return None

# -------------------- Runs / Undo helpers --------------------

def start_run(user_id: int, channel: str, bank: str, status: str = "") -> int:
  conn = connect()
  conn.execute("INSERT INTO recon_runs(user_id, channel, bank, status) VALUES(?,?,?,?)",
               (int(user_id), channel, bank, status))
  conn.commit()
  rid = conn.execute("SELECT LAST_INSERT_ID() AS id").fetchone()["id"]
  conn.close()
  return int(rid)

def finish_run(run_id: int, status: str = ""):
  conn = connect()
  conn.execute("UPDATE recon_runs SET finished_at=CURRENT_TIMESTAMP, status=? WHERE id=?",
               (status, int(run_id)))
  conn.commit()
  conn.close()

def last_run_id(user_id: int, channel: str, bank: str) -> Optional[int]:
  conn = connect()
  r = conn.execute(
    "SELECT id FROM recon_runs WHERE user_id=? AND channel=? AND bank=? ORDER BY id DESC LIMIT 1",
    (int(user_id), channel, bank)
  ).fetchone()
  conn.close()
  return int(r["id"]) if r else None

def undo_run(conn, run_id: int):
  # Reinsert deleted rows back to their original open tables
  pr = conn.execute(
    "SELECT * FROM recon_deleted_portal WHERE run_id=? ORDER BY id ASC", (int(run_id),)
  ).fetchall()
  br = conn.execute(
    "SELECT * FROM recon_deleted_bank WHERE run_id=? ORDER BY id ASC", (int(run_id),)
  ).fetchall()

  # Portal restore
  for r in pr:
    ot = r["open_table"]
    conn.execute(
      f"""INSERT INTO {ot}(user_id, run_id, match_key, mid, tid, card_raw, card_first4, card_last4,
                           amount, source_file, raw_cols, raw_json, transaction_date, inserted_at)
          VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
      (int(r["user_id"]), None, r["match_key"], r["mid"], r["tid"], r["card_raw"], r["card_first4"], r["card_last4"],
       r["amount"], r["source_file"], r["raw_cols"], r["raw_json"], r.get("transaction_date"), r["inserted_at"] or datetime.utcnow())
    )
    # also restore global unreconciled_portal
    conn.execute(
      """INSERT INTO unreconciled_portal(user_id, channel, bank, open_table, run_id, match_key, mid, tid, card_raw,
                                         card_first4, card_last4, amount, source_file, raw_cols, raw_json, transaction_date, inserted_at, `type`)
         VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
      (int(r["user_id"]), r["channel"], r["bank"], ot, None, r["match_key"], r["mid"], r["tid"], r["card_raw"],
       r["card_first4"], r["card_last4"], r["amount"], r["source_file"], r["raw_cols"], r["raw_json"], r.get("transaction_date"), r["inserted_at"] or datetime.utcnow(), "gmv")
    )

  # Bank restore
  for r in br:
    ot = r["open_table"]
    conn.execute(
      f"""INSERT INTO {ot}(user_id, run_id, match_key, merchantid, tid, card_masked, card_first4, card_last4,
                           amount, source_file, raw_cols, raw_json, transaction_date, inserted_at)
          VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
      (int(r["user_id"]), None, r["match_key"], r["merchantid"], r["tid"], r["card_masked"], r["card_first4"], r["card_last4"],
       r["amount"], r["source_file"], r["raw_cols"], r["raw_json"], r.get("transaction_date"), r["inserted_at"] or datetime.utcnow())
    )
    conn.execute(
      """INSERT INTO unreconciled_bank(user_id, channel, bank, open_table, run_id, match_key, merchantid, tid, card_masked,
                                       card_first4, card_last4, amount, source_file, raw_cols, raw_json, transaction_date, inserted_at, `type`)
         VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
      (int(r["user_id"]), r["channel"], r["bank"], ot, None, r["match_key"], r["merchantid"], r["tid"], r["card_masked"],
       r["card_first4"], r["card_last4"], r["amount"], r["source_file"], r["raw_cols"], r["raw_json"], r.get("transaction_date"), r["inserted_at"] or datetime.utcnow(), "gmv")
    )

  # Remove deleted logs for this run (so undo can’t be applied twice)
  conn.execute("DELETE FROM recon_deleted_portal WHERE run_id=?", (int(run_id),))
  conn.execute("DELETE FROM recon_deleted_bank WHERE run_id=?", (int(run_id),))
  conn.execute("DELETE FROM recon_runs WHERE id=?", (int(run_id),))


# -------------------- Meta helpers (persist last run, etc.) --------------------

def set_meta(key: str, value: str, *, user_id: int):
  conn = connect()
  try:
    conn.execute(
      "REPLACE INTO meta_user(user_id, k, v) VALUES(?,?,?)",
      (int(user_id), str(key), str(value))
    )
    conn.commit()
  finally:
    conn.close()

def get_meta(key: str, default: Optional[str] = None, *, user_id: int) -> Optional[str]:
  conn = connect()
  try:
    r = conn.execute(
      "SELECT v FROM meta_user WHERE user_id=? AND k=?",
      (int(user_id), str(key))
    ).fetchone()
    return r["v"] if r and "v" in r else default
  finally:
    conn.close()

def last_run_key(channel: str, bank: str) -> str:
  ch = (channel or "").strip().lower()
  bk = (bank or "").strip().lower()
  return f"last_run:{ch}:{bk}"

def authenticate(email: str, password: str):
  conn = connect()
  user = conn.execute(
    "SELECT * FROM users WHERE email = ?",
    (email.strip().lower(),)
  ).fetchone()
  conn.close()
  if user and check_password_hash(user["password_hash"], password):
    return user
  return None

def count_open(user_id: int, channel: str, bank: str) -> dict:
  if is_summary_mode(channel, bank):
    return {"open_portal": 0, "open_bank": 0}
  conn = connect()
  try:
    pt, bt = ensure_mode_tables(conn, channel, bank)
    p = conn.execute(f"SELECT COUNT(*) AS c FROM {pt} WHERE user_id=?", (int(user_id),)).fetchone()["c"]
    b = conn.execute(f"SELECT COUNT(*) AS c FROM {bt} WHERE user_id=?", (int(user_id),)).fetchone()["c"]
    return {"open_portal": int(p or 0), "open_bank": int(b or 0)}
  finally:
    conn.close()

def reset_user_mode(user_id: int, channel: str, bank: str):
  ch, bk = validate_mode(channel, bank)
  conn = connect()
  try:
    pt, bt = ensure_mode_tables(conn, ch, bk)
    conn.execute(f"DELETE FROM {pt} WHERE user_id=?", (int(user_id),))
    conn.execute(f"DELETE FROM {bt} WHERE user_id=?", (int(user_id),))

    # also clear global unreconciled for this mode
    conn.execute("DELETE FROM unreconciled_portal WHERE user_id=? AND channel=? AND bank=?", (int(user_id), ch, bk))
    conn.execute("DELETE FROM unreconciled_bank   WHERE user_id=? AND channel=? AND bank=?", (int(user_id), ch, bk))

    conn.execute("DELETE FROM recon_deleted_portal WHERE user_id=? AND channel=? AND bank=?", (int(user_id), ch, bk))
    conn.execute("DELETE FROM recon_deleted_bank   WHERE user_id=? AND channel=? AND bank=?", (int(user_id), ch, bk))
    conn.execute("DELETE FROM recon_runs WHERE user_id=? AND channel=? AND bank=?", (int(user_id), ch, bk))

    conn.execute("DELETE FROM meta_user WHERE user_id=? AND k=?", (int(user_id), last_run_key(ch, bk)))
    conn.commit()
  finally:
    conn.close()

def clear_hnb_monthly_pos_all(user_id: int):
  """
  Clear ALL HNB monthly POS GMV data from database:
    - reconciled_portal, reconciled_bank
    - unreconciled_portal, unreconciled_bank
    - recon_deleted_portal, recon_deleted_bank
    - recon_runs
    - meta_user (last run key)
  """
  conn = connect()
  try:
    ch, bk = "pos", "hnb_monthly"

    # Clear reconciled tables
    conn.execute("DELETE FROM reconciled_portal WHERE user_id=? AND channel=? AND bank=?", (int(user_id), ch, bk))
    conn.execute("DELETE FROM reconciled_bank WHERE user_id=? AND channel=? AND bank=?", (int(user_id), ch, bk))

    # Clear unreconciled tables
    conn.execute("DELETE FROM unreconciled_portal WHERE user_id=? AND channel=? AND bank=?", (int(user_id), ch, bk))
    conn.execute("DELETE FROM unreconciled_bank WHERE user_id=? AND channel=? AND bank=?", (int(user_id), ch, bk))

    # Clear deleted tables
    conn.execute("DELETE FROM recon_deleted_portal WHERE user_id=? AND channel=? AND bank=?", (int(user_id), ch, bk))
    conn.execute("DELETE FROM recon_deleted_bank WHERE user_id=? AND channel=? AND bank=?", (int(user_id), ch, bk))

    # Clear recon runs
    conn.execute("DELETE FROM recon_runs WHERE user_id=? AND channel=? AND bank=?", (int(user_id), ch, bk))

    # Clear meta
    conn.execute("DELETE FROM meta_user WHERE user_id=? AND k=?", (int(user_id), last_run_key(ch, bk)))

    conn.commit()
  finally:
    conn.close()


def clear_dfcc_pos_gmv_all(user_id: int):
  """
  Clear ALL DFCC POS GMV data from database:
    - open_portal_pos_dfcc, open_bank_pos_dfcc
    - unreconciled_portal, unreconciled_bank
    - recon_deleted_portal, recon_deleted_bank
    - recon_runs
    - dfcc_pos_revenue
    - meta_user (last run key)
  """
  conn = connect()
  try:
    ch, bk = "pos", "dfcc"
    pt, bt = ensure_mode_tables(conn, ch, bk)

    # Clear open portal/bank tables
    conn.execute(f"DELETE FROM {pt} WHERE user_id=?", (int(user_id),))
    conn.execute(f"DELETE FROM {bt} WHERE user_id=?", (int(user_id),))

    # Clear unreconciled tables
    conn.execute("DELETE FROM unreconciled_portal WHERE user_id=? AND channel=? AND bank=?", (int(user_id), ch, bk))
    conn.execute("DELETE FROM unreconciled_bank WHERE user_id=? AND channel=? AND bank=?", (int(user_id), ch, bk))

    # Clear deleted tables
    conn.execute("DELETE FROM recon_deleted_portal WHERE user_id=? AND channel=? AND bank=?", (int(user_id), ch, bk))
    conn.execute("DELETE FROM recon_deleted_bank WHERE user_id=? AND channel=? AND bank=?", (int(user_id), ch, bk))

    # Clear recon runs
    conn.execute("DELETE FROM recon_runs WHERE user_id=? AND channel=? AND bank=?", (int(user_id), ch, bk))

    # Clear DFCC POS revenue
    conn.execute("DELETE FROM dfcc_pos_revenue WHERE user_id=?", (int(user_id),))

    # Clear meta
    conn.execute("DELETE FROM meta_user WHERE user_id=? AND k=?", (int(user_id), last_run_key(ch, bk)))

    conn.commit()
  finally:
    conn.close()


def fetch_hnb_pos_carried_forward(user_id: int) -> pd.DataFrame:
  """
  Fetch carried forward (not in bank) HNB POS GMV items from unreconciled_portal.
  Returns a DataFrame with MID, MERCHANT_NAME, PORTAL_AMOUNT, CARRIED_FORWARD=True
  """
  conn = connect()
  try:
    df = conn.read_sql(
      """
      SELECT
        id,
        mid AS MID,
        raw_json,
        amount AS PORTAL_AMOUNT,
        source_file,
        transaction_date AS TRANSACTION_DATE,
        inserted_at
      FROM unreconciled_portal
      WHERE user_id = ?
        AND channel = 'pos'
        AND bank = 'hnb_monthly'
        AND `type` = 'gmv'
      ORDER BY inserted_at ASC
      """,
      (int(user_id),)
    )
    if df.empty:
      return pd.DataFrame(columns=["MID", "MERCHANT_NAME", "PORTAL_AMOUNT", "CARRIED_FORWARD", "CARRIED_FROM", "TRANSACTION_DATE"])

    # Extract MERCHANT_NAME from raw_json
    import json
    def extract_merchant(raw_json_str):
      try:
        data = json.loads(raw_json_str) if raw_json_str else {}
        return data.get("MERCHANT_NAME", "")
      except:
        return ""

    df["MERCHANT_NAME"] = df["raw_json"].apply(extract_merchant)
    df["CARRIED_FORWARD"] = True
    df["CARRIED_FROM"] = df["inserted_at"]
    df["_carried_id"] = df["id"]  # Keep ID for deletion after matching

    return df[["MID", "MERCHANT_NAME", "PORTAL_AMOUNT", "CARRIED_FORWARD", "CARRIED_FROM", "TRANSACTION_DATE", "_carried_id", "source_file"]]
  finally:
    conn.close()


def delete_carried_forward_by_ids(user_id: int, ids: list, run_id: int = None):
  """
  Delete carried forward items that have now been matched.
  Returns the deleted rows data for potential restoration on undo.
  """
  if not ids:
    return []
  conn = connect()
  try:
    placeholders = ",".join(["?"] * len(ids))
    # First, fetch the data for backup before deletion
    backup_df = conn.read_sql(
      f"SELECT * FROM unreconciled_portal WHERE user_id = ? AND id IN ({placeholders})",
      (int(user_id), *[int(i) for i in ids])
    )
    backup_rows = backup_df.to_dict(orient="records") if not backup_df.empty else []

    # Now delete
    conn.execute(
      f"DELETE FROM unreconciled_portal WHERE user_id = ? AND id IN ({placeholders})",
      (int(user_id), *[int(i) for i in ids])
    )
    conn.commit()
    return backup_rows
  finally:
    conn.close()


def restore_carried_forward_items(user_id: int, backup_rows: list):
  """
  Restore carried forward items from backup (used for undo).
  """
  if not backup_rows:
    return 0
  conn = connect()
  try:
    restored = 0
    for row in backup_rows:
      # Insert back into unreconciled_portal
      conn.execute(
        """INSERT INTO unreconciled_portal(
             user_id, channel, bank, open_table, run_id, match_key, mid, tid, card_raw, card_first4, card_last4,
             amount, source_file, raw_cols, raw_json, transaction_date, inserted_at, `type`
           ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
        (
          int(row.get("user_id", user_id)),
          row.get("channel", "pos"),
          row.get("bank", "hnb_monthly"),
          row.get("open_table", "hnb_pos_summary"),
          row.get("run_id"),
          row.get("match_key", ""),
          row.get("mid", ""),
          row.get("tid"),
          row.get("card_raw"),
          row.get("card_first4"),
          row.get("card_last4"),
          float(row.get("amount", 0) or 0),
          row.get("source_file", ""),
          row.get("raw_cols", ""),
          row.get("raw_json", "{}"),
          row.get("transaction_date"),
          row.get("inserted_at"),
          row.get("type", "gmv"),
        )
      )
      restored += 1
    conn.commit()
    return restored
  finally:
    conn.close()


def prune_revenue_runs(conn, *, user_id: int, channel: str, bank: str, days: int = 7):
  # User asked to keep data forever. This is intentionally a NO-OP.
  return 0

# -------------------- Revenue daily helpers --------------------

def upsert_revenue_daily_for_run(
  conn,
  *,
  run_id: int,
  user_id: int,
  channel: str,
  bank: str,
  daily_df: pd.DataFrame
):
  if daily_df is None or daily_df.empty:
    return 0

  df = daily_df.copy()
  cols = {str(c).strip().upper(): c for c in df.columns}
  c_date = cols.get("DATE") or cols.get("DAY")
  c_rev  = cols.get("REVENUE") or cols.get("REV")

  if not c_date or not c_rev:
    raise ValueError(f"daily_df missing DATE/REVENUE columns. Found: {list(df.columns)}")

  df[c_date] = df[c_date].astype(str).str.slice(0, 10)
  df[c_rev] = pd.to_numeric(df[c_rev], errors="coerce").fillna(0.0)

  rows = []
  for _, r in df.iterrows():
    day = str(r[c_date])[:10]
    rev = float(r[c_rev] or 0.0)
    rows.append((int(run_id), int(user_id), str(channel), str(bank), day, rev))

  # MySQL upsert (no gateway column - gateway breakdown shown in dashboard only)
  conn.executemany(
    """
    INSERT INTO revenue_daily(run_id, user_id, channel, bank, day, revenue)
    VALUES(?,?,?,?,?,?)
    ON DUPLICATE KEY UPDATE revenue=VALUES(revenue)
    """,
    rows
  )
  return len(rows)

def delete_revenue_daily_for_run(conn, *, run_id: int):
  conn.execute("DELETE FROM revenue_daily WHERE run_id=?", (int(run_id),))

def get_revenue_dashboard_7day(
  conn,
  *,
  user_id: int,
  channel: str,
  bank: str,
  days: int = 7
) -> tuple[pd.DataFrame, float]:
  cutoff = (datetime.now() - timedelta(days=days)).strftime("%Y-%m-%d %H:%M:%S")
  rows = conn.execute(
    """
    SELECT d.day AS DATE, SUM(d.revenue) AS REVENUE
    FROM revenue_daily d
    JOIN recon_runs r ON r.id = d.run_id
    WHERE d.user_id=? AND d.channel=? AND d.bank=?
      AND r.undone_at IS NULL
      AND r.started_at IS NOT NULL
      AND r.started_at >= ?
    GROUP BY d.day
    ORDER BY d.day
    """,
    (int(user_id), str(channel), str(bank), cutoff)
  ).fetchall()

  if not rows:
    return pd.DataFrame(columns=["DATE", "REVENUE"]), 0.0

  df = pd.DataFrame(rows)
  df["REVENUE"] = pd.to_numeric(df["REVENUE"], errors="coerce").fillna(0.0).astype(float)
  total = float(df["REVENUE"].sum())
  return df, total

def get_revenue_dashboard_7day_by_gateway(
  conn,
  *,
  user_id: int,
  channel: str,
  bank: str,
  days: int = 7
) -> tuple[pd.DataFrame, float]:
  """
  Get revenue grouped by date AND gateway.
  Returns: (df with columns [DATE, GATEWAY, REVENUE], total_revenue)
  """
  cutoff = (datetime.now() - timedelta(days=days)).strftime("%Y-%m-%d %H:%M:%S")
  rows = conn.execute(
    """
    SELECT d.day AS DATE, d.gateway AS GATEWAY, SUM(d.revenue) AS REVENUE
    FROM revenue_daily d
    JOIN recon_runs r ON r.id = d.run_id
    WHERE d.user_id=? AND d.channel=? AND d.bank=?
      AND r.undone_at IS NULL
      AND r.started_at IS NOT NULL
      AND r.started_at >= ?
    GROUP BY d.day, d.gateway
    ORDER BY d.gateway, d.day
    """,
    (int(user_id), str(channel), str(bank), cutoff)
  ).fetchall()

  if not rows:
    return pd.DataFrame(columns=["DATE", "GATEWAY", "REVENUE"]), 0.0

  df = pd.DataFrame(rows)
  df["REVENUE"] = pd.to_numeric(df["REVENUE"], errors="coerce").fillna(0.0).astype(float)
  total = float(df["REVENUE"].sum())
  return df, total
