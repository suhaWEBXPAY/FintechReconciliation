from dotenv import load_dotenv
load_dotenv()

from flask import Flask, render_template, request, redirect, url_for, send_file, session
from functools import wraps
from werkzeug.utils import secure_filename
from pathlib import Path
import pandas as pd
import json
import bisect
import math
from collections import defaultdict
from datetime import datetime, timedelta
import shutil
import os
import logging
import traceback
from logging.handlers import RotatingFileHandler

import db
from recon_engine import (
  read_excel_any,
  prep_portal,
  prep_bank,

  # ✅ Revenue reconciliation (HNB IPG USD-USD) — legacy carryforward functions
  reconcile_hnb_ipg_usd_usd_revenue_with_carryforward,
  export_hnb_ipg_usd_usd_revenue_reports_separate,
  clear_hnb_ipg_usd_usd_revenue_state,
  undo_hnb_ipg_usd_usd_revenue_run,

  # ✅ HNB POS MONTHLY FLOW (summary: domestic+foreign+DCC)
  prep_portal_hnb_pos_summary,
  prep_bank_hnb_pos_summary,
  prep_bank_hnb_pos_dcc,
  reconcile_hnb_pos_summary,
  export_hnb_pos_reports,
  recheck_not_in_bank_by_mid_amount,
  # ✅ HNB POS DAILY FLOW (transaction-level: Merchant No + Auth Code + Amount)
  prep_portal_hnb_pos_daily,
  prep_bank_hnb_pos_daily,

    # ✅ HNB IPG (CyberSource LKR)
  prep_portal_hnb_ipg_cybersource_lkr,
  prep_bank_hnb_ipg_cybersource_lkr,

     # ✅ HNB IPG (CyberSource USD)
  prep_portal_hnb_ipg_cybersource_usd,
  prep_bank_hnb_ipg_cybersource_usd,

      # ✅Seylan
  prep_portal_seylan_justpay,
  prep_bank_seylan_justpay,
  prep_portal_seylan_ipg_generic,
  prep_bank_seylan_ipg_generic,
  prep_portal_sampath,
  prep_bank_sampath,

     # ✅NTB
  prep_portal_ntb_ipg,
  prep_bank_ntb_ipg,

  # ✅ HNB IPG (CyberSource SLT)
  prep_portal_hnb_ipg_cybersource_slt,
  prep_bank_hnb_ipg_cybersource_slt,

  # ✅ EXISTING DFCC/normal flow
  reconcile_and_update_db,
  export_unreconciled,
  export_report,

    # ✅ Commercial IPG
  prep_portal_commercial_ipg,
  prep_bank_commercial_ipg,

    # ✅ Commercial IPG Revenue Dashboard
 
  prep_bank_commercial_ipg_commission_report,
  calc_commercial_ipg_revenue_dashboard,
  calc_commercial_ipg_revenue_dashboard_from_db,

  # ✅ Seylan JustPay Revenue
  prep_bank_seylan_justpay_commission_report,
  calc_seylan_justpay_revenue_dashboard_from_db,
  reconcile_seylan_justpay_gmv_tol2,
  export_seylan_justpay_gmv_recon_report,

  # ✅ SEYLAN MPGS REVENUE (all 5 banks from one commission report)
  prep_bank_seylan_mpgs_revenue_commission_report,
  calc_seylan_mpgs_revenue_dashboard_from_db,

  # ✅ HNB USD-USD RECONCILIATION (Commission + Bank)
  # prep functions called internally by calc_hnb_usd_usd_reconciliation
  calc_hnb_usd_usd_reconciliation,
)

from ai_mapper import infer_column_mapping

APP_DIR = Path(__file__).resolve().parent
UPLOAD_DIR = APP_DIR / "uploads"
UPLOAD_DIR.mkdir(exist_ok=True)
LOG_DIR = APP_DIR / "logs"
LOG_DIR.mkdir(exist_ok=True)
RECONCILIATION_ERROR_LOG = LOG_DIR / "reconciliation_errors.log"

def _as_hnb_cs_portal_df(df: pd.DataFrame) -> pd.DataFrame:
  """
  HNB IPG CyberSource SLT:
  Keep DFCC 4-digit card logic OUT.
  We rely on match_key (built using first6 + last1 + datetime-to-minute).
  DB schema still expects card_first4/card_last4 columns, so we keep them blank.
  """
  portal_cols = [
    "match_key","mid_norm","tid_norm",
    "card_raw","card_first4","card_last4",
    "amount_norm","source_file","raw_cols","raw_json","txn_date_norm"
  ]

  if df is None or df.empty:
    return pd.DataFrame(columns=portal_cols)

  out = df.copy()

  # CyberSource doesn't have MID/TID
  if "mid_norm" not in out.columns:
    out["mid_norm"] = ""
  if "tid_norm" not in out.columns:
    out["tid_norm"] = ""

  # ✅ Do NOT apply DFCC 4-digit logic for CyberSource
  if "card_first4" not in out.columns:
    out["card_first4"] = ""
  if "card_last4" not in out.columns:
    out["card_last4"] = ""

  for c in portal_cols:
    if c not in out.columns:
      out[c] = "" if c not in ("amount_norm",) else None

  # Pass through alt_match_key when present (used by Seylan MPGS fallback matching)
  if "alt_match_key" in out.columns:
    return out[portal_cols + ["alt_match_key"]]
  return out[portal_cols]


def _as_hnb_cs_bank_df(df: pd.DataFrame) -> pd.DataFrame:
  """
  HNB IPG CyberSource SLT:
  Keep DFCC 4-digit card logic OUT.
  Rely on match_key for reconciliation.
  """
  bank_cols = [
    "match_key","mid_norm","tid_norm",
    "card_masked","card_first4","card_last4",
    "amount_norm","source_file","raw_cols","raw_json","txn_date_norm"
  ]

  if df is None or df.empty:
    return pd.DataFrame(columns=bank_cols)

  out = df.copy()

  # CyberSource doesn't have MID/TID
  if "mid_norm" not in out.columns:
    out["mid_norm"] = ""
  if "tid_norm" not in out.columns:
    out["tid_norm"] = ""

  # CyberSource bank prep returns `card_raw`, DB expects `card_masked`
  if "card_masked" not in out.columns and "card_raw" in out.columns:
    out = out.rename(columns={"card_raw": "card_masked"})

  # ✅ Do NOT apply DFCC 4-digit logic for CyberSource
  if "card_first4" not in out.columns:
    out["card_first4"] = ""
  if "card_last4" not in out.columns:
    out["card_last4"] = ""

  for c in bank_cols:
    if c not in out.columns:
      out[c] = "" if c not in ("amount_norm",) else None

  return out[bank_cols]


def _get_current_mode(default_channel: str = "pos", default_bank: str = "dfcc"):
  """Return (channel, bank) from session, with safe defaults."""
  ch = (session.get("recon_channel") or default_channel).strip().lower()
  if ch not in ("pos", "ipg"):
    ch = default_channel
  # Check channel-specific bank first, then fall back to generic recon_bank
  raw_bk = (session.get(f"recon_bank_{ch}") or session.get("recon_bank") or "").strip().lower()
  # Pick a channel-appropriate default bank so validate_mode doesn't fail
  safe_bk = "dfcc" if ch == "pos" else "commercial"
  bk = raw_bk if raw_bk else safe_bk
  try:
    ch, bk = db.validate_mode(ch, bk)
  except Exception:
    # Bank is invalid for this channel — fall back to safe bank, keep channel
    try:
      ch, bk = db.validate_mode(ch, safe_bk)
    except Exception:
      ch, bk = default_channel, default_bank
  return ch, bk

def _get_current_metric(default_metric: str = "gmv") -> str:
  m = (session.get("recon_metric") or default_metric).strip().lower()
  return "revenue" if m == "revenue" else "gmv"

def _run_bank_for_metric(channel: str, bank: str, metric: str) -> str:
  if metric == "revenue" and channel == "ipg" and bank == "commercial":
    return "commercial_revenue"
  if metric == "revenue" and channel == "ipg" and bank == "seylan_justpay":
    return "seylan_justpay_revenue"
  if metric == "revenue" and channel == "ipg" and bank == "hnb_usd_usd":
    return "hnb_usd_usd_revenue"



  return bank


def _revenue_portal_bank(bk: str) -> str:
  """Map revenue bank key to its portal/dashboard bank name so revenue appears in the same row as GMV."""
  return bk


def _save_revenue_to_portal(conn, user_id: int, run_id: int, channel: str, bank: str, daily_df) -> None:
  """Insert daily_df rows into reconciled_portal with type='revenue'.
  Carry-forward: when daily_df has data, only removes rows for the specific dates being updated.
  When daily_df is None/empty (explicit clear from undo/reset), clears all for the bank.
  """
  portal_bank = _revenue_portal_bank(bank)
  if daily_df is None or (hasattr(daily_df, 'empty') and daily_df.empty):
    # Explicit clear (undo/reset case) - remove all for this bank
    conn.execute(
      "DELETE FROM reconciled_portal WHERE user_id=? AND channel=? AND bank=? AND `type`='revenue'",
      (int(user_id), channel, portal_bank)
    )
    conn.execute(
      "DELETE FROM unreconciled_portal WHERE user_id=? AND channel=? AND bank=? AND `type`='revenue'",
      (int(user_id), channel, portal_bank)
    )
    return
  cols = {str(c).strip().upper(): c for c in daily_df.columns}
  c_date = cols.get("DATE") or cols.get("TXN_DATE") or cols.get("DAY") or cols.get("DATE_RANGE")
  c_rev = cols.get("REVENUE") or cols.get("REV")
  if not c_date or not c_rev:
    return
  rows = []
  for _, row in daily_df.iterrows():
    day = str(row[c_date]).strip()[:10]
    rev = float(row[c_rev] or 0)
    rows.append((int(user_id), int(run_id), channel, portal_bank, day, rev, day))
  if rows:
    # Carry-forward: delete only the specific dates being updated, keep all other dates
    dates = list({r[6] for r in rows})
    placeholders = ",".join(["?" for _ in dates])
    conn.execute(
      f"DELETE FROM reconciled_portal WHERE user_id=? AND channel=? AND bank=? AND `type`='revenue' AND transaction_date IN ({placeholders})",
      [int(user_id), channel, portal_bank] + dates
    )
    conn.executemany(
      "INSERT INTO reconciled_portal(user_id, run_id, channel, bank, match_key, amount, transaction_date, `type`) VALUES(?,?,?,?,?,?,?,'revenue')",
      rows
    )


def _gateway_to_mpgs_bank(gateway: str, merchant: str = "") -> list:
  """Map commission report GATEWAY value to MPGS bank name(s).

  Classification rules:
  - MPGS 288: "Seylan Bank - USD"
  - MPGS 250: "Seylan Bank - LKR" with merchant LECO or WEBXPAY only
  - MPGS 251: "seylan" + "lkr" (not slt), excluding MPGS 250 merchants
  - MPGS 313: "Google Pay - LKR (MPGS)"
  - MPGS 326: "Google Pay SLT - LKR" or "Seylan Bank SLT - LKR"

  Returns list of banks to try.
  """
  gw = gateway.lower().strip()
  merchant_lower = merchant.lower().strip() if merchant else ""
  banks = []

  # MPGS 326: SLT gateways
  if "slt" in gw and "lkr" in gw:
    # "Google Pay SLT - LKR" or "Seylan Bank SLT - LKR"
    banks.append("seylan_mpgs_326")

  # MPGS 288: USD gateway
  elif "seylan" in gw and "usd" in gw:
    # "Seylan Bank - USD"
    banks.append("seylan_mpgs_288")

  # MPGS 313: Google Pay LKR MPGS
  elif "google" in gw and "lkr" in gw and "mpgs" in gw:
    # "Google Pay - LKR (MPGS)"
    banks.append("seylan_mpgs_313")

  # MPGS 250 vs 251: Seylan LKR (not SLT)
  elif "seylan" in gw and "lkr" in gw and "slt" not in gw:
    # Check if exact "Seylan Bank - LKR" gateway
    is_seylan_bank_lkr = (
      gw == "seylan bank - lkr" or
      gw.replace(" ", "").replace("-", "") == "seylanbanklkr"
    )

    if is_seylan_bank_lkr:
      # MPGS 250: Only LECO and WEBXPAY merchants
      if "lanka electricity" in merchant_lower or "leco" in merchant_lower or "webxpay" in merchant_lower:
        banks.append("seylan_mpgs_250")
      else:
        # Other merchants with "Seylan Bank - LKR" go to MPGS 251
        banks.append("seylan_mpgs_251")
    else:
      # Other seylan+lkr gateways (like "Seylan Bank - LKR (MPGS)") go to MPGS 251
      banks.append("seylan_mpgs_251")

  return banks


SEYLAN_TEST_DISPLAY_NAME = "Seylan - Total"
SEYLAN_TEST_LEGACY_BANK_LABEL = "Seylan - Total"
SEYLAN_TEST_BANK_LABELS = (SEYLAN_TEST_DISPLAY_NAME, SEYLAN_TEST_LEGACY_BANK_LABEL)
SEYLAN_UI_NAME = "Seylan"
SAMPATH_DISPLAY_NAME = "Sampath Paycrop - Lanka QR"


def _seylan_test_bank_sql(column_name: str = "bank") -> str:
  quoted = ", ".join("'" + str(v).replace("'", "''") + "'" for v in SEYLAN_TEST_BANK_LABELS)
  return f"{column_name} IN ({quoted})"


def _dashboard_bank_name(value: str) -> str:
  """Return the consistent user-facing name for stored/internal bank labels."""
  bank = str(value or "")
  if bank.lower() in {label.lower() for label in SEYLAN_TEST_BANK_LABELS} | {"seylan_test", "seylan test"}:
    return SEYLAN_UI_NAME
  if bank.lower() == "sampath":
    return SAMPATH_DISPLAY_NAME
  return bank


def _match_seylan_test_records(portal_records: list, bank_records: list):
  """Return one-to-one matches and the remaining row indexes."""
  from collections import deque

  matched_portal = set()
  matched_bank = set()
  pairs = []

  # Primary match: transaction date + normalized card + amount.
  bank_by_key = defaultdict(deque)
  for bi, record in enumerate(bank_records):
    key = str(record.get("match_key", "") or "").strip()
    if key:
      bank_by_key[key].append(bi)
  for pi, record in enumerate(portal_records):
    key = str(record.get("match_key", "") or "").strip()
    bucket = bank_by_key.get(key) if key else None
    if bucket:
      bi = bucket.popleft()
      matched_portal.add(pi)
      matched_bank.add(bi)
      pairs.append((pi, bi))

  # Fallback for exports whose card is only a zero placeholder: date + amount.
  def _card_ignored(record):
    card = str(record.get("card_clean", "") or "").strip()
    return card == "" or set(card) <= {"0"}

  bank_by_date_amount = defaultdict(list)
  for bi, record in enumerate(bank_records):
    if bi not in matched_bank:
      key = f"{record.get('txn_date_norm', '')}|{record.get('amount_norm', '')}"
      bank_by_date_amount[key].append(bi)

  for pi, record in enumerate(portal_records):
    if pi in matched_portal:
      continue
    key = f"{record.get('txn_date_norm', '')}|{record.get('amount_norm', '')}"
    for bi in bank_by_date_amount.get(key, []):
      if bi in matched_bank:
        continue
      if _card_ignored(record) or _card_ignored(bank_records[bi]):
        matched_portal.add(pi)
        matched_bank.add(bi)
        pairs.append((pi, bi))
        break

  unmatched_portal = [i for i in range(len(portal_records)) if i not in matched_portal]
  unmatched_bank = [i for i in range(len(bank_records)) if i not in matched_bank]
  return pairs, unmatched_portal, unmatched_bank


def _seylan_test_record_identity(record):
  raw = str(record.get("raw_json", "") or "").strip()
  if raw:
    try:
      raw = json.dumps(json.loads(raw), sort_keys=True, ensure_ascii=False)
    except Exception:
      pass
  return (str(record.get("match_key", "") or "").strip(), raw)


def _dedupe_seylan_test_new_records(new_records: list, open_records: list):
  """Remove only occurrences already represented in the current open balance."""
  from collections import Counter

  existing = Counter(_seylan_test_record_identity(record) for record in open_records)
  kept = []
  ignored = 0
  for record in new_records:
    identity = _seylan_test_record_identity(record)
    if existing[identity] > 0:
      existing[identity] -= 1
      ignored += 1
    else:
      kept.append(record)
  return kept, ignored


def _consolidate_seylan_test_open_records(open_records: list):
  """Collapse repeated report uploads while retaining true within-report duplicates."""
  grouped = defaultdict(list)
  for record in open_records:
    grouped[_seylan_test_record_identity(record)].append(record)

  kept = []
  repeated = []
  for records in grouped.values():
    per_upload_counts = defaultdict(int)
    for record in records:
      upload = record.get("run_id")
      if upload is None:
        upload = f"source:{record.get('source_file', '')}"
      per_upload_counts[upload] += 1
    keep_count = max(per_upload_counts.values(), default=0)
    kept.extend(records[:keep_count])
    repeated.extend(records[keep_count:])
  return kept, repeated

def _save_revenue_rows_to_portals(conn, user_id: int, run_id: int, channel: str, bank: str, matched_rows, excluded_rows) -> None:
  """Update revenue on existing GMV rows in reconciled_portal.
  For Seylan MPGS: finds matching GMV row by MPGS_BANK + date + card + amount and updates revenue.
  Uses EXACT same bank classification as GMV portal prep functions.

  Revenue = (Transaction Amount * MDR Rate / 100) - (Transaction Amount * Cost Rate / 100)
  """
  import pandas as pd

  if matched_rows is None or (hasattr(matched_rows, 'empty') and matched_rows.empty):
    return

  for _, row in matched_rows.iterrows():
    txn_date = str(row.get("TXN_DATE", "")).strip()[:10]
    card_first6 = str(row.get("CARD_FIRST6", "")).strip()
    amt = float(row.get("AMOUNT", 0) or 0)
    rev_val = row.get("REVENUE", None)
    mpgs_bank = str(row.get("MPGS_BANK", "")).strip()

    # Skip if no date or revenue is None/NaN (but allow revenue=0)
    if not txn_date:
      continue
    if rev_val is None or (isinstance(rev_val, float) and pd.isna(rev_val)):
      continue

    rev = float(rev_val)

    # Get card_first4 from card_first6 for matching
    card_first4 = card_first6[:4] if len(card_first6) >= 4 else card_first6

    # Update matching GMV row for the SPECIFIC MPGS bank
    # Try with card matching first, then fallback to date+amount only
    updated = False

    # Determine which banks to search - use specific bank if available, otherwise all
    if mpgs_bank and mpgs_bank.startswith("seylan_mpgs_"):
      bank_filter = f"bank = '{mpgs_bank}'"
    else:
      bank_filter = "bank IN ('seylan_mpgs_288', 'seylan_mpgs_250', 'seylan_mpgs_251', 'seylan_mpgs_313', 'seylan_mpgs_326')"

    if card_first4:
      # Try 1: Match by SPECIFIC bank + date + card_first4 + amount (most accurate)
      result = conn.execute(
        f"""UPDATE reconciled_portal SET revenue=?
           WHERE user_id=? AND channel=? AND `type`='gmv'
           AND {bank_filter}
           AND transaction_date LIKE ?
           AND card_first4 = ?
           AND ABS(amount - ?) < 0.01
           AND (revenue IS NULL)
           LIMIT 1""",
        (rev, int(user_id), channel, f"{txn_date}%", card_first4, amt)
      )
      if hasattr(result, 'rowcount') and result.rowcount > 0:
        updated = True

    if not updated:
      # Try 2: Match by SPECIFIC bank + date + amount only (fallback)
      conn.execute(
        f"""UPDATE reconciled_portal SET revenue=?
           WHERE user_id=? AND channel=? AND `type`='gmv'
           AND {bank_filter}
           AND transaction_date LIKE ?
           AND ABS(amount - ?) < 0.01
           AND (revenue IS NULL)
           LIMIT 1""",
        (rev, int(user_id), channel, f"{txn_date}%", amt)
      )


def output_xlsx_path(user_id: int, channel: str, bank: str) -> Path:
  ch, bk = db.validate_mode(channel, bank)
  return APP_DIR / f"unreconciled_user_{int(user_id)}_{ch}_{bk}.xlsx"

def output_revenue_xlsx_path(user_id: int, channel: str, bank: str) -> Path:
  ch, bk = db.validate_mode(channel, bank)
  return APP_DIR / f"revenue_user_{int(user_id)}_{ch}_{bk}.xlsx"


def _sync_seylan_test_unreconciled(conn, user_id: int, portal_table: str, bank_table: str) -> dict:
  """Make this mode's dashboard rows exactly mirror its mode-specific open tables."""
  channel = "ipg"
  bank_label = SEYLAN_TEST_DISPLAY_NAME

  # Rebuild only this mode's GMV rows; every other bank/mode remains untouched.
  conn.execute(
    f"DELETE FROM unreconciled_portal WHERE user_id=? AND channel=? AND {_seylan_test_bank_sql()} AND `type`='gmv'",
    (int(user_id), channel)
  )
  conn.execute(
    f"DELETE FROM unreconciled_bank WHERE user_id=? AND channel=? AND {_seylan_test_bank_sql()} AND `type`='gmv'",
    (int(user_id), channel)
  )

  conn.execute(
    f"""INSERT INTO unreconciled_portal(
          user_id, channel, bank, open_table, run_id, match_key, mid, tid,
          card_raw, card_first4, card_last4, amount, gateway, source_file,
          raw_cols, raw_json, transaction_date, inserted_at, `type`
        )
        SELECT user_id, ?, ?, ?, run_id, match_key, mid, tid,
               card_raw, card_first4, card_last4, amount, ?, source_file,
               raw_cols, raw_json, transaction_date, inserted_at, 'gmv'
        FROM {portal_table} WHERE user_id=?""",
    (channel, bank_label, portal_table, bank_label, int(user_id))
  )
  conn.execute(
    f"""INSERT INTO unreconciled_bank(
          user_id, channel, bank, open_table, run_id, match_key, merchantid, tid,
          card_masked, card_first4, card_last4, amount, source_file, raw_cols,
          raw_json, transaction_date, inserted_at, `type`
        )
        SELECT user_id, ?, ?, ?, run_id, match_key, merchantid, tid,
               card_masked, card_first4, card_last4, amount, source_file, raw_cols,
               raw_json, transaction_date, inserted_at, 'gmv'
        FROM {bank_table} WHERE user_id=?""",
    (channel, bank_label, bank_table, int(user_id))
  )

  portal_count = int(conn.execute(
    f"SELECT COUNT(*) AS c FROM {portal_table} WHERE user_id=?", (int(user_id),)
  ).fetchone()["c"] or 0)
  bank_count = int(conn.execute(
    f"SELECT COUNT(*) AS c FROM {bank_table} WHERE user_id=?", (int(user_id),)
  ).fetchone()["c"] or 0)
  return {"open_portal": portal_count, "open_bank": bank_count}

# ✅ NEW: HNB POS summary outputs (2 files)
def output_hnb_mismatch_path(user_id: int) -> Path:
  return APP_DIR / f"hnb_pos_mismatch_user_{int(user_id)}.xlsx"

def output_hnb_not_in_bank_path(user_id: int) -> Path:
  return APP_DIR / f"hnb_pos_not_in_bank_user_{int(user_id)}.xlsx"

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50MB

app.secret_key = os.environ.get("FLASK_SECRET_KEY")

def _configure_reconciliation_logging():
  for handler in app.logger.handlers:
    if getattr(handler, "baseFilename", None) == str(RECONCILIATION_ERROR_LOG):
      return

  handler = RotatingFileHandler(
    str(RECONCILIATION_ERROR_LOG),
    maxBytes=2_000_000,
    backupCount=5,
    encoding="utf-8",
  )
  handler.setLevel(logging.ERROR)
  handler.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
  app.logger.addHandler(handler)
  app.logger.setLevel(logging.INFO)


_configure_reconciliation_logging()

db.init_db()

# -------------------------------------------------
# ✅ CLEANUP: delete uploads older than N days
# -------------------------------------------------
def cleanup_old_uploads(days=5):
  cutoff = datetime.now() - timedelta(days=days)
  for f in UPLOAD_DIR.iterdir():
    if not f.is_file():
      continue
    try:
      mtime = datetime.fromtimestamp(f.stat().st_mtime)
      if mtime < cutoff:
        f.unlink()
    except Exception:
      pass

def cleanup_old_gmv_archives(days: int = 5):
  """
  Delete archived Seylan JustPay GMV workbooks older than N days.
  """
  cutoff = datetime.now() - timedelta(days=days)

  for p in APP_DIR.glob("gmv_user_*_ipg_seylan_justpay_run_*.xlsx"):
    try:
      mtime = datetime.fromtimestamp(p.stat().st_mtime)
      if mtime < cutoff:
        p.unlink()
    except Exception:
      pass


def get_stats():
  user_id = session.get("user_id")
  if not user_id:
    return {"open_portal": 0, "open_bank": 0, "last_run": None}
  ch, bk = _get_current_mode()
  # For HNB Monthly summary we don't use open tables; keep counts at 0
  if ch == "pos" and bk == "hnb_monthly":
    return {
      "open_portal": 0,
      "open_bank": 0,
      "last_run": db.get_meta(db.last_run_key(ch, bk), user_id=int(user_id)),
    }
  counts = db.count_open(int(user_id), ch, bk)
  return {
    "open_portal": counts["open_portal"],
    "open_bank": counts["open_bank"],
    "last_run": db.get_meta(db.last_run_key(ch, bk), user_id=int(user_id)),
  }

def get_hnb_gateway_stats(user_id: int):
  """
  Get HNB IPG GMV stats grouped by gateway (HNB - USD, HNB - LKR, HNB - SLT, etc.)
  Returns dict with gateway as key and {reconciled_count, reconciled_amount, unreconciled_count, unreconciled_amount}
  """
  conn = db.connect()
  try:
    # Get reconciled stats by gateway
    recon_rows = conn.execute(
      """SELECT bank AS gateway, COUNT(*) AS cnt, COALESCE(SUM(amount), 0) AS total
         FROM reconciled_portal
         WHERE user_id=? AND channel='ipg' AND UPPER(bank) LIKE 'HNB %' AND (type='gmv' OR type IS NULL)
         GROUP BY bank
         ORDER BY bank""",
      (int(user_id),)
    ).fetchall()

    # Get unreconciled stats by gateway
    unrecon_rows = conn.execute(
      """SELECT gateway, COUNT(*) AS cnt, COALESCE(SUM(amount), 0) AS total
         FROM unreconciled_portal
         WHERE user_id=? AND channel='ipg' AND UPPER(bank) LIKE 'HNB %' AND (type='gmv' OR type IS NULL)
         GROUP BY gateway
         ORDER BY gateway""",
      (int(user_id),)
    ).fetchall()

    stats = {}

    # Process reconciled
    for r in recon_rows:
      gw = r["gateway"] or "Unknown"
      if gw not in stats:
        stats[gw] = {"reconciled_count": 0, "reconciled_amount": 0, "unreconciled_count": 0, "unreconciled_amount": 0}
      stats[gw]["reconciled_count"] = int(r["cnt"] or 0)
      stats[gw]["reconciled_amount"] = float(r["total"] or 0)

    # Process unreconciled
    for r in unrecon_rows:
      gw = r["gateway"] or "Unknown"
      if not gw or gw == "":
        continue
      if gw not in stats:
        stats[gw] = {"reconciled_count": 0, "reconciled_amount": 0, "unreconciled_count": 0, "unreconciled_amount": 0}
      stats[gw]["unreconciled_count"] = int(r["cnt"] or 0)
      stats[gw]["unreconciled_amount"] = float(r["total"] or 0)

    return stats
  finally:
    conn.close()

def get_hnb_revenue_date_stats(user_id: int):
  """
  Get HNB Revenue stats grouped by date (transaction_date).
  Revenue is now stored on GMV rows (type='gmv') via UPDATE — query those where revenue IS NOT NULL.
  Returns list of {date, volume, revenue} sorted by date descending.
  """
  conn = db.connect()
  try:
    rows = conn.execute(
      """SELECT
           DATE(transaction_date) AS txn_date,
           COUNT(*) AS volume,
           SUM(revenue) AS total_revenue
         FROM reconciled_portal
         WHERE user_id=? AND channel='ipg' AND UPPER(bank) LIKE 'HNB %'
           AND (`type`='gmv' OR `type` IS NULL OR `type`='')
           AND revenue IS NOT NULL AND revenue != 0
         GROUP BY DATE(transaction_date)
         ORDER BY txn_date DESC""",
      (int(user_id),)
    ).fetchall()

    stats = []
    total_revenue = 0.0
    total_volume = 0
    for r in rows:
      d = str(r["txn_date"] or "").strip()
      if not d:
        continue
      rev = float(r["total_revenue"] or 0)
      vol = int(r["volume"] or 0)
      stats.append({"date": d, "volume": vol, "revenue": rev})
      total_revenue += rev
      total_volume += vol

    return {"rows": stats, "total_revenue": round(total_revenue, 2), "total_volume": total_volume}
  finally:
    conn.close()

def get_portal_daily_from_unreconciled_excel(user_id: int, limit: int = 60, *, channel: str, bank: str):
  # HNB Monthly summary doesn't produce unreconciled workbook — handled separately via DB
  if str(channel).lower() == "pos" and str(bank).lower() == "hnb_monthly":
    return []

  out_path = output_xlsx_path(user_id, channel, bank)

  try:
    if not out_path.exists():
      raise FileNotFoundError(str(out_path))

    xls = pd.ExcelFile(out_path)

    portal_sheet = None
    for s in xls.sheet_names:
      if "portal" in s.lower():
        portal_sheet = s
        break
    if portal_sheet is None:
      portal_sheet = xls.sheet_names[0]

    df = pd.read_excel(out_path, sheet_name=portal_sheet)

    date_col = "TRANSACTION DATE"
    if date_col not in df.columns:
      match = [c for c in df.columns if str(c).strip().lower() in ("transaction date", "transaction_date", "trx date", "transactiondate")]
      if not match:
        raise ValueError("no date column in xlsx")
      date_col = match[0]

    s = pd.to_datetime(df[date_col], errors="coerce").dt.date.astype("string")
    s = s.dropna()
    if s.empty:
      return []

    counts = s.value_counts().sort_index(ascending=False)
    out = [{"transaction_date": str(d), "cnt": int(c)} for d, c in counts.items()]
    return out[:limit]

  except Exception:
    pass

  # DB fallback: group unreconciled_portal rows by transaction_date (falls back to inserted_at if null)
  try:
    conn = db.connect()
    try:
      rows = conn.execute(
        "SELECT COALESCE(transaction_date, DATE(inserted_at)) AS dt, COUNT(*) AS cnt "
        "FROM unreconciled_portal "
        "WHERE user_id=? AND channel=? AND bank=? "
        "GROUP BY COALESCE(transaction_date, DATE(inserted_at)) ORDER BY dt DESC LIMIT ?",
        (int(user_id), str(channel).lower(), str(bank).lower(), limit)
      ).fetchall()
      return [{"transaction_date": str(r["dt"]), "cnt": int(r["cnt"])} for r in rows if r["dt"]]
    finally:
      conn.close()
  except Exception:
    return []
  
  

def get_last_bank_payment_dates(user_id: int, limit_dates: int = 10, *, channel: str, bank: str):
  # HNB Monthly summary doesn't need payment dates widget
  if str(channel).lower() == "pos" and str(bank).lower() == "hnb_monthly":
    return []

  conn = db.connect()
  try:
    r = conn.execute(
      """
      SELECT bank_files_json
      FROM recon_runs
      WHERE user_id=?
        AND channel=?
        AND bank=?
        AND undone_at IS NULL
        AND bank_files_json IS NOT NULL
        AND TRIM(bank_files_json) <> ''
        AND TRIM(bank_files_json) <> '[]'
      ORDER BY id DESC
      LIMIT 1
      """,
      (int(user_id), str(channel), str(bank))
    ).fetchone()
  finally:
    conn.close()

  if not r:
    return []

  try:
    bank_files = json.loads(r["bank_files_json"] or "[]")
  except Exception:
    bank_files = []

  if not bank_files:
    return []

  dates = set()

  for fname in bank_files:
    p = UPLOAD_DIR / fname
    if not p.exists():
      continue

    try:
      df = read_excel_any(p)
    except Exception:
      continue

    pay_col = None
    for c in df.columns:
      key = str(c).strip().lower().replace(" ", "")
      if key == "paymentdate":
        pay_col = c
        break

    if not pay_col:
      continue

    s = pd.to_datetime(df[pay_col], errors="coerce").dropna().dt.date.astype("string")
    for d in s.unique().tolist():
      if d and d != "NaT":
        dates.add(str(d))

  out = sorted(dates, reverse=True)
  return out[:limit_dates]

# ✅ Optional dashboard totals
# For HNB POS summary, do NOT read DB tables (since we don't use open tables)
def get_remaining_amounts(user_id: int, *, channel: str, bank: str) -> dict:
  # ❌ HNB POS summary: no dashboard sums
  if str(channel).lower() == "pos" and str(bank).lower() == "hnb":
    return {
      "portal_remaining_amount": None,
      "bank_remaining_amount": None,
      "difference": None,
      "bank_plus_sum": None,
      "bank_minus_sum": None,
    }

  # Seylan IPG GMV banks removed — always return None
  return {
    "portal_remaining_amount": None,
    "bank_remaining_amount": None,
    "difference": None,
    "bank_plus_sum": None,
    "bank_minus_sum": None,
  }

  conn = db.connect()
  try:
    pt, bt = db.ensure_mode_tables(conn, channel, bank)

    # ✅ Portal unreconciled sum
    portal_sum = conn.execute(
      f"""
      SELECT COALESCE(SUM(COALESCE(amount,0)),0) AS s
      FROM {pt}
      WHERE user_id=?
      """,
      (int(user_id),)
    ).fetchone()["s"]

    # ✅ Bank unreconciled sum
    bank_sum = conn.execute(
      f"""
      SELECT COALESCE(SUM(COALESCE(amount,0)),0) AS s
      FROM {bt}
      WHERE user_id=?
      """,
      (int(user_id),)
    ).fetchone()["s"]

    # ✅ Bank +ve values sum
    bank_plus = conn.execute(
      f"""
      SELECT COALESCE(SUM(amount),0) AS s
      FROM {bt}
      WHERE user_id=? AND amount > 0
      """,
      (int(user_id),)
    ).fetchone()["s"]

    # ✅ Bank -ve values sum
    bank_minus = conn.execute(
      f"""
      SELECT COALESCE(SUM(amount),0) AS s
      FROM {bt}
      WHERE user_id=? AND amount < 0
      """,
      (int(user_id),)
    ).fetchone()["s"]

    difference = round(float(portal_sum) - float(bank_sum), 2)

    return {
      "portal_remaining_amount": round(float(portal_sum), 2),
      "bank_remaining_amount": round(float(bank_sum), 2),
      "difference": difference,
      "bank_plus_sum": round(float(bank_plus), 2),
      "bank_minus_sum": round(float(bank_minus), 2),
    }

  finally:
    conn.close()

def login_required(fn):
  @wraps(fn)
  def wrapper(*args, **kwargs):
    if "user_id" not in session:
      return redirect(url_for("login"))
    return fn(*args, **kwargs)
  return wrapper

def _request_file_context() -> dict:
  files = {}
  for field in (
    "portal_files",
    "bank_files",
    "hnb_domestic_file",
    "hnb_foreign_file",
    "hnb_dcc_file",
  ):
    try:
      names = [
        secure_filename(f.filename)
        for f in request.files.getlist(field)
        if f and getattr(f, "filename", "")
      ]
      if names:
        files[field] = names
    except Exception as file_err:
      files[field] = [f"Could not read uploaded file names: {file_err}"]
  return files

def _record_reconciliation_error(exc: Exception, label: str = "Reconciliation") -> str:
  now = datetime.now()
  user_part = "".join(
    ch for ch in str(session.get("user_id", "unknown"))
    if ch.isalnum() or ch in ("-", "_")
  ) or "unknown"
  log_name = f"reconciliation_error_user_{user_part}_{now.strftime('%Y%m%d_%H%M%S_%f')}.log"
  log_path = LOG_DIR / log_name

  form_context = {}
  for key in ("channel", "bank", "metric", "hnb_monthly_month", "hnb_monthly_year"):
    try:
      val = request.form.get(key)
      if val:
        form_context[key] = val
    except Exception as form_err:
      form_context[key] = f"Could not read form value: {form_err}"

  trace = traceback.format_exc()
  if not trace or trace.strip() == "NoneType: None":
    trace = "".join(traceback.format_exception(type(exc), exc, exc.__traceback__))

  detail_text = "\n".join([
    f"{label} failed at {now.strftime('%Y-%m-%d %H:%M:%S')}",
    f"User ID: {session.get('user_id', 'unknown')}",
    f"Request: {request.method} {request.path}",
    f"Form: {json.dumps(form_context, ensure_ascii=False)}",
    f"Uploaded files: {json.dumps(_request_file_context(), ensure_ascii=False)}",
    "",
    "Exception:",
    f"{type(exc).__name__}: {exc}",
    "",
    "Full traceback:",
    trace,
  ]).rstrip() + "\n"

  try:
    log_path.write_text(detail_text, encoding="utf-8")
    session["last_reconciliation_error_log"] = log_name
  except Exception as write_err:
    app.logger.error("Could not write reconciliation error detail file: %s", write_err)

  app.logger.error("%s failed. Full detail file: %s\n%s", label, log_path, detail_text)
  return log_name

def _load_last_reconciliation_error():
  log_name = session.pop("last_reconciliation_error_log", None)
  if not log_name:
    return None, None

  log_name = Path(log_name).name
  log_path = LOG_DIR / log_name
  try:
    return log_name, log_path.read_text(encoding="utf-8")
  except Exception as read_err:
    return log_name, f"Could not read full error log {log_name}: {read_err}"

def _reconciliation_error_response(exc: Exception, label: str = "Reconciliation"):
  log_name = _record_reconciliation_error(exc, label=label)
  return redirect(url_for(
    "home",
    msg=f"{label} failed: {type(exc).__name__}: {exc}. Full error is shown below and saved to logs/{log_name}."
  ))

def log_reconciliation_errors(fn):
  @wraps(fn)
  def wrapper(*args, **kwargs):
    try:
      return fn(*args, **kwargs)
    except Exception as exc:
      return _reconciliation_error_response(exc)
  return wrapper

@app.get("/signup")
def signup():
  msg = request.args.get("msg")
  return render_template("signup.html", message=msg)

@app.post("/signup")
def signup_post():
  email = (request.form.get("email") or "").strip().lower()
  password = (request.form.get("password") or "") or ""
  if not email or not password:
    return redirect(url_for("signup", msg="Please enter email and password."))
  try:
    user_id = db.create_user(email, password)
  except Exception:
    return redirect(url_for("signup", msg="Email already exists. Please login."))
  session["user_id"] = int(user_id)
  return redirect(url_for("home"))

@app.get("/login")
def login():
  msg = request.args.get("msg")
  return render_template("login.html", message=msg)

@app.post("/login")
def login_post():
  email = (request.form.get("email") or "").strip().lower()
  password = request.form.get("password") or ""
  user = db.authenticate(email, password)
  if not user:
    return redirect(url_for("login", msg="Invalid email or password."))
  session["user_id"] = int(user["id"])
  return redirect(url_for("home"))

@app.get("/logout")
def logout():
  session.clear()
  return redirect(url_for("login"))

@app.get("/dashboard")
@login_required
def dashboard():
  user_id = int(session["user_id"])

  # Get filter parameters
  channel_filter = request.args.get("channel", "").strip().lower()
  type_filter = request.args.get("type", "").strip().lower()
  bank_filter = request.args.get("bank", "").strip().lower()
  source_filter = request.args.get("source", "").strip().lower()  # webxpay or bank
  date_from = request.args.get("date_from", "").strip()
  date_to = request.args.get("date_to", "").strip()

  # Default to last 30 days if no date range provided
  if not date_from and not date_to:
    date_to = datetime.now().strftime("%Y-%m-%d")
    date_from = (datetime.now() - timedelta(days=30)).strftime("%Y-%m-%d")
  elif not date_from:
    date_from = (datetime.strptime(date_to, "%Y-%m-%d") - timedelta(days=30)).strftime("%Y-%m-%d")
  elif not date_to:
    date_to = datetime.now().strftime("%Y-%m-%d")

  # Build available banks from db.ALLOWED_BANKS with channel information
  available_banks = []
  banks_by_channel = {"pos": [], "ipg": [], "both": []}

  # Exact labels matching reconciliation page
  BANK_LABELS = {
    # POS
    "dfcc": "DFCC",
    "hnb": "HNB",
    # IPG GMV
    "hnb_ipg_gmv": "HNB",  # Auto-splits into SLT/LKR/USD
    "seylan_test": SEYLAN_UI_NAME,
    "commercial": "Commercial Bank",
    "ntb": "NTB",
    "seylan_justpay": "Seylan • JustPay",
    "sampath": SAMPATH_DISPLAY_NAME,
    # IPG Revenue
    "hnb_usd_usd": "HNB USD-USD",
    "commercial_revenue": "Commercial Bank Revenue",
    "seylan_justpay_revenue": "Seylan • JustPay Revenue",
    "seylan_mpgs_revenue": "Seylan",
    "hnb_revenue": "HNB",
  }

  for bank in sorted(db.ALLOWED_BANKS):
    # Exclude summary/internal modes from the main dashboard dropdown
    if bank in ("hnb_monthly", "hnb_revenue"):
      continue

    # Determine which channel(s) this bank belongs to
    in_pos = bank in db.POS_BANKS
    in_ipg = bank in db.IPG_BANKS

    if in_pos and in_ipg:
      channel_type = "both"
    elif in_pos:
      channel_type = "pos"
    elif in_ipg:
      channel_type = "ipg"
    else:
      channel_type = "both"  # Fallback

    # Use exact label from mapping, fallback to uppercase conversion
    bank_label = BANK_LABELS.get(bank, bank.upper().replace("_", " "))

    # Determine if this bank supports revenue and/or GMV
    # Revenue-only banks
    revenue_only_banks = ["hnb_usd_usd", "seylan_mpgs_revenue", "hnb_revenue"]
    # Banks that support both GMV and Revenue
    both_support_banks = ["commercial", "seylan_justpay"]

    if bank in revenue_only_banks or (bank.endswith("_revenue") and bank not in both_support_banks):
      supports_revenue = True
      supports_gmv = False
    elif bank in both_support_banks:
      supports_revenue = True
      supports_gmv = True
    else:
      supports_revenue = False
      supports_gmv = True

    bank_info = {
      "value": bank,
      "label": bank_label,
      "channel": channel_type,
      "supports_revenue": supports_revenue,
      "supports_gmv": supports_gmv
    }

    available_banks.append(bank_info)
    banks_by_channel[channel_type].append(bank)

  # Pass banks_by_channel as JSON for JavaScript
  banks_by_channel_json = json.dumps(banks_by_channel)

  conn = db.connect()
  try:
    # Build WHERE clauses for filters (hnb_monthly is always excluded — it has its own sidebar)
    where_reconciled   = f"user_id={int(user_id)} AND bank != 'hnb_monthly'"
    where_unreconciled = f"user_id={int(user_id)} AND bank != 'hnb_monthly'"
    where_dates        = f"user_id={int(user_id)} AND bank != 'hnb_monthly'"

    if channel_filter:
      where_reconciled += f" AND channel='{channel_filter}'"
      where_unreconciled += f" AND channel='{channel_filter}'"
      where_dates += f" AND channel='{channel_filter}'"
    if bank_filter:
      if bank_filter in ("hnb_ipg_gmv", "hnb_revenue"):
        # HNB IPG GMV and HNB Revenue both store gateway names directly as bank (e.g. "HNB - USD")
        # Gateway names always start with "HNB " (capital or lowercase + space), e.g. "HNB - USD", "HNB Cybersource - LKR"
        # Use UPPER() LIKE 'HNB %' (with space) to match all case variants while excluding hnb_usd_usd (has underscore)
        _hnb_base = " AND UPPER(bank) LIKE 'HNB %' AND channel='ipg'"
        if bank_filter == "hnb_ipg_gmv":
          _hnb_type = " AND (type='gmv' OR type IS NULL)"
        else:
          _hnb_type = " AND type='revenue'"
        where_reconciled += _hnb_base + _hnb_type
        where_unreconciled += _hnb_base + _hnb_type
        where_dates += _hnb_base
      elif bank_filter == "seylan_test":
        _seylan_base = f" AND {_seylan_test_bank_sql()} AND channel='ipg'"
        where_reconciled += _seylan_base
        where_unreconciled += _seylan_base
        where_dates += _seylan_base
      else:
        where_reconciled += f" AND bank='{bank_filter}'"
        where_unreconciled += f" AND bank='{bank_filter}'"
        where_dates += f" AND bank='{bank_filter}'"
    if type_filter:
      where_reconciled += f" AND type='{type_filter}'"
      where_unreconciled += f" AND type='{type_filter}'"
      where_dates += f" AND type='{type_filter}'"
    if date_from and date_to:
      where_reconciled += f" AND DATE(transaction_date) BETWEEN '{date_from}' AND '{date_to}'"
      where_unreconciled += f" AND DATE(transaction_date) BETWEEN '{date_from}' AND '{date_to}'"

    # Query reconciled metrics (Portal)
    rec_portal = conn.execute(f"""
      SELECT COUNT(*) as count, COALESCE(SUM(amount), 0) as total
      FROM reconciled_portal
      WHERE {where_reconciled}
    """).fetchone()

    # Query reconciled metrics (Bank)
    rec_bank = conn.execute(f"""
      SELECT COUNT(*) as count, COALESCE(SUM(amount), 0) as total
      FROM reconciled_bank
      WHERE {where_reconciled}
    """).fetchone()

    # Query unreconciled metrics (Portal)
    unrec_portal = conn.execute(f"""
      SELECT COUNT(*) as count, COALESCE(SUM(amount), 0) as total
      FROM unreconciled_portal
      WHERE {where_unreconciled}
    """).fetchone()

    # Query unreconciled metrics (Bank)
    unrec_bank = conn.execute(f"""
      SELECT COUNT(*) as count, COALESCE(SUM(amount), 0) as total
      FROM unreconciled_bank
      WHERE {where_unreconciled}
    """).fetchone()

    metrics = {
      "reconciled_portal_count": rec_portal["count"] if rec_portal else 0,
      "reconciled_portal_value": float(rec_portal["total"]) if rec_portal else 0.0,
      "reconciled_bank_count": rec_bank["count"] if rec_bank else 0,
      "reconciled_bank_value": float(rec_bank["total"]) if rec_bank else 0.0,
      "unreconciled_portal_count": unrec_portal["count"] if unrec_portal else 0,
      "unreconciled_portal_value": float(unrec_portal["total"]) if unrec_portal else 0.0,
      "unreconciled_bank_count": unrec_bank["count"] if unrec_bank else 0,
      "unreconciled_bank_value": float(unrec_bank["total"]) if unrec_bank else 0.0,
      "rec_revenue_count": 0,
      "rec_revenue_value": 0.0,
    }

    # HNB revenue metric: count/sum of GMV rows where revenue IS NOT NULL
    if bank_filter == "hnb_ipg_gmv":
      _rev_where = (
        f"user_id={int(user_id)} AND channel='ipg' AND UPPER(bank) LIKE 'HNB %'"
        f" AND (`type`='gmv' OR `type` IS NULL OR `type`='')"
        f" AND revenue IS NOT NULL AND revenue != 0"
      )
      if date_from and date_to:
        _rev_where += f" AND DATE(transaction_date) BETWEEN '{date_from}' AND '{date_to}'"
      rev_row = conn.execute(
        f"SELECT COUNT(*) as count, COALESCE(SUM(revenue), 0) as total FROM reconciled_portal WHERE {_rev_where}"
      ).fetchone()
      metrics["rec_revenue_count"] = rev_row["count"] if rev_row else 0
      metrics["rec_revenue_value"] = float(rev_row["total"]) if rev_row else 0.0

    # Calculate missing dates in portal (dates in range with NO transactions)
    # Only calculate when a bank is selected
    portal_missing_dates = []
    bank_missing_dates = []

    if date_from and date_to and bank_filter:
      # Generate all dates in the range
      start_date = datetime.strptime(date_from, "%Y-%m-%d")
      end_date = datetime.strptime(date_to, "%Y-%m-%d")
      all_dates = []
      current = start_date
      while current <= end_date:
        all_dates.append(current.strftime("%Y-%m-%d"))
        current += timedelta(days=1)

      # Find dates with transactions in portal (reconciled + unreconciled) using transaction_date
      portal_dates_query = conn.execute(f"""
        SELECT DISTINCT DATE(transaction_date) as txn_date
        FROM reconciled_portal
        WHERE {where_dates}
          AND DATE(transaction_date) BETWEEN '{date_from}' AND '{date_to}'
        UNION
        SELECT DISTINCT DATE(transaction_date) as txn_date
        FROM unreconciled_portal
        WHERE {where_dates}
          AND DATE(transaction_date) BETWEEN '{date_from}' AND '{date_to}'
      """).fetchall()

      portal_dates_with_transactions = {str(row["txn_date"]) for row in portal_dates_query if row["txn_date"]}

      # Missing dates = all dates - dates with transactions
      portal_missing_dates = [d for d in all_dates if d not in portal_dates_with_transactions]

      # Find dates with transactions in bank (reconciled + unreconciled) using transaction_date
      bank_dates_query = conn.execute(f"""
        SELECT DISTINCT DATE(transaction_date) as txn_date
        FROM reconciled_bank
        WHERE {where_dates}
          AND DATE(transaction_date) BETWEEN '{date_from}' AND '{date_to}'
        UNION
        SELECT DISTINCT DATE(transaction_date) as txn_date
        FROM unreconciled_bank
        WHERE {where_dates}
          AND DATE(transaction_date) BETWEEN '{date_from}' AND '{date_to}'
      """).fetchall()

      bank_dates_with_transactions = {str(row["txn_date"]) for row in bank_dates_query if row["txn_date"]}

      # Missing dates = all dates - dates with transactions
      bank_missing_dates = [d for d in all_dates if d not in bank_dates_with_transactions]

    # Build table data (summary by gateway/bank) with source filter
    table_where_base = f"user_id={int(user_id)}"
    if channel_filter:
      table_where_base += f" AND channel='{channel_filter}'"
    if bank_filter:
      # HNB IPG GMV and HNB Revenue both store gateway names directly in bank column (e.g. "HNB - USD")
      if bank_filter in ("hnb_ipg_gmv", "hnb_revenue"):
        table_where_base += " AND UPPER(bank) LIKE 'HNB %' AND channel='ipg'"
        if bank_filter == "hnb_ipg_gmv":
          table_where_base += " AND (type='gmv' OR type IS NULL)"
        else:
          table_where_base += " AND type='revenue'"
      elif bank_filter == "seylan_test":
        table_where_base += f" AND {_seylan_test_bank_sql()} AND channel='ipg'"
      else:
        table_where_base += f" AND bank='{bank_filter}'"

    # Determine which tables to query based on source filter
    if source_filter == "bank":
      reconciled_table = "reconciled_bank"
      unreconciled_table = "unreconciled_bank"
    else:  # default to webxpay (portal)
      reconciled_table = "reconciled_portal"
      unreconciled_table = "unreconciled_portal"

    # Build WHERE clauses with date filters using transaction_date
    # Always include rows with NULL transaction_date (undated rows should never be hidden)
    table_where_rec = table_where_base
    table_where_unrec = table_where_base
    if date_from and date_to:
      table_where_rec += f" AND (transaction_date IS NULL OR DATE(transaction_date) BETWEEN '{date_from}' AND '{date_to}')"
      table_where_unrec += f" AND (transaction_date IS NULL OR DATE(transaction_date) BETWEEN '{date_from}' AND '{date_to}')"

    # Query reconciled data grouped by channel and bank
    # rec_revenue includes: type='revenue' rows (IPG) + revenue column on GMV rows (HNB POS)
    # For Seylan MPGS banks, extract gateway name from raw_json
    reconciled_data_raw = conn.execute(f"""
      SELECT
        channel,
        bank,
        raw_json,
        type,
        amount,
        revenue
      FROM {reconciled_table}
      WHERE {table_where_rec}
    """).fetchall()

    # Unreconciled data
    unreconciled_data_raw = conn.execute(f"""
      SELECT
        channel,
        bank,
        raw_json,
        type,
        amount,
        revenue
      FROM {unreconciled_table}
      WHERE {table_where_unrec}
    """).fetchall()

    # Helper to extract gateway from raw_json for Seylan MPGS banks
    def normalize_bank_for_grouping(row, gateway):
      """Normalize bank field for grouping - combine Seylan Bank LKR variants"""
      bank = row.get("bank", "")
      if str(bank).lower() in {label.lower() for label in SEYLAN_TEST_BANK_LABELS} | {"seylan_test"}:
        return SEYLAN_UI_NAME
      if str(bank).lower() == "sampath":
        return SAMPATH_DISPLAY_NAME
      # If gateway is "Seylan Bank - LKR", normalize all Seylan MPGS banks to combine them
      if gateway == "Seylan Bank - LKR" and bank in ["seylan_mpgs_288", "seylan_mpgs_250", "seylan_mpgs_251", "seylan_mpgs_313", "seylan_mpgs_326"]:
        return "seylan_bank_lkr"  # Normalized bank for grouping
      return bank

    def extract_gateway(row):
      bank = row.get("bank", "")
      display_bank = _dashboard_bank_name(bank)
      if display_bank != bank:
        return display_bank
      if bank not in ["seylan_mpgs_288", "seylan_mpgs_250", "seylan_mpgs_251", "seylan_mpgs_313", "seylan_mpgs_326"]:
        return bank

      raw_json_str = row.get("raw_json", "")
      if not raw_json_str:
        return bank

      try:
        data = json.loads(raw_json_str)
        # Try to find Gateway column
        for key in data.keys():
          if key.lower() in ["gateway", "payment gateway", "payment_gateway"]:
            gateway_value = str(data[key]).strip()
            if gateway_value and gateway_value.lower() not in ["", "none", "null"]:
              # Normalize ONLY exact "Seylan Bank - LKR" variations to combine them
              # Remove spaces, hyphens, underscores and check for exact match
              gw_normalized = gateway_value.lower().replace(" ", "").replace("-", "").replace("_", "")
              if gw_normalized == "seylanbanklkr":
                return "Seylan Bank - LKR"
              return gateway_value
      except:
        pass

      return bank

    # For DFCC: fetch WEBXPAY INCOME from bank data instead of calculated revenue (reconciled only)
    dfcc_webxpay_income = {"reconciled": 0.0, "reconciled_count": 0}
    if not bank_filter or bank_filter == "dfcc":
      # Fetch DFCC WEBXPAY INCOME from reconciled_bank only
      dfcc_rec_bank_where = f"user_id={int(user_id)} AND channel='pos' AND bank='dfcc'"
      if date_from and date_to:
        dfcc_rec_bank_where += f" AND DATE(transaction_date) BETWEEN '{date_from}' AND '{date_to}'"
      dfcc_rec_bank_rows = conn.execute(f"""
        SELECT raw_json FROM reconciled_bank WHERE {dfcc_rec_bank_where}
      """).fetchall()
      for r in dfcc_rec_bank_rows:
        if r["raw_json"]:
          try:
            data = json.loads(r["raw_json"])
            webxpay_income = float(data.get("WEBXPAY INCOME") or data.get("WEBXPAY_INCOME") or 0)
            dfcc_webxpay_income["reconciled"] += webxpay_income
            if webxpay_income:
              dfcc_webxpay_income["reconciled_count"] += 1
          except:
            pass

    # Aggregate reconciled data
    reconciled_groups = {}
    for row in reconciled_data_raw:
      channel = row["channel"] or "unknown"
      gateway = extract_gateway(row)
      bank = normalize_bank_for_grouping(row, gateway)
      key = (channel, bank, gateway)

      if key not in reconciled_groups:
        reconciled_groups[key] = {
          "channel": channel,
          "bank": bank,
          "gateway": gateway,
          "rec_gmv_volume": 0,
          "rec_gmv_value": 0.0,
          "rec_revenue_volume": 0,
          "rec_revenue_value": 0.0
        }

      row_type = row.get("type", "gmv")
      amount = float(row.get("amount", 0) or 0)
      revenue_val = float(row.get("revenue", 0) or 0)

      if row_type == "gmv":
        reconciled_groups[key]["rec_gmv_volume"] += 1
        reconciled_groups[key]["rec_gmv_value"] += amount
        # For DFCC: skip counting revenue here (will use WEBXPAY INCOME from bank)
        if row.get("bank") != "dfcc" and row.get("revenue") is not None:
          reconciled_groups[key]["rec_revenue_volume"] += 1
          reconciled_groups[key]["rec_revenue_value"] += revenue_val
      elif row_type == "revenue":
        reconciled_groups[key]["rec_revenue_volume"] += 1
        reconciled_groups[key]["rec_revenue_value"] += amount

    # Aggregate unreconciled data
    unreconciled_groups = {}
    for row in unreconciled_data_raw:
      channel = row["channel"] or "unknown"
      gateway = extract_gateway(row)
      bank = normalize_bank_for_grouping(row, gateway)
      key = (channel, bank, gateway)

      if key not in unreconciled_groups:
        unreconciled_groups[key] = {
          "channel": channel,
          "bank": bank,
          "gateway": gateway,
          "unrec_gmv_volume": 0,
          "unrec_gmv_value": 0.0,
          "unrec_revenue_volume": 0,
          "unrec_revenue_value": 0.0
        }

      row_type = row.get("type", "gmv")
      amount = float(row.get("amount", 0) or 0)
      revenue_val = float(row.get("revenue", 0) or 0)

      if row_type == "gmv":
        unreconciled_groups[key]["unrec_gmv_volume"] += 1
        unreconciled_groups[key]["unrec_gmv_value"] += amount
        # For DFCC: skip counting revenue here (will use WEBXPAY INCOME from bank)
        if row.get("bank") != "dfcc" and row.get("revenue") is not None:
          unreconciled_groups[key]["unrec_revenue_volume"] += 1
          unreconciled_groups[key]["unrec_revenue_value"] += revenue_val
      elif row_type == "revenue":
        unreconciled_groups[key]["unrec_revenue_volume"] += 1
        unreconciled_groups[key]["unrec_revenue_value"] += amount

    reconciled_data = list(reconciled_groups.values())
    unreconciled_data = list(unreconciled_groups.values())

    # Combine data by (channel, bank, gateway)
    bank_data_map = {}

    # Add reconciled data
    for row in reconciled_data:
      bank = row["bank"]
      channel = row["channel"] or "unknown"
      gateway = row["gateway"]
      key = (channel, bank, gateway)
      bank_data_map[key] = {
        "type": channel,
        "bank": bank,
        "gateway": gateway,
        "rec_gmv_volume": row["rec_gmv_volume"] or 0,
        "rec_gmv_value": float(row["rec_gmv_value"] or 0),
        "rec_revenue_volume": row["rec_revenue_volume"] or 0,
        "rec_revenue_value": float(row["rec_revenue_value"] or 0),
        "unrec_gmv_volume": 0,
        "unrec_gmv_value": 0.0,
        "unrec_revenue_volume": 0,
        "unrec_revenue_value": 0.0
      }

    # Add unreconciled data
    for row in unreconciled_data:
      bank = row["bank"]
      channel = row["channel"] or "unknown"
      gateway = row["gateway"]
      key = (channel, bank, gateway)
      if key not in bank_data_map:
        bank_data_map[key] = {
          "type": channel,
          "bank": bank,
          "gateway": gateway,
          "rec_gmv_volume": 0,
          "rec_gmv_value": 0.0,
          "rec_revenue_volume": 0,
          "rec_revenue_value": 0.0,
          "unrec_gmv_volume": 0,
          "unrec_gmv_value": 0.0,
          "unrec_revenue_volume": 0,
          "unrec_revenue_value": 0.0
        }
      bank_data_map[key]["unrec_gmv_volume"] = row["unrec_gmv_volume"] or 0
      bank_data_map[key]["unrec_gmv_value"] = float(row["unrec_gmv_value"] or 0)
      bank_data_map[key]["unrec_revenue_volume"] = row["unrec_revenue_volume"] or 0
      bank_data_map[key]["unrec_revenue_value"] = float(row["unrec_revenue_value"] or 0)

    # Apply DFCC WEBXPAY INCOME to the DFCC row (replace calculated revenue with WEBXPAY INCOME - reconciled only)
    dfcc_key = ("pos", "dfcc", "dfcc")
    if dfcc_key in bank_data_map:
      bank_data_map[dfcc_key]["rec_revenue_volume"] = dfcc_webxpay_income["reconciled_count"]
      bank_data_map[dfcc_key]["rec_revenue_value"] = round(dfcc_webxpay_income["reconciled"], 2)
    elif dfcc_webxpay_income["reconciled"]:
      # DFCC data exists but wasn't in bank_data_map yet - add it
      bank_data_map[dfcc_key] = {
        "type": "pos",
        "bank": "dfcc",
        "gateway": "dfcc",
        "rec_gmv_volume": 0,
        "rec_gmv_value": 0.0,
        "rec_revenue_volume": dfcc_webxpay_income["reconciled_count"],
        "rec_revenue_value": round(dfcc_webxpay_income["reconciled"], 2),
        "unrec_gmv_volume": 0,
        "unrec_gmv_value": 0.0,
        "unrec_revenue_volume": 0,
        "unrec_revenue_value": 0.0
      }

    # Convert to list: POS first, then IPG, then by gateway name
    def txn_sort_key(x):
      type_order = {"pos": 0, "ipg": 1}
      return (type_order.get(x["type"], 2), x["gateway"])

    table_data = sorted(
      [v for v in bank_data_map.values() if v.get("bank") != "hnb_monthly"],
      key=txn_sort_key,
    )

    # Calculate age analysis for unreconciled transactions (portal side only)
    age_analysis_data = []
    today = datetime.now().date()

    # Query only portal unreconciled table
    try:
      age_where = f"user_id = {user_id} AND bank != 'hnb_monthly'"
      if channel_filter:
        age_where += f" AND channel='{channel_filter}'"
      if bank_filter:
        if bank_filter in ("hnb_ipg_gmv", "hnb_revenue"):
          age_where += " AND UPPER(bank) LIKE 'HNB %' AND channel='ipg'"
        elif bank_filter == "seylan_test":
          age_where += f" AND {_seylan_test_bank_sql()} AND channel='ipg'"
        else:
          age_where += f" AND bank='{bank_filter}'"
      if date_from and date_to:
        age_where += f" AND DATE(transaction_date) BETWEEN '{date_from}' AND '{date_to}'"

      age_query = f"""
        SELECT
          channel,
          bank,
          transaction_date,
          inserted_at,
          amount
        FROM unreconciled_portal
        WHERE {age_where}
      """

      age_rows = conn.execute(age_query).fetchall()

      # Group by channel and bank
      age_groups = {}

      for row in age_rows:
        channel = row["channel"] or "unknown"
        bank = _dashboard_bank_name(row["bank"] or "unknown")
        txn_date = row["transaction_date"]
        amount = float(row["amount"] or 0)

        # Calculate age in days
        if txn_date:
          if isinstance(txn_date, str):
            try:
              txn_date = datetime.strptime(txn_date, "%Y-%m-%d").date()
            except:
              continue
          elif hasattr(txn_date, 'date'):
            txn_date = txn_date.date()
          age_days = (today - txn_date).days
        else:
          # Fallback to inserted_at for summary-mode banks (e.g. HNB POS) where transaction_date is NULL
          fallback = row["inserted_at"]
          if fallback is None:
            continue
          if isinstance(fallback, str):
            try:
              fallback = datetime.strptime(fallback, "%Y-%m-%d %H:%M:%S").date()
            except:
              try:
                fallback = datetime.strptime(fallback, "%Y-%m-%d").date()
              except:
                continue
          elif hasattr(fallback, 'date'):
            fallback = fallback.date()
          age_days = (today - fallback).days

        # Determine age bucket
        if age_days <= 7:
          bucket = "age_0_7"
        elif age_days <= 14:
          bucket = "age_8_14"
        elif age_days <= 21:
          bucket = "age_15_21"
        elif age_days <= 28:
          bucket = "age_22_28"
        elif age_days <= 35:
          bucket = "age_29_35"
        elif age_days <= 42:
          bucket = "age_36_42"
        else:
          bucket = "age_over_42"

        # Initialize group if needed
        key = (channel, bank)
        if key not in age_groups:
          age_groups[key] = {
            "type": channel,
            "gateway": bank,
            "age_0_7_volume": 0,
            "age_0_7_value": 0.0,
            "age_8_14_volume": 0,
            "age_8_14_value": 0.0,
            "age_15_21_volume": 0,
            "age_15_21_value": 0.0,
            "age_22_28_volume": 0,
            "age_22_28_value": 0.0,
            "age_29_35_volume": 0,
            "age_29_35_value": 0.0,
            "age_36_42_volume": 0,
            "age_36_42_value": 0.0,
            "age_over_42_volume": 0,
            "age_over_42_value": 0.0,
          }

        # Increment volume and value
        age_groups[key][f"{bucket}_volume"] += 1
        age_groups[key][f"{bucket}_value"] += amount

      # Add to age_analysis_data
      for group in age_groups.values():
        age_analysis_data.append(group)

    except Exception as e:
      print(f"Error calculating age analysis: {e}")
      pass

    # Sort: POS first, then IPG, then by gateway name
    def sort_key(item):
      type_order = {"pos": 0, "ipg": 1}
      return (type_order.get(item["type"], 2), item["gateway"])

    age_analysis_data = sorted(
      [g for g in age_analysis_data if g.get("gateway") != "hnb_monthly"],
      key=sort_key,
    )

  finally:
    conn.close()

  return render_template(
    "dashboard.html",
    metrics=metrics,
    portal_missing_dates=portal_missing_dates,
    bank_missing_dates=bank_missing_dates,
    available_banks=available_banks,
    banks_by_channel_json=banks_by_channel_json,
    table_data=table_data,
    age_analysis_data=age_analysis_data,
    filters={
      "channel": channel_filter,
      "type": type_filter,
      "bank": bank_filter,
      "source": source_filter,
      "date_from": date_from,
      "date_to": date_to
    }
  )

def _recalculate_hnb_pos_revenue(user_id: int):
  """
  Recalculate per-transaction HNB POS Daily revenue from mdr_config rates.
  HNB Daily only (bank='hnb').
  For each reconciled/unreconciled portal transaction:
    - Match mid with mdr_config WHERE bank='hnb'
    - Find config whose effective_from <= transaction_date (or uploaded_at if no effective_from)
    - revenue = (AMOUNT * mdr_pct / 100) - (AMOUNT * bank_cost / 100)
  Saves directly into reconciled_portal.revenue and unreconciled_portal.revenue.
  """
  conn = db.connect()
  try:
    configs = conn.execute(
      "SELECT mid, mdr_pct, bank_cost, COALESCE(effective_from, DATE(uploaded_at)) as eff_date FROM mdr_config "
      "WHERE user_id=? AND bank='hnb' ORDER BY mid, eff_date",
      (int(user_id),)
    ).fetchall()

    if not configs:
      return

    # Normalize MID by stripping leading zeros for matching
    def normalize_mid(mid):
      return str(mid or "").strip().lstrip("0") or "0"

    mid_configs = defaultdict(list)
    for row in configs:
      eff_date = str(row["eff_date"])[:10]
      normalized_mid = normalize_mid(row["mid"])
      mid_configs[normalized_mid].append(
        (eff_date, float(row["mdr_pct"]), float(row["bank_cost"]))
      )
    for mk in mid_configs:
      mid_configs[mk].sort(key=lambda x: x[0])

    def _calc_revenue(mid, txn_date, amount):
      normalized_mid = normalize_mid(mid)
      cfg_list = mid_configs.get(normalized_mid)
      if not cfg_list:
        return None
      dates = [c[0] for c in cfg_list]
      if txn_date:
        idx = bisect.bisect_right(dates, str(txn_date)[:10]) - 1
        if idx < 0:
          idx = 0
      else:
        idx = len(cfg_list) - 1
      _, mdr_pct, bank_cost = cfg_list[idx]
      # Revenue = (AMOUNT * mdr_pct / 100) - (AMOUNT * bank_cost / 100)
      amt = float(amount or 0)
      return round((amt * mdr_pct / 100) - (amt * bank_cost / 100), 2)

    # Update reconciled_portal
    rec_txns = conn.execute(
      "SELECT id, mid, transaction_date, amount FROM reconciled_portal "
      "WHERE user_id=? AND channel='pos' AND bank='hnb'",
      (int(user_id),)
    ).fetchall()

    for txn in rec_txns:
      rev = _calc_revenue(txn["mid"], txn["transaction_date"], txn["amount"])
      conn.execute(
        "UPDATE reconciled_portal SET revenue=? WHERE id=?",
        (rev, int(txn["id"]))
      )

    # Clear unreconciled_portal revenue (no revenue calculation for unreconciled HNB)
    conn.execute(
      "UPDATE unreconciled_portal SET revenue=NULL WHERE user_id=? AND channel='pos' AND bank='hnb'",
      (int(user_id),)
    )

    conn.commit()
  except Exception as e:
    print(f"[_recalculate_hnb_pos_revenue] error: {e}")
  finally:
    conn.close()


def _recalculate_dfcc_pos_revenue(user_id: int):
  """
  Recalculate per-transaction DFCC POS revenue from mdr_config rates.
  DFCC only (bank='dfcc').
  For each reconciled/unreconciled portal transaction:
    - Match mid with mdr_config WHERE bank='dfcc'
    - Find config whose effective_from <= transaction_date (or uploaded_at if no effective_from)
    - revenue = (AMOUNT * mdr_pct / 100) - (AMOUNT * bank_cost / 100)
  Saves directly into reconciled_portal.revenue and unreconciled_portal.revenue.
  """
  conn = db.connect()
  try:
    configs = conn.execute(
      "SELECT mid, mdr_pct, bank_cost, COALESCE(effective_from, DATE(uploaded_at)) as eff_date FROM mdr_config "
      "WHERE user_id=? AND bank='dfcc' ORDER BY mid, eff_date",
      (int(user_id),)
    ).fetchall()

    if not configs:
      return

    # Normalize MID by stripping leading zeros for matching
    def normalize_mid(mid):
      return str(mid or "").strip().lstrip("0") or "0"

    mid_configs = defaultdict(list)
    for row in configs:
      eff_date = str(row["eff_date"])[:10]
      normalized_mid = normalize_mid(row["mid"])
      mid_configs[normalized_mid].append(
        (eff_date, float(row["mdr_pct"]), float(row["bank_cost"]))
      )
    for mk in mid_configs:
      mid_configs[mk].sort(key=lambda x: x[0])

    def _calc_revenue(mid, txn_date, amount):
      normalized_mid = normalize_mid(mid)
      cfg_list = mid_configs.get(normalized_mid)
      if not cfg_list:
        return None
      dates = [c[0] for c in cfg_list]
      if txn_date:
        idx = bisect.bisect_right(dates, str(txn_date)[:10]) - 1
        if idx < 0:
          idx = 0
      else:
        idx = len(cfg_list) - 1
      _, mdr_pct, bank_cost = cfg_list[idx]
      # Revenue = (AMOUNT * mdr_pct / 100) - (AMOUNT * bank_cost / 100)
      amt = float(amount or 0)
      return round((amt * mdr_pct / 100) - (amt * bank_cost / 100), 2)

    # Update reconciled_portal for DFCC
    rec_txns = conn.execute(
      "SELECT id, mid, transaction_date, amount FROM reconciled_portal "
      "WHERE user_id=? AND channel='pos' AND bank='dfcc'",
      (int(user_id),)
    ).fetchall()

    for txn in rec_txns:
      rev = _calc_revenue(txn["mid"], txn["transaction_date"], txn["amount"])
      conn.execute(
        "UPDATE reconciled_portal SET revenue=? WHERE id=?",
        (rev, int(txn["id"]))
      )

    # Clear unreconciled_portal revenue (no revenue calculation for unreconciled DFCC)
    conn.execute(
      "UPDATE unreconciled_portal SET revenue=NULL WHERE user_id=? AND channel='pos' AND bank='dfcc'",
      (int(user_id),)
    )

    conn.commit()
  except Exception as e:
    print(f"[_recalculate_dfcc_pos_revenue] error: {e}")
  finally:
    conn.close()


def _recalculate_hnb_monthly_pos_revenue(user_id: int):
  """
  Recalculate per-transaction HNB POS Monthly revenue from mdr_config rates.
  HNB Monthly only (bank='hnb_monthly').
  For each reconciled portal transaction:
    - Match mid with mdr_config WHERE bank='hnb' (uses same MDR config as HNB Daily)
    - Find config whose effective_from <= transaction_date (or uploaded_at if no effective_from)
    - revenue = (AMOUNT * mdr_pct / 100) - (AMOUNT * bank_cost / 100)
  Saves directly into reconciled_portal.revenue. No revenue for unreconciled.
  """
  conn = db.connect()
  try:
    # Use HNB config (same MDR rates apply to both Daily and Monthly)
    configs = conn.execute(
      "SELECT mid, mdr_pct, bank_cost, COALESCE(effective_from, DATE(uploaded_at)) as eff_date FROM mdr_config "
      "WHERE user_id=? AND bank='hnb' ORDER BY mid, eff_date",
      (int(user_id),)
    ).fetchall()

    if not configs:
      return

    # Normalize MID by stripping leading zeros for matching
    def normalize_mid(mid):
      return str(mid or "").strip().lstrip("0") or "0"

    mid_configs = defaultdict(list)
    for row in configs:
      eff_date = str(row["eff_date"])[:10]
      normalized_mid = normalize_mid(row["mid"])
      mid_configs[normalized_mid].append(
        (eff_date, float(row["mdr_pct"]), float(row["bank_cost"]))
      )
    for mk in mid_configs:
      mid_configs[mk].sort(key=lambda x: x[0])

    def _calc_revenue(mid, txn_date, amount):
      normalized_mid = normalize_mid(mid)
      cfg_list = mid_configs.get(normalized_mid)
      if not cfg_list:
        return None
      dates = [c[0] for c in cfg_list]
      if txn_date:
        idx = bisect.bisect_right(dates, str(txn_date)[:10]) - 1
        if idx < 0:
          idx = 0
      else:
        idx = len(cfg_list) - 1
      _, mdr_pct, bank_cost = cfg_list[idx]
      # Revenue = (AMOUNT * mdr_pct / 100) - (AMOUNT * bank_cost / 100)
      amt = float(amount or 0)
      return round((amt * mdr_pct / 100) - (amt * bank_cost / 100), 2)

    # Update reconciled_portal for HNB Monthly
    rec_txns = conn.execute(
      "SELECT id, mid, transaction_date, amount FROM reconciled_portal "
      "WHERE user_id=? AND channel='pos' AND bank='hnb_monthly'",
      (int(user_id),)
    ).fetchall()

    for txn in rec_txns:
      rev = _calc_revenue(txn["mid"], txn["transaction_date"], txn["amount"])
      conn.execute(
        "UPDATE reconciled_portal SET revenue=? WHERE id=?",
        (rev, int(txn["id"]))
      )

    # Also calculate revenue for unreconciled_portal
    unrec_txns = conn.execute(
      "SELECT id, mid, transaction_date, amount FROM unreconciled_portal "
      "WHERE user_id=? AND channel='pos' AND bank='hnb_monthly'",
      (int(user_id),)
    ).fetchall()

    for txn in unrec_txns:
      rev = _calc_revenue(txn["mid"], txn["transaction_date"], txn["amount"])
      conn.execute(
        "UPDATE unreconciled_portal SET revenue=? WHERE id=?",
        (rev, int(txn["id"]))
      )

    conn.commit()
  except Exception as e:
    print(f"[_recalculate_hnb_monthly_pos_revenue] error: {e}")
  finally:
    conn.close()


@app.get("/")
@login_required
def home():
  msg = request.args.get("msg")
  reconciliation_error_log, reconciliation_error_trace = _load_last_reconciliation_error()
  user_id = int(session["user_id"])

  q_channel = (request.args.get("channel") or "").strip().lower()
  q_bank = (request.args.get("bank") or "").strip().lower()
  q_metric = (request.args.get("metric") or "").strip().lower()

  # Allow setting channel even without bank (for sidebar navigation)
  if q_channel and q_channel in ("pos", "ipg"):
    session["recon_channel"] = q_channel
    # Restore channel-specific bank if available (preserved from previous visit)
    if f"recon_bank_{q_channel}" in session:
      session["recon_bank"] = session[f"recon_bank_{q_channel}"]
    else:
      # No saved bank for this channel - clear generic bank to use defaults
      session.pop("recon_bank", None)

  if q_channel and q_bank:
    try:
      q_channel, q_bank = db.validate_mode(q_channel, q_bank)
      session["recon_channel"] = q_channel
      session["recon_bank"] = q_bank
      # Save bank per channel so it persists when user switches channels and returns
      session[f"recon_bank_{q_channel}"] = q_bank
    except Exception:
      pass

  if q_metric in ("gmv", "revenue"):
    session["recon_metric"] = q_metric

  ch, bk = _get_current_mode()
  metric = _get_current_metric()

  # Sidebar active state: read channel directly from session so it reflects
  # the navigation click even if _get_current_mode falls back due to bank validation
  _session_ch = (session.get("recon_channel") or "").strip().lower()
  selected_channel = _session_ch if _session_ch in ("pos", "ipg") else ch

  # ✅ PERFORMANCE: Only load GMV sidebar data when metric is GMV (not revenue)
  portal_daily = []
  last_bank_payment_dates = []
  remaining_amounts = {
    "portal_remaining_amount": None,
    "bank_remaining_amount": None,
    "difference": None,
    "bank_plus_sum": None,
    "bank_minus_sum": None,
  }

  # ✅ HNB IPG GMV gateway-wise stats
  hnb_gateway_stats = {}

  # ✅ HNB Revenue date-wise stats
  hnb_revenue_date_stats = {}

  if metric == "gmv":
    portal_daily = get_portal_daily_from_unreconciled_excel(user_id, limit=60, channel=ch, bank=bk)
    last_bank_payment_dates = get_last_bank_payment_dates(user_id, limit_dates=10, channel=ch, bank=bk)
    remaining_amounts = get_remaining_amounts(user_id, channel=ch, bank=bk)

    # Load HNB gateway-wise stats when on HNB IPG GMV or IPG channel
    if ch == "ipg" and bk == "hnb_ipg_gmv":
      hnb_gateway_stats = get_hnb_gateway_stats(user_id)

  # ✅ Revenue dashboards (separate)
  commercial_daily_revenue = []
  commercial_total_revenue = None

  justpay_daily_revenue = []
  justpay_total_revenue = None

  seylan_mpgs_daily_revenue = []
  seylan_mpgs_total_revenue = None
  seylan_mpgs_total_volume = 0

  hnb_usd_usd_daily_revenue = []
  hnb_usd_usd_total_revenue = None




  def _read_daily_revenue_xlsx(bank_key: str):
    """
    Reads revenue_user_<id>_ipg_<bank_key>.xlsx -> DAILY_REVENUE sheet.

    Supports:
      - DATE
      - TXN_DATE
      - DATE_RANGE   (e.g. '2026-01-05 to 2026-01-07')
    """

    out_rev = output_revenue_xlsx_path(user_id, ch, bank_key)
    if not out_rev.exists():
      return [], None

    try:
      df_rev = pd.read_excel(out_rev, sheet_name="DAILY_REVENUE")
    except Exception:
      try:
        df_rev = pd.read_excel(out_rev, sheet_name="Daily_Revenue")
      except Exception:
        return [], None

    # ✅ Find date / label column
    date_col = None
    for c in df_rev.columns:
      if str(c).strip().upper() in ("DATE", "TXN_DATE", "DATE_RANGE"):
        date_col = c
        break

    # ✅ Find revenue column
    revenue_col = None
    for c in df_rev.columns:
      if str(c).strip().upper() == "REVENUE":
        revenue_col = c
        break

    if not date_col or not revenue_col:
      return [], None

    # ✅ Clean revenue
    df_rev[revenue_col] = (
      pd.to_numeric(df_rev[revenue_col], errors="coerce")
        .fillna(0)
    )

    daily = [
      {
        "date": str(r[date_col]),
        "revenue": float(r[revenue_col]),
      }
      for _, r in df_rev.iterrows()
    ]

    total = round(float(df_rev[revenue_col].sum()), 4)

    return daily, total

  def _get_revenue_from_portal(portal_bank: str):
    """Query reconciled_portal for all accumulated daily revenue for a bank (carry-forward)."""
    try:
      _conn = db.connect()
      _rows = _conn.execute(
        "SELECT transaction_date, COUNT(*) as volume, SUM(amount) as revenue "
        "FROM reconciled_portal "
        "WHERE user_id=? AND channel='ipg' AND bank=? AND `type`='revenue' "
        "GROUP BY transaction_date ORDER BY transaction_date",
        (int(user_id), portal_bank)
      ).fetchall()
      _conn.close()
      daily = [{"date": str(r["transaction_date"])[:10], "revenue": float(r["revenue"] or 0)} for r in _rows]
      total = sum(r["revenue"] for r in daily)
      return daily, (total if daily else None)
    except Exception:
      return [], None

  # ✅ Load all accumulated revenue for the selected bank from reconciled_portal (carry-forward)
  if metric == "revenue" and ch == "ipg":
      if bk == "commercial":
        commercial_daily_revenue, commercial_total_revenue = _get_revenue_from_portal("commercial")

      elif bk == "seylan_justpay":
        justpay_daily_revenue, justpay_total_revenue = _get_revenue_from_portal("seylan_justpay")

      elif bk == "seylan_mpgs_revenue":
        # Read revenue from GMV rows in reconciled_portal (revenue stored on GMV rows, grouped by bank)
        # Show all revenue data where revenue IS NOT NULL (includes revenue=0)
        try:
          _conn_seylan = db.connect()

          # Check if there's an active (non-undone) revenue run
          _latest_run = _conn_seylan.execute(
            "SELECT id FROM recon_runs "
            "WHERE user_id=? AND channel='ipg' AND bank='seylan_mpgs_revenue' AND undone_at IS NULL "
            "ORDER BY id DESC LIMIT 1",
            (int(user_id),)
          ).fetchone()

          if _latest_run:
            # Fetch all revenue data (revenue IS NOT NULL includes revenue=0)
            _rows = _conn_seylan.execute(
              "SELECT bank, transaction_date, COUNT(*) as volume, SUM(revenue) as revenue "
              "FROM reconciled_portal "
              "WHERE user_id=? AND channel='ipg' "
              "AND bank IN ('seylan_mpgs_288', 'seylan_mpgs_250', 'seylan_mpgs_251', 'seylan_mpgs_313', 'seylan_mpgs_326') "
              "AND `type`='gmv' AND revenue IS NOT NULL "
              "GROUP BY bank, transaction_date ORDER BY bank, transaction_date",
              (int(user_id),)
            ).fetchall()
          else:
            # No revenue run yet - show empty data
            _rows = []

          _conn_seylan.close()

          # Group by bank for display (bank = gateway classification)
          if _rows:
            from collections import defaultdict
            bank_data = defaultdict(lambda: {"daily": [], "total": 0.0, "total_volume": 0})

            # Map bank names to display names (based on gateway classification)
            bank_display = {
              "seylan_mpgs_288": "Seylan Bank - USD",
              "seylan_mpgs_250": "Seylan Bank - LKR (LECO/WEBXPAY)",
              "seylan_mpgs_251": "Seylan Bank - LKR (Other)",
              "seylan_mpgs_313": "Google Pay - LKR (MPGS)",
              "seylan_mpgs_326": "SLT (Google Pay / Seylan Bank)",
            }

            for row in _rows:
              bank_name = str(row["bank"])
              display_name = bank_display.get(bank_name, bank_name)
              revenue = float(row["revenue"] or 0)
              volume = int(row["volume"] or 0)
              bank_data[display_name]["daily"].append({
                "date": str(row["transaction_date"])[:10],
                "volume": volume,
                "revenue": revenue
              })
              bank_data[display_name]["total"] += revenue
              bank_data[display_name]["total_volume"] += volume

            seylan_mpgs_daily_revenue = [
              {
                "gateway": bank_name,
                "daily": data["daily"],
                "total": data["total"],
                "total_volume": data["total_volume"]
              }
              for bank_name, data in bank_data.items()
            ]
            seylan_mpgs_total_revenue = sum(data["total"] for data in bank_data.values())
            seylan_mpgs_total_volume = sum(data["total_volume"] for data in bank_data.values())
          else:
            seylan_mpgs_daily_revenue = []
            seylan_mpgs_total_revenue = None
            seylan_mpgs_total_volume = 0
        except Exception as e:
          seylan_mpgs_daily_revenue = []
          seylan_mpgs_total_revenue = None
          seylan_mpgs_total_volume = 0

      elif bk == "hnb_usd_usd":
        try:
          _conn_usd = db.connect()
          _usd_rows = _conn_usd.execute(
            "SELECT transaction_date, COUNT(*) as volume, SUM(amount) as revenue "
            "FROM reconciled_portal "
            "WHERE user_id=? AND channel='ipg' AND bank='hnb_usd_usd' AND `type`='revenue' "
            "GROUP BY transaction_date ORDER BY transaction_date",
            (int(user_id),)
          ).fetchall()
          _conn_usd.close()
          hnb_usd_usd_daily_revenue = [
            {"date": str(r["transaction_date"])[:10], "volume": int(r["volume"]), "revenue": float(r["revenue"] or 0)}
            for r in _usd_rows
          ]
          hnb_usd_usd_total_revenue = sum(r["revenue"] for r in hnb_usd_usd_daily_revenue) if hnb_usd_usd_daily_revenue else None
        except Exception:
          hnb_usd_usd_daily_revenue = []
          hnb_usd_usd_total_revenue = None

      elif bk == "hnb_revenue":
        # Load HNB Revenue date-wise stats
        hnb_revenue_date_stats = get_hnb_revenue_date_stats(user_id)


  # ✅ HNB Monthly sidebar: date-filtered recon/unrecon counts
  hnb_monthly_recon_count = 0
  hnb_monthly_recon_value = 0.0
  hnb_monthly_unrecon_count = 0
  hnb_monthly_unrecon_value = 0.0
  hnb_m_from = (request.args.get("hnb_m_from") or "").strip()
  hnb_m_to   = (request.args.get("hnb_m_to")   or "").strip()

  # Also fetch revenue data for HNB Monthly (reconciled + unreconciled)
  hnb_monthly_recon_rev_count = 0
  hnb_monthly_recon_rev_value = 0.0
  hnb_monthly_unrecon_rev_count = 0
  hnb_monthly_unrecon_rev_value = 0.0

  if bk == "hnb_monthly":
    try:
      _conn_hm = db.connect()
      recon_where   = "user_id=? AND channel=? AND bank=?"
      recon_params  = [int(user_id), "pos", "hnb_monthly"]
      unrecon_where  = "user_id=? AND channel=? AND bank=?"
      unrecon_params = [int(user_id), "pos", "hnb_monthly"]
      if hnb_m_from:
        recon_where   += " AND DATE(reconciled_at) >= ?"
        recon_params.append(hnb_m_from)
        unrecon_where  += " AND DATE(inserted_at) >= ?"
        unrecon_params.append(hnb_m_from)
      if hnb_m_to:
        recon_where   += " AND DATE(reconciled_at) <= ?"
        recon_params.append(hnb_m_to)
        unrecon_where  += " AND DATE(inserted_at) <= ?"
        unrecon_params.append(hnb_m_to)
      _r = _conn_hm.execute(
        f"SELECT COUNT(*) as cnt, SUM(amount) as val FROM reconciled_portal WHERE {recon_where}",
        recon_params
      ).fetchone()
      _u = _conn_hm.execute(
        f"SELECT COUNT(*) as cnt, SUM(amount) as val FROM unreconciled_portal WHERE {unrecon_where}",
        unrecon_params
      ).fetchone()
      # Fetch revenue data (reconciled)
      _rev = _conn_hm.execute(
        f"SELECT COUNT(*) as cnt, SUM(revenue) as val FROM reconciled_portal WHERE {recon_where} AND revenue IS NOT NULL",
        recon_params
      ).fetchone()
      # Fetch revenue data (unreconciled)
      _unrec_rev = _conn_hm.execute(
        f"SELECT COUNT(*) as cnt, SUM(revenue) as val FROM unreconciled_portal WHERE {unrecon_where} AND revenue IS NOT NULL",
        unrecon_params
      ).fetchone()
      _conn_hm.close()
      hnb_monthly_recon_count   = int(_r["cnt"] or 0)
      hnb_monthly_recon_value   = float(_r["val"] or 0)
      hnb_monthly_unrecon_count = int(_u["cnt"] or 0)
      hnb_monthly_unrecon_value = float(_u["val"] or 0)
      hnb_monthly_recon_rev_count = int(_rev["cnt"] or 0)
      hnb_monthly_recon_rev_value = float(_rev["val"] or 0)
      hnb_monthly_unrecon_rev_count = int(_unrec_rev["cnt"] or 0)
      hnb_monthly_unrecon_rev_value = float(_unrec_rev["val"] or 0)
    except Exception as _hm_err:
      print(f"HNB Monthly sidebar error: {_hm_err}")

  # ✅ HNB & DFCC POS Revenue sidebar data (combined)
  hnb_pos_revenue_daily = []
  hnb_pos_revenue_total = None
  hnb_pos_mdr_uploaded_at = None
  dfcc_pos_revenue_daily = []
  dfcc_pos_revenue_total = None
  # Show revenue sidebar for both HNB and DFCC POS
  if ch == "pos" and bk in ("hnb", "dfcc"):
    try:
      _conn_rev = db.connect()
      # Fetch HNB revenue (reconciled + unreconciled)
      _hnb_rev_rows = _conn_rev.execute(
        """SELECT transaction_date, SUM(txn_count) as txn_count, SUM(gmv) as gmv, SUM(rev) as rev FROM (
          SELECT transaction_date, COUNT(*) as txn_count, SUM(amount) as gmv, SUM(revenue) as rev
          FROM reconciled_portal
          WHERE user_id=? AND channel='pos' AND bank='hnb' AND revenue IS NOT NULL
          GROUP BY transaction_date
          UNION ALL
          SELECT transaction_date, COUNT(*) as txn_count, SUM(amount) as gmv, SUM(revenue) as rev
          FROM unreconciled_portal
          WHERE user_id=? AND channel='pos' AND bank='hnb' AND revenue IS NOT NULL
          GROUP BY transaction_date
        ) combined GROUP BY transaction_date ORDER BY transaction_date""",
        (int(user_id), int(user_id))
      ).fetchall()
      # Fetch DFCC revenue from BANK data (WEBXPAY INCOME column)
      # Get all DFCC bank records with raw_json to extract WEBXPAY INCOME
      _dfcc_bank_rows = _conn_rev.execute(
        """SELECT transaction_date, raw_json FROM reconciled_bank
           WHERE user_id=? AND channel='pos' AND bank='dfcc'
           UNION ALL
           SELECT transaction_date, raw_json FROM unreconciled_bank
           WHERE user_id=? AND channel='pos' AND bank='dfcc'""",
        (int(user_id), int(user_id))
      ).fetchall()

      # Extract WEBXPAY INCOME from raw_json and aggregate by date
      from collections import defaultdict
      dfcc_daily_income = defaultdict(lambda: {"txn_count": 0, "gmv": 0, "revenue": 0})
      for row in _dfcc_bank_rows:
        txn_date = str(row["transaction_date"] or "")[:10]
        if row["raw_json"]:
          try:
            data = json.loads(row["raw_json"])
            webxpay_income = float(data.get("WEBXPAY INCOME") or data.get("WEBXPAY_INCOME") or 0)
            gross_sales = float(data.get("GROSSSALES") or data.get("GROSS_SALES") or data.get("NETSALES") or 0)
            dfcc_daily_income[txn_date]["txn_count"] += 1
            dfcc_daily_income[txn_date]["gmv"] += gross_sales
            dfcc_daily_income[txn_date]["revenue"] += webxpay_income
          except:
            pass

      _dfcc_rev_rows = [
        {"transaction_date": date, "txn_count": data["txn_count"], "gmv": data["gmv"], "rev": data["revenue"]}
        for date, data in sorted(dfcc_daily_income.items())
      ]
      # Get latest MDR config upload (check both HNB and DFCC from same table)
      _latest_hnb = _conn_rev.execute(
        "SELECT MAX(uploaded_at) as lat FROM mdr_config WHERE user_id=? AND bank='hnb'",
        (int(user_id),)
      ).fetchone()
      _latest_dfcc = _conn_rev.execute(
        "SELECT MAX(uploaded_at) as lat FROM mdr_config WHERE user_id=? AND bank='dfcc'",
        (int(user_id),)
      ).fetchone()
      _conn_rev.close()

      # Build HNB daily revenue
      hnb_pos_revenue_daily = [
        {
          "date": str(r["transaction_date"] or "")[:10],
          "txn_count": int(r["txn_count"] or 0),
          "gmv": float(r["gmv"] or 0),
          "revenue": float(r["rev"] or 0),
          "bank": "HNB",
        }
        for r in _hnb_rev_rows
      ]
      # Build DFCC daily revenue
      dfcc_pos_revenue_daily = [
        {
          "date": str(r["transaction_date"] or "")[:10],
          "txn_count": int(r["txn_count"] or 0),
          "gmv": float(r["gmv"] or 0),
          "revenue": float(r["rev"] or 0),
          "bank": "DFCC",
        }
        for r in _dfcc_rev_rows
      ]

      # Calculate totals
      hnb_total = round(sum(r["revenue"] for r in hnb_pos_revenue_daily), 2) if hnb_pos_revenue_daily else 0
      dfcc_total = round(sum(r["revenue"] for r in dfcc_pos_revenue_daily), 2) if dfcc_pos_revenue_daily else 0
      hnb_pos_revenue_total = hnb_total + dfcc_total if (hnb_total or dfcc_total) else None
      dfcc_pos_revenue_total = dfcc_total

      # Get latest upload timestamp
      lat_hnb = _latest_hnb["lat"] if _latest_hnb and _latest_hnb["lat"] else None
      lat_dfcc = _latest_dfcc["lat"] if _latest_dfcc and _latest_dfcc["lat"] else None
      if lat_hnb and lat_dfcc:
        hnb_pos_mdr_uploaded_at = str(max(lat_hnb, lat_dfcc))[:16]
      elif lat_hnb:
        hnb_pos_mdr_uploaded_at = str(lat_hnb)[:16]
      elif lat_dfcc:
        hnb_pos_mdr_uploaded_at = str(lat_dfcc)[:16]
    except Exception as _rev_err:
      print(f"HNB & DFCC POS revenue sidebar error: {_rev_err}")

  return render_template(
      "index.html",
      stats=get_stats(),
      message=msg,
      reconciliation_error_log=reconciliation_error_log,
      reconciliation_error_trace=reconciliation_error_trace,
      portal_daily=portal_daily,
      last_bank_payment_dates=last_bank_payment_dates,
      selected_channel=selected_channel,
      selected_bank=bk,
      selected_metric=metric,
      portal_remaining_amount=remaining_amounts["portal_remaining_amount"],
      bank_remaining_amount=remaining_amounts["bank_remaining_amount"],

      # ✅ HNB IPG GMV gateway-wise stats
      hnb_gateway_stats=hnb_gateway_stats,

      # ✅ HNB Revenue date-wise stats
      hnb_revenue_date_stats=hnb_revenue_date_stats,

      # ✅ Commercial Revenue Dashboard vars
      commercial_daily_revenue=commercial_daily_revenue,
      commercial_total_revenue=commercial_total_revenue,

      # ✅ JustPay Revenue Dashboard vars
      justpay_daily_revenue=justpay_daily_revenue,
      justpay_total_revenue=justpay_total_revenue,

      # ✅ Seylan MPGS Revenue Dashboard vars
      seylan_mpgs_daily_revenue=seylan_mpgs_daily_revenue,
      seylan_mpgs_total_revenue=seylan_mpgs_total_revenue,
      seylan_mpgs_total_volume=seylan_mpgs_total_volume,

      hnb_usd_usd_daily_revenue=hnb_usd_usd_daily_revenue,
      hnb_usd_usd_total_revenue=hnb_usd_usd_total_revenue,

      # ✅ HNB Monthly sidebar counts
      hnb_monthly_recon_count=hnb_monthly_recon_count,
      hnb_monthly_recon_value=hnb_monthly_recon_value,
      hnb_monthly_unrecon_count=hnb_monthly_unrecon_count,
      hnb_monthly_unrecon_value=hnb_monthly_unrecon_value,
      hnb_monthly_recon_rev_count=hnb_monthly_recon_rev_count,
      hnb_monthly_recon_rev_value=hnb_monthly_recon_rev_value,
      hnb_monthly_unrecon_rev_count=hnb_monthly_unrecon_rev_count,
      hnb_monthly_unrecon_rev_value=hnb_monthly_unrecon_rev_value,
      hnb_m_from=hnb_m_from,
      hnb_m_to=hnb_m_to,

      # ✅ HNB & DFCC POS Revenue sidebar
      hnb_pos_revenue_daily=hnb_pos_revenue_daily,
      hnb_pos_revenue_total=hnb_pos_revenue_total,
      hnb_pos_mdr_uploaded_at=hnb_pos_mdr_uploaded_at,
      dfcc_pos_revenue_daily=dfcc_pos_revenue_daily,
      dfcc_pos_revenue_total=dfcc_pos_revenue_total,

    )
@app.post("/reset")
@login_required
def reset():
  user_id = int(session["user_id"])
  ch, bk = _get_current_mode()
  metric = _get_current_metric()

  # =========================================================
  # ✅ HNB USD–USD REVENUE RESET — 2-file flow
  # =========================================================
  if metric == "revenue" and ch == "ipg" and bk == "hnb_usd_usd":
    run_bk = _run_bank_for_metric(ch, bk, metric)  # "hnb_usd_usd_revenue"
    try:
      p = output_revenue_xlsx_path(user_id, ch, bk)
      if p.exists():
        p.unlink()
    except Exception:
      pass

    conn = db.connect()
    try:
      clear_hnb_ipg_usd_usd_revenue_state(conn, user_id=int(user_id))
      conn.execute(
        "DELETE FROM recon_runs WHERE user_id=? AND channel=? AND bank=?",
        (int(user_id), ch, run_bk)
      )
      conn.execute(
        "DELETE FROM revenue_daily WHERE user_id=? AND channel=? AND bank=?",
        (int(user_id), ch, run_bk)
      )
      conn.execute(
        "DELETE FROM reconciled_portal WHERE user_id=? AND channel=? AND bank=? AND `type`='revenue'",
        (int(user_id), ch, _revenue_portal_bank(bk))
      )
      conn.execute(
        "DELETE FROM unreconciled_portal WHERE user_id=? AND channel=? AND bank=? AND `type`='revenue'",
        (int(user_id), ch, _revenue_portal_bank(bk))
      )
      conn.commit()
    finally:
      conn.close()

    db.set_meta(db.last_run_key(ch, run_bk), "", user_id=user_id)
    return redirect(url_for("home", msg="Cleared HNB IPG USD-USD Revenue state."))

  # =========================================================
  # ✅ COMMERCIAL IPG REVENUE RESET
  # =========================================================
  if metric == "revenue" and ch == "ipg" and bk == "commercial":
    try:
      p = output_revenue_xlsx_path(user_id, ch, bk)
      if p.exists():
        p.unlink()
    except Exception:
      pass

    run_bk = "commercial_revenue"
    conn = db.connect()
    try:
      conn.execute(
        "DELETE FROM recon_runs WHERE user_id=? AND channel=? AND bank=?",
        (int(user_id), ch, run_bk)
      )
      conn.execute(
        "DELETE FROM reconciled_portal WHERE user_id=? AND channel=? AND bank=? AND `type`='revenue'",
        (int(user_id), ch, _revenue_portal_bank(bk))
      )
      conn.execute(
        "DELETE FROM unreconciled_portal WHERE user_id=? AND channel=? AND bank=? AND `type`='revenue'",
        (int(user_id), ch, _revenue_portal_bank(bk))
      )
      conn.commit()
    finally:
      conn.close()

    db.set_meta(db.last_run_key(ch, run_bk), "", user_id=user_id)
    return redirect(url_for("home", msg="Cleared Commercial Revenue dashboard only."))

  # =========================================================
  # ✅ SEYLAN JUSTPAY REVENUE RESET (FIXED)
  # =========================================================
  if metric == "revenue" and ch == "ipg" and bk == "seylan_justpay":
    run_bk = "seylan_justpay_revenue"

    try:
      p = output_revenue_xlsx_path(user_id, ch, bk)
      if p.exists():
        p.unlink()
    except Exception:
      pass

    conn = db.connect()
    try:
      conn.execute(
        "UPDATE recon_runs SET undone_at=? "
        "WHERE user_id=? AND channel=? AND bank=? AND undone_at IS NULL",
        (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), int(user_id), ch, run_bk)
      )

      run_ids = conn.execute(
        "SELECT id FROM recon_runs WHERE user_id=? AND channel=? AND bank=?",
        (int(user_id), ch, run_bk)
      ).fetchall()

      for r in run_ids:
        db.delete_revenue_daily_for_run(conn, run_id=int(r["id"]))

      conn.execute(
        "DELETE FROM reconciled_portal WHERE user_id=? AND channel=? AND bank=? AND `type`='revenue'",
        (int(user_id), ch, _revenue_portal_bank(bk))
      )
      conn.execute(
        "DELETE FROM unreconciled_portal WHERE user_id=? AND channel=? AND bank=? AND `type`='revenue'",
        (int(user_id), ch, _revenue_portal_bank(bk))
      )
      conn.commit()
    finally:
      conn.close()

    db.set_meta(db.last_run_key(ch, run_bk), "", user_id=user_id)
    return redirect(url_for("home", msg="Cleared Seylan JustPay REVENUE only (GMV unchanged)."))

  # =========================================================
  # ✅ HNB REVENUE RESET
  # =========================================================
  if metric == "revenue" and ch == "ipg" and bk == "hnb_revenue":
    run_bk = "hnb_revenue"

    try:
      p = output_revenue_xlsx_path(user_id, ch, bk)
      if p.exists():
        p.unlink()
    except Exception:
      pass

    conn = db.connect()
    try:
      # HNB Revenue now stores revenue directly on GMV rows — reset by nulling out revenue
      conn.execute(
        "UPDATE reconciled_portal SET revenue=NULL WHERE user_id=? AND channel=? AND UPPER(bank) LIKE 'HNB %' AND (`type`='gmv' OR `type` IS NULL OR `type`='')",
        (int(user_id), ch)
      )
      # Also clean up any legacy type='revenue' rows from old runs
      conn.execute(
        "DELETE FROM reconciled_portal WHERE user_id=? AND channel=? AND UPPER(bank) LIKE 'HNB %' AND `type`='revenue'",
        (int(user_id), ch)
      )
      conn.execute(
        "DELETE FROM recon_runs WHERE user_id=? AND channel=? AND bank=?",
        (int(user_id), ch, run_bk)
      )
      conn.commit()
    finally:
      conn.close()

    db.set_meta(db.last_run_key(ch, run_bk), "", user_id=user_id)
    return redirect(url_for("home", msg="Cleared HNB Revenue."))

  # =========================================================
  # ✅ SEYLAN JUSTPAY GMV RESET
  # =========================================================
  if metric == "gmv" and ch == "ipg" and bk == "seylan_justpay":
    try:
      p = output_xlsx_path(user_id, ch, bk)
      if p.exists():
        p.unlink()
    except Exception:
      pass

    conn = db.connect()
    try:
      pt, bt = db.ensure_mode_tables(conn, ch, bk)
      conn.execute(f"DELETE FROM {pt} WHERE user_id=?", (int(user_id),))
      conn.execute(f"DELETE FROM {bt} WHERE user_id=?", (int(user_id),))
      conn.execute(
        "DELETE FROM recon_runs WHERE user_id=? AND channel=? AND bank=?",
        (int(user_id), ch, bk)
      )
      conn.execute(
        "DELETE FROM recon_deleted_portal WHERE user_id=? AND channel=? AND bank=?",
        (int(user_id), ch, bk)
      )
      conn.execute(
        "DELETE FROM recon_deleted_bank WHERE user_id=? AND channel=? AND bank=?",
        (int(user_id), ch, bk)
      )
      conn.commit()
    finally:
      conn.close()

    db.set_meta(db.last_run_key(ch, bk), "", user_id=user_id)
    return redirect(url_for("home", msg="Cleared Seylan JustPay GMV state."))

  # =========================================================
  # ✅ HNB POS MONTHLY RESET - clears ALL data from database
  # =========================================================
  if ch == "pos" and bk == "hnb_monthly":
    # Clear all HNB monthly data from database
    db.clear_hnb_monthly_pos_all(user_id)

    # Delete output files
    try:
      if output_hnb_mismatch_path(user_id).exists():
        output_hnb_mismatch_path(user_id).unlink()
      if output_hnb_not_in_bank_path(user_id).exists():
        output_hnb_not_in_bank_path(user_id).unlink()
    except Exception:
      pass

    return redirect(url_for("home", msg="Cleared ALL HNB POS Monthly data (reconciled + unreconciled + runs)."))

  # =========================================================
  # ✅ HNB POS DAILY RESET — clears all reconciled + unreconciled
  # =========================================================
  if ch == "pos" and bk == "hnb":
    db.reset_user_mode(user_id, ch, bk)   # clears open tables + unreconciled_*

    _conn_hnb_d = db.connect()
    try:
      _conn_hnb_d.execute(
        "DELETE FROM reconciled_portal WHERE user_id=? AND channel=? AND bank=?",
        (int(user_id), ch, bk)
      )
      _conn_hnb_d.execute(
        "DELETE FROM reconciled_bank WHERE user_id=? AND channel=? AND bank=?",
        (int(user_id), ch, bk)
      )
      _conn_hnb_d.execute(
        "DELETE FROM hnb_pos_revenue WHERE user_id=?",
        (int(user_id),)
      )
      _conn_hnb_d.commit()
    finally:
      _conn_hnb_d.close()

    out_path = output_xlsx_path(user_id, ch, bk)
    try:
      if out_path.exists():
        out_path.unlink()
    except Exception:
      pass

    return redirect(url_for("home", msg="Cleared HNB POS Daily data."))

  # =========================================================
  # ✅ DFCC POS DAILY RESET — clears all reconciled + unreconciled + revenue
  # =========================================================
  if ch == "pos" and bk == "dfcc":
    db.clear_dfcc_pos_gmv_all(user_id)

    out_path = output_xlsx_path(user_id, ch, bk)
    try:
      if out_path.exists():
        out_path.unlink()
    except Exception:
      pass

    return redirect(url_for("home", msg="Cleared ALL DFCC POS GMV data (reconciled + unreconciled + revenue)."))

  # =========================================================
  # ✅ HNB IPG GMV RESET — gateway names stored as bank column
  # =========================================================
  if metric == "gmv" and ch == "ipg" and bk == "hnb_ipg_gmv":
    try:
      p = output_xlsx_path(user_id, ch, bk)
      if p.exists():
        p.unlink()
    except Exception:
      pass

    conn = db.connect()
    try:
      pt, bt = db.ensure_mode_tables(conn, ch, bk)
      conn.execute(f"DELETE FROM {pt} WHERE user_id=?", (int(user_id),))
      conn.execute(f"DELETE FROM {bt} WHERE user_id=?", (int(user_id),))
      conn.execute(
        "DELETE FROM recon_runs WHERE user_id=? AND channel=? AND bank=?",
        (int(user_id), ch, bk)
      )
      # HNB IPG GMV stores gateway names as bank (e.g. "HNB - USD", "HNB - LKR")
      # Use UPPER() LIKE 'HNB %' (with space) to match all case variants while excluding hnb_usd_usd (underscore)
      conn.execute(
        "DELETE FROM reconciled_portal WHERE user_id=? AND channel=? AND UPPER(bank) LIKE 'HNB %'",
        (int(user_id), ch)
      )
      conn.execute(
        "DELETE FROM reconciled_bank WHERE user_id=? AND channel=? AND UPPER(bank) LIKE 'HNB %'",
        (int(user_id), ch)
      )
      conn.execute(
        "DELETE FROM unreconciled_portal WHERE user_id=? AND channel=? AND UPPER(bank) LIKE 'HNB %'",
        (int(user_id), ch)
      )
      conn.execute(
        "DELETE FROM unreconciled_bank WHERE user_id=? AND channel=? AND UPPER(bank) LIKE 'HNB %'",
        (int(user_id), ch)
      )
      conn.commit()
    finally:
      conn.close()

    db.set_meta(db.last_run_key(ch, bk), "", user_id=user_id)
    return redirect(url_for("home", msg="Cleared HNB IPG GMV data."))

  # =========================================================
  # ✅ SEYLAN TEST GMV RESET — stored under bank='Seylan - Total'
  # =========================================================
  if metric == "gmv" and ch == "ipg" and bk == "seylan_test":
    try:
      p = output_xlsx_path(user_id, ch, bk)
      if p.exists():
        p.unlink()
    except Exception:
      pass

    conn = db.connect()
    try:
      pt, bt = db.ensure_mode_tables(conn, ch, bk)
      conn.execute(f"DELETE FROM {pt} WHERE user_id=?", (int(user_id),))
      conn.execute(f"DELETE FROM {bt} WHERE user_id=?", (int(user_id),))
      conn.execute(
        "DELETE FROM recon_runs WHERE user_id=? AND channel=? AND bank=?",
        (int(user_id), ch, bk)
      )
      for tbl in ("reconciled_portal", "reconciled_bank", "unreconciled_portal", "unreconciled_bank"):
        conn.execute(
          f"DELETE FROM {tbl} WHERE user_id=? AND channel=? AND {_seylan_test_bank_sql()}",
          (int(user_id), ch)
        )
      conn.commit()
    finally:
      conn.close()

    db.set_meta(db.last_run_key(ch, bk), "", user_id=user_id)
    return redirect(url_for("home", msg="Cleared Seylan data."))

  # =========================================================
  # ✅ DEFAULT DB RESET
  # =========================================================
  db.reset_user_mode(user_id, ch, bk)

  out_path = output_xlsx_path(user_id, ch, bk)
  try:
    if out_path.exists():
      out_path.unlink()
  except Exception:
    pass

  conn = db.connect()
  try:
    pt, bt = db.ensure_mode_tables(conn, ch, bk)
    export_unreconciled(
      conn,
      str(out_path),
      user_id=user_id,
      open_portal_table=pt,
      open_bank_table=bt
    )
  finally:
    conn.close()

  return redirect(url_for("home", msg=f"Cleared {ch.upper()} • {bk.upper()} database."))

@app.post("/reconcile")
@login_required
@log_reconciliation_errors
def reconcile():
  cleanup_old_uploads(days=5)
  cleanup_old_gmv_archives(days=5)
  portal_file_rows = {}  # filename -> raw rows
  bank_file_rows = {}    # filename -> raw rows

  # -----------------------------
  # ✅ helpers for status message
  # -----------------------------
  def _safe_sum(df: pd.DataFrame, col: str) -> float:
    try:
      if df is None or df.empty or col not in df.columns:
        return 0.0
      return float(pd.to_numeric(df[col], errors="coerce").fillna(0).sum())
    except Exception:
      return 0.0

  def _safe_abs_sum(df: pd.DataFrame, col: str) -> float:
    try:
      if df is None or df.empty or col not in df.columns:
        return 0.0
      return float(pd.to_numeric(df[col], errors="coerce").fillna(0).abs().sum())
    except Exception:
      return 0.0

  def _rows_total(d: dict) -> int:
    try:
      return int(sum(int(v or 0) for v in (d or {}).values()))
    except Exception:
      return 0



  channel = (request.form.get("channel") or "").strip().lower()
  bank = (request.form.get("bank") or "").strip().lower()
  metric = (request.form.get("metric") or "gmv").strip().lower()

  # Reject removed/unknown modes submitted through stale pages or crafted forms.
  if channel or bank:
    try:
      channel, bank = db.validate_mode(channel, bank)
    except ValueError:
      return redirect(url_for("home", msg="That reconciliation mode is no longer available."))

  session["recon_metric"] = "revenue" if metric == "revenue" else "gmv"
  if channel:
    session["recon_channel"] = channel
  if bank:
    session["recon_bank"] = bank
    # Save bank per channel so it persists when user switches channels and returns
    if channel:
      session[f"recon_bank_{channel}"] = bank

  # ✅ HNB Monthly: Capture month/year from form for transaction_date
  hnb_monthly_month = (request.form.get("hnb_monthly_month") or "").strip()
  hnb_monthly_year = (request.form.get("hnb_monthly_year") or "").strip()
  hnb_monthly_txn_date = None
  if hnb_monthly_month and hnb_monthly_year:
    # Format as first day of month: YYYY-MM-01
    hnb_monthly_txn_date = f"{hnb_monthly_year}-{hnb_monthly_month}-01"

  ch, bk = _get_current_mode(default_channel=channel or "pos", default_bank=bank or "dfcc")
  metric = _get_current_metric(default_metric=metric)
  user_id = int(session["user_id"])

  portal_files = request.files.getlist("portal_files")

  # ✅ HNB POS special upload: Domestic + Foreign + DCC (optional)
  hnb_domestic_upload = None
  hnb_foreign_upload = None
  hnb_dcc_upload = None
  if ch == "pos" and bk == "hnb_monthly":
    bank_files = []
    d = request.files.get("hnb_domestic_file")
    f = request.files.get("hnb_foreign_file")
    dc = request.files.get("hnb_dcc_file")
    hnb_domestic_upload = d
    hnb_foreign_upload = f
    hnb_dcc_upload = dc
    if d and getattr(d, "filename", ""):
      bank_files.append(d)
    if f and getattr(f, "filename", ""):
      bank_files.append(f)
    if dc and getattr(dc, "filename", ""):
      bank_files.append(dc)
  else:
    bank_files = request.files.getlist("bank_files")

  portal_prompt = (request.form.get("portal_prompt") or "").strip()
  bank_prompt = (request.form.get("bank_prompt") or "").strip()

  has_portal = any(f and getattr(f, "filename", "") for f in portal_files)
  has_bank = any(f and getattr(f, "filename", "") for f in bank_files)

  if (not has_portal) and (not has_bank):
    return redirect(url_for("home", msg="Please upload at least one Portal file or one Bank file."))

  mapping_cache = {}

  saved_portal_files = []
  saved_bank_files = []

  # -----------------------------
  # ✅ PORTAL ingestion
  # -----------------------------
  portal_frames = []
  portal_revenue_frames = []

  bank_comm_rev_frames = []
  portal_sum = None
  portal_raw_frames_hnb = []

  seylan_jp_portal_frames = []
  seylan_jp_bank_frames = []

  hnb_usd_usd_portal_frames = []
  hnb_usd_usd_bank_frames = []

  # HNB IPG GMV frames (unified - gateway type stored in raw_json)
  hnb_ipg_gmv_portal_frames = []
  hnb_ipg_gmv_bank_frames = []

  # Seylan Test frames (1 portal vs many bank files; Seylan/Google gateways)
  seylan_test_portal_frames = []
  seylan_test_bank_frames = []

  for f in portal_files:
    if not f or not f.filename:
      continue

    fname = secure_filename(f.filename)
    save_path = UPLOAD_DIR / f"{datetime.now().strftime('%Y%m%d_%H%M%S_%f')}_PORTAL_{fname}"
    f.save(save_path)
    saved_portal_files.append(save_path.name)

    try:
      df = read_excel_any(save_path)
      portal_file_rows[save_path.name] = int(len(df))

    except Exception as e:
      return _reconciliation_error_response(e, label=f"Failed to read PORTAL file {save_path.name}")

    # HNB USD-USD revenue — 2-file flow (commission report + bank statement)
    # Pass raw data - prep happens in calc_hnb_usd_usd_reconciliation
    if metric == "revenue" and ch == "ipg" and bk == "hnb_usd_usd":
      hnb_usd_usd_portal_frames.append(df)
      continue

    if ch == "pos" and bk == "hnb_monthly":
      portal_raw_frames_hnb.append(df)
      continue

    # ✅ HNB POS Daily — transaction-level portal prep
    if ch == "pos" and bk == "hnb":
      portal_frames.append(prep_portal_hnb_pos_daily(df, source_file=save_path.name))
      continue

    # ✅ HNB IPG GMV (Combined mode - filter HNB gateway, custom matching)
    if ch == "ipg" and bk == "hnb_ipg_gmv":
      from recon_engine import _find_col_any, _find_header_row_hnb_cs_slt
      import re
      df_prep = df.copy()
      portal_keywords = ["Transaction Date", "Card Number", "Card Type", "Amount", "Processing Amount", "Scheme", "Gateway"]
      df_prep = _find_header_row_hnb_cs_slt(df_prep, portal_keywords)

      # Find Gateway column and filter only rows containing "HNB"
      gateway_col = _find_col_any(df_prep, ["Gateway", "GATEWAY", "Payment Gateway", "Channel"])
      print(f"[HNB IPG GMV portal] {save_path.name}: cols={list(df_prep.columns)[:10]}, gateway_col={gateway_col}")
      if gateway_col:
        gw = df_prep[gateway_col].astype(str).str.strip()
        unique_gws = gw.dropna().unique().tolist()
        print(f"[HNB IPG GMV portal] {save_path.name}: unique gateway values={unique_gws[:10]}")
        # Filter only HNB gateway rows
        mask_hnb = gw.str.contains(r'hnb', case=False, na=False)
        df_prep = df_prep.loc[mask_hnb].copy()
        if df_prep.empty:
          print(f"[HNB IPG GMV portal] {save_path.name}: SKIPPED - no HNB rows in gateway column '{gateway_col}'. Values: {unique_gws[:5]}")
          continue  # No HNB rows
        gw = df_prep[gateway_col].astype(str).str.strip()
        df_prep["gateway_raw"] = gw  # Store full gateway for card logic
      else:
        print(f"[HNB IPG GMV portal] {save_path.name}: SKIPPED - no Gateway column found. Columns: {list(df_prep.columns)}")
        continue  # No gateway column

      # Find required columns
      date_col = _find_col_any(df_prep, ["Transaction Date", "TRANSACTION DATE", "TXN DATE", "DATE"])
      card_col = _find_col_any(df_prep, ["Card Number", "CARD NUMBER", "CARD_NUM", "CARD NO"])
      amt_col = _find_col_any(df_prep, ["Processing Amount", "PROCESSING AMOUNT", "Amount", "AMOUNT", "AMT"])

      if not all([date_col, card_col, amt_col]):
        print(f"[HNB IPG GMV portal] {save_path.name}: SKIPPED - missing required columns. date={date_col}, card={card_col}, amt={amt_col}")
        continue

      # Normalize date
      df_prep["txn_date_norm"] = pd.to_datetime(df_prep[date_col], errors="coerce").dt.strftime("%Y-%m-%d")

      # Clean card number (keep only digits) and store for second pass matching
      def clean_card(row):
        # Remove all non-digit characters (including X, x, *)
        return re.sub(r"[^0-9]", "", str(row.get(card_col, "")))

      df_prep["card_clean"] = df_prep.apply(clean_card, axis=1)

      # Normalize card number: first 6 + last 2 digits for first pass
      def normalize_card_hnb_ipg(row):
        card = row.get("card_clean", "")
        # First 6 + last 2 for all cards
        return card[:6] + card[-2:] if len(card) >= 8 else card

      df_prep["card_norm"] = df_prep.apply(normalize_card_hnb_ipg, axis=1)

      # Normalize amount
      df_prep["amount_norm"] = pd.to_numeric(
        df_prep[amt_col].astype(str).str.replace(",", "").str.strip(),
        errors="coerce"
      ).fillna(0).round(2)

      # Build match_key: date|card_norm|amount
      df_prep["match_key"] = (
        df_prep["txn_date_norm"].fillna("") + "|" +
        df_prep["card_norm"].fillna("") + "|" +
        df_prep["amount_norm"].astype(str)
      )

      # Build output DataFrame - keep ALL original columns plus normalized ones
      df_prep["source_file"] = save_path.name
      # Store ALL original columns in raw_json
      original_cols = [c for c in df_prep.columns if c not in ["match_key", "txn_date_norm", "card_norm", "amount_norm", "gateway_raw", "source_file", "raw_json"]]
      df_prep["raw_json"] = df_prep.apply(lambda r: json.dumps({c: str(r[c]) for c in original_cols}, ensure_ascii=False), axis=1)

      # Keep all columns for full data export
      hnb_ipg_gmv_portal_frames.append(df_prep.copy())
      continue

    # ✅ Seylan Test (GMV) — portal: filter Gateway to Seylan/Google, custom matching
    if ch == "ipg" and bk == "seylan_test":
      from recon_engine import _find_col_any, _find_header_row_hnb_cs_slt
      df_prep = df.copy()
      portal_keywords = ["Transaction Date", "Card Number", "Gateway", "Processing Amount", "Transaction Amount", "Amount"]
      df_prep = _find_header_row_hnb_cs_slt(df_prep, portal_keywords)

      # Filter Gateway column: keep only rows containing "Seylan" OR "Google"
      gateway_col = _find_col_any(df_prep, ["Gateway", "GATEWAY", "Payment Gateway", "Channel"])
      print(f"[Seylan Test portal] {save_path.name}: cols={list(df_prep.columns)[:12]}, gateway_col={gateway_col}")
      if not gateway_col:
        print(f"[Seylan Test portal] {save_path.name}: SKIPPED - no Gateway column found. Columns: {list(df_prep.columns)}")
        continue
      gw = df_prep[gateway_col].astype(str).str.strip()
      mask_gw = gw.str.contains(r"seylan|google", case=False, na=False, regex=True)
      df_prep = df_prep.loc[mask_gw].copy()
      if df_prep.empty:
        print(f"[Seylan Test portal] {save_path.name}: SKIPPED - no Seylan/Google rows in gateway column '{gateway_col}'.")
        continue
      df_prep["gateway_raw"] = df_prep[gateway_col].astype(str).str.strip()

      # Required columns
      date_col = _find_col_any(df_prep, ["Transaction Date", "TRANSACTION DATE", "Txn Date", "DATE"])
      card_col = _find_col_any(df_prep, ["Card Number", "CARD NUMBER", "CardNumber", "CARD NO"])
      amt_col = _find_col_any(df_prep, ["Transaction in Processing Amount", "Processing Amount", "Transaction Amount", "AMOUNT", "Amount"])
      if not all([date_col, card_col, amt_col]):
        print(f"[Seylan Test portal] {save_path.name}: SKIPPED - missing columns. date={date_col}, card={card_col}, amt={amt_col}")
        continue

      # Date: ignore time portion -> YYYY-MM-DD
      df_prep["txn_date_norm"] = pd.to_datetime(df_prep[date_col], errors="coerce").dt.strftime("%Y-%m-%d")
      # Card: digits only, then first 4 + last 2
      df_prep["card_clean"] = df_prep[card_col].astype(str).str.replace(r"[^0-9]", "", regex=True)
      _cl = df_prep["card_clean"]
      # first 4 + last 1 digit when long enough, else keep full cleaned card
      df_prep["card_norm"] = _cl.where(_cl.str.len() < 5, _cl.str[:4] + _cl.str[-1:])
      # Amount
      df_prep["amount_norm"] = pd.to_numeric(
        df_prep[amt_col].astype(str).str.replace(",", "", regex=False).str.strip(),
        errors="coerce"
      ).round(2)

      # Drop rows missing any reconciliation field (blank/garbage rows)
      df_prep = df_prep[
        df_prep["txn_date_norm"].notna()
        & (df_prep["card_clean"].str.len() > 0)
        & df_prep["amount_norm"].notna()
      ].copy()
      if df_prep.empty:
        print(f"[Seylan Test portal] {save_path.name}: SKIPPED - no valid rows after cleaning.")
        continue

      df_prep["amount_norm"] = df_prep["amount_norm"].fillna(0).round(2)
      df_prep["match_key"] = (
        df_prep["txn_date_norm"].fillna("") + "|" +
        df_prep["card_norm"].fillna("") + "|" +
        df_prep["amount_norm"].astype(str)
      )
      df_prep["source_file"] = save_path.name
      # Raw rows for Excel export (all original columns)
      original_cols = [c for c in df_prep.columns if c not in
                       ["match_key", "txn_date_norm", "card_norm", "card_clean", "amount_norm", "gateway_raw", "source_file", "raw_json"]]
      df_prep["raw_json"] = [
        json.dumps({c: str(rec.get(c, "")) for c in original_cols}, ensure_ascii=False)
        for rec in df_prep[original_cols].to_dict("records")
      ]
      seylan_test_portal_frames.append(df_prep.copy())
      continue

    # ✅ Seylan Justpay
    if ch == "ipg" and bk == "seylan_justpay":
      p = prep_portal_seylan_justpay(df, source_file=save_path.name)
      seylan_jp_portal_frames.append(p)
      continue

    # ✅ Sampath (GMV IPG)
    if ch == "ipg" and bk == "sampath":
      p = prep_portal_sampath(df, source_file=save_path.name)
      portal_frames.append(_as_hnb_cs_portal_df(p))
      continue

    # ✅ Seylan IPG family
    # ✅ NTB IPG
    if ch == "ipg" and bk == "ntb":
      p = prep_portal_ntb_ipg(df, source_file=save_path.name)
      portal_frames.append(_as_hnb_cs_portal_df(p))
      continue

    # ✅ Commercial IPG
    if ch == "ipg" and bk == "commercial":
      p = prep_portal_commercial_ipg(df, source_file=save_path.name)
      portal_frames.append(_as_hnb_cs_portal_df(p))
      continue

    sig = ("portal", tuple(df.columns.tolist()), portal_prompt)
    if sig not in mapping_cache:
      sample = df.head(5).to_dict(orient="records")
      mapping_cache[sig] = infer_column_mapping(
        side="portal",
        columns=df.columns.tolist(),
        sample_rows=sample,
        user_prompt=portal_prompt,
      )
    portal_frames.append(prep_portal(df, source_file=save_path.name, mapping=mapping_cache[sig]))

  # ✅ HNB POS Monthly: build portal summary
  if ch == "pos" and bk == "hnb_monthly":
    if portal_raw_frames_hnb:
      portal_all = pd.concat(portal_raw_frames_hnb, ignore_index=True)
      portal_sum = prep_portal_hnb_pos_summary(
        portal_all,
        source_file=" + ".join(saved_portal_files),
        threshold=40,
      )
      # ✅ Override TRANSACTION_DATE with user-selected month/year
      if hnb_monthly_txn_date and not portal_sum.empty:
        portal_sum["TRANSACTION_DATE"] = hnb_monthly_txn_date
    else:
      portal_sum = pd.DataFrame(columns=["MID", "MERCHANT_NAME", "NAME_NORM", "PORTAL_AMOUNT", "SOURCE_FILE", "TRANSACTION_DATE"])

  # -----------------------------
  # ✅ BANK ingestion
  # -----------------------------
  bank_frames = []
  bank_revenue_frames = []
  bank_sum = None

  if ch == "pos" and bk == "hnb_monthly":
    # For HNB Monthly summary: domestic+foreign are required if any bank file is uploaded; DCC is optional.
    if has_bank:
      if not (hnb_domestic_upload and getattr(hnb_domestic_upload, "filename", "")):
        return redirect(url_for("home", msg="HNB POS: Please upload the Domestic bank excel."))
      if not (hnb_foreign_upload and getattr(hnb_foreign_upload, "filename", "")):
        return redirect(url_for("home", msg="HNB POS: Please upload the Foreign bank excel."))

      dname = secure_filename(hnb_domestic_upload.filename)
      dpath = UPLOAD_DIR / f"{datetime.now().strftime('%Y%m%d_%H%M%S_%f')}_BANK_DOMESTIC_{dname}"
      hnb_domestic_upload.save(dpath)
      saved_bank_files.append(dpath.name)

      fname = secure_filename(hnb_foreign_upload.filename)
      fpath = UPLOAD_DIR / f"{datetime.now().strftime('%Y%m%d_%H%M%S_%f')}_BANK_FOREIGN_{fname}"
      hnb_foreign_upload.save(fpath)
      saved_bank_files.append(fpath.name)

      ddf = read_excel_any(dpath)
      fdf = read_excel_any(fpath)

      bank_file_rows[dpath.name] = int(len(ddf))
      bank_file_rows[fpath.name] = int(len(fdf))

      # ✅ DCC file (optional): read raw df so it can be included in the same fuzzy clustering
      dcc_raw = None
      if hnb_dcc_upload and getattr(hnb_dcc_upload, "filename", ""):
        dcc_name = secure_filename(hnb_dcc_upload.filename)
        dcc_path = UPLOAD_DIR / f"{datetime.now().strftime('%Y%m%d_%H%M%S_%f')}_BANK_DCC_{dcc_name}"
        hnb_dcc_upload.save(dcc_path)
        saved_bank_files.append(dcc_path.name)
        dcc_raw = read_excel_any(dcc_path)
        bank_file_rows[dcc_path.name] = int(len(dcc_raw))

      bank_sum = prep_bank_hnb_pos_summary(
        ddf,
        fdf,
        source_file=f"{dpath.name} + {fpath.name}",
        dcc_df=dcc_raw,
        threshold=40,
      )

    else:
      bank_sum = pd.DataFrame(columns=["MID", "MERCHANT_NAME", "NAME_NORM", "BANK_AMOUNT", "SOURCE_FILE"])

  else:
    for f in bank_files:
      if not f or not f.filename:
        continue

      fname = secure_filename(f.filename)
      save_path = UPLOAD_DIR / f"{datetime.now().strftime('%Y%m%d_%H%M%S_%f')}_BANK_{fname}"
      f.save(save_path)
      saved_bank_files.append(save_path.name)

      try:
         df = read_excel_any(save_path)
         bank_file_rows[save_path.name] = int(len(df))
      except Exception as e:
        return _reconciliation_error_response(e, label=f"Failed to read BANK file {save_path.name}")

      # ✅ HNB POS Daily — transaction-level bank prep
      if ch == "pos" and bk == "hnb":
        bank_frames.append(prep_bank_hnb_pos_daily(df, source_file=save_path.name))
        continue

      # ✅ Revenue flow (HNB IPG USD-USD) — 2-file flow (commission report + bank statement)
      # Pass raw data - prep happens in calc_hnb_usd_usd_reconciliation
      if metric == "revenue" and ch == "ipg" and bk == "hnb_usd_usd":
        hnb_usd_usd_bank_frames.append(df)
        continue

            # ✅ Revenue dashboard flow (Commercial IPG)
      if metric == "revenue" and ch == "ipg" and bk == "commercial":
        bank_comm_rev_frames.append(
          prep_bank_commercial_ipg_commission_report(df, source_file=save_path.name)
        )
        continue

      if metric == "revenue" and ch == "ipg" and bk == "seylan_justpay":
          bank_comm_rev_frames.append(
            prep_bank_seylan_justpay_commission_report(df, source_file=save_path.name)
          )
          continue

      # ✅ SEYLAN MPGS REVENUE - commission upload (all 5 banks at once)
      if metric == "revenue" and ch == "ipg" and bk == "seylan_mpgs_revenue":
        bank_comm_rev_frames.append(
          prep_bank_seylan_mpgs_revenue_commission_report(df, source_file=save_path.name)
        )
        continue

      # ✅ HNB REVENUE - Calculate revenue from bank report
      if metric == "revenue" and ch == "ipg" and bk == "hnb_revenue":
        from recon_engine import _find_col_any, _find_header_row_hnb_cs_slt
        import re
        df_prep = df.copy()

        # Find header row
        bank_keywords = ["TRNX_DATE", "TXN_DATE", "DATE", "GATEWAY", "PAYMENT_AMOUNT", "MDR_RATE", "COST_RATE", "AMOUNT"]
        df_prep = _find_header_row_hnb_cs_slt(df_prep, bank_keywords)

        # Find required columns
        date_col = _find_col_any(df_prep, ["TRNX_DATE", "TXN_DATE", "DATE", "Transaction Date", "TRXN_DATE"])
        gateway_col = _find_col_any(df_prep, ["GATEWAY", "Gateway", "PROD_TYPE", "PRODUCT_TYPE", "CHANNEL"])
        payment_amt_col = _find_col_any(df_prep, ["PAYMENT_AMOUNT", "PAYMENT AMT", "PAYMENT_AMT", "Transaction Payment Amount"])
        mdr_rate_col = _find_col_any(df_prep, ["MDR_RATE", "MDR RATE", "MDR Rate", "MDR", "MDR_RATE_PCT"])
        cost_rate_col = _find_col_any(df_prep, ["COST_RATE", "COST RATE", "Cost Rate", "COST", "COST_RATE_PCT"])
        amt_col = _find_col_any(df_prep, ["AMT_TRXN", "AMOUNT", "TXN_AMOUNT", "Amount", "AMT", "Transaction Amount"])

        if not date_col:
          continue

        # Filter by gateway - only HNB rows
        if gateway_col:
          df_prep = df_prep[df_prep[gateway_col].astype(str).str.upper().str.contains("HNB", na=False)].copy()

        if df_prep.empty:
          continue

        # Normalize date
        df_prep["TXN_DATE"] = pd.to_datetime(df_prep[date_col], errors="coerce").dt.strftime("%Y-%m-%d")

        # Parse amounts
        if payment_amt_col:
          df_prep["PAYMENT_AMOUNT"] = pd.to_numeric(
            df_prep[payment_amt_col].astype(str).str.replace(",", "").str.strip(),
            errors="coerce"
          ).fillna(0)
        else:
          df_prep["PAYMENT_AMOUNT"] = 0.0

        if amt_col:
          df_prep["AMOUNT"] = pd.to_numeric(
            df_prep[amt_col].astype(str).str.replace(",", "").str.strip(),
            errors="coerce"
          ).fillna(0)
        else:
          df_prep["AMOUNT"] = df_prep["PAYMENT_AMOUNT"]

        # Parse rates
        if mdr_rate_col:
          df_prep["MDR_RATE"] = pd.to_numeric(
            df_prep[mdr_rate_col].astype(str).str.replace(",", "").str.strip(),
            errors="coerce"
          ).fillna(0)
        else:
          df_prep["MDR_RATE"] = 0.0

        if cost_rate_col:
          df_prep["COST_RATE"] = pd.to_numeric(
            df_prep[cost_rate_col].astype(str).str.replace(",", "").str.strip(),
            errors="coerce"
          ).fillna(0)
        else:
          df_prep["COST_RATE"] = 0.0

        # Calculate revenue: Payment Amount * MDR Rate / 100 - Amount * Cost Rate / 100
        df_prep["REVENUE"] = (
          df_prep["PAYMENT_AMOUNT"] * df_prep["MDR_RATE"] / 100 -
          df_prep["AMOUNT"] * df_prep["COST_RATE"] / 100
        ).round(2)

        if gateway_col:
          df_prep["GATEWAY"] = df_prep[gateway_col].astype(str).str.strip()
        else:
          df_prep["GATEWAY"] = "HNB"

        df_prep["SOURCE_FILE"] = save_path.name

        # Keep only needed columns
        out_cols = ["TXN_DATE", "GATEWAY", "PAYMENT_AMOUNT", "AMOUNT", "MDR_RATE", "COST_RATE", "REVENUE", "SOURCE_FILE"]
        df_out = df_prep[[c for c in out_cols if c in df_prep.columns]].copy()

        bank_comm_rev_frames.append(df_out)
        continue

      # ✅ HNB IPG GMV (Combined mode - custom matching)
      if ch == "ipg" and bk == "hnb_ipg_gmv":
        from recon_engine import _find_col_any, _find_header_row_hnb_cs_slt
        import re
        df_prep = df.copy()
        bank_keywords = ["TRNX_DATE", "CARD_NUM", "PROD_TYPE", "AMT_TRXN", "AMOUNT", "DATE", "CARD NUMBER", "MDR_RATE", "MDR RATE", "COST_RATE", "COST RATE"]
        df_prep = _find_header_row_hnb_cs_slt(df_prep, bank_keywords)
        print(f"[HNB IPG GMV bank] {save_path.name}: cols={list(df_prep.columns)[:10]}, rows={len(df_prep)}")

        # Find required columns
        date_col = _find_col_any(df_prep, ["TRNX_DATE", "TXN_DATE", "DATE", "Transaction Date", "TRXN_DATE"])
        card_col = _find_col_any(df_prep, ["CARD_NUM", "CARD_NUMBER", "Card Number", "CARD NO"])
        amt_col = _find_col_any(df_prep, ["AMT_TRXN", "AMOUNT", "TXN_AMOUNT", "Amount", "AMT"])
        prod_col = _find_col_any(df_prep, ["PROD_TYPE", "PRODUCT", "PRODUCT_TYPE", "Gateway", "TRXN_TYPE", "TXN_TYPE", "TYPE", "CATEGORY", "CURRENCY"])

        # ✅ Revenue calculation columns
        payment_amt_col = _find_col_any(df_prep, ["PAYMENT_AMOUNT", "PAYMENT AMT", "PAYMENT_AMT", "Transaction Payment Amount", "PAYMENT AMOUNT"])
        mdr_rate_col = _find_col_any(df_prep, ["MDR_RATE", "MDR RATE", "MDR Rate", "MDR", "MDR_RATE_PCT"])
        cost_rate_col = _find_col_any(df_prep, ["COST_RATE", "COST RATE", "Cost Rate", "COST", "COST_RATE_PCT"])

        if not all([date_col, card_col, amt_col]):
          print(f"[HNB IPG GMV bank] {save_path.name}: SKIPPED - missing required columns. date={date_col}, card={card_col}, amt={amt_col}")
          continue

        # Normalize date
        df_prep["txn_date_norm"] = pd.to_datetime(df_prep[date_col], errors="coerce").dt.strftime("%Y-%m-%d")

        # Determine product/gateway type for card normalization
        if prod_col:
          df_prep["prod_type_raw"] = df_prep[prod_col].astype(str).str.strip()
        else:
          df_prep["prod_type_raw"] = ""

        # Clean card number (keep only digits) and store for second pass matching
        def clean_card_bank(row):
          # Remove all non-digit characters (including X, x, *)
          return re.sub(r"[^0-9]", "", str(row.get(card_col, "")))

        df_prep["card_clean"] = df_prep.apply(clean_card_bank, axis=1)

        # Normalize card number: first 6 + last 2 digits for first pass
        def normalize_card_hnb_ipg_bank(row):
          card = row.get("card_clean", "")
          # First 6 + last 2 for all cards
          return card[:6] + card[-2:] if len(card) >= 8 else card

        df_prep["card_norm"] = df_prep.apply(normalize_card_hnb_ipg_bank, axis=1)

        # Normalize amount
        df_prep["amount_norm"] = pd.to_numeric(
          df_prep[amt_col].astype(str).str.replace(",", "").str.strip(),
          errors="coerce"
        ).fillna(0).round(2)

        # ✅ Calculate revenue: Payment Amount * MDR Rate / 100 - Amount * Cost Rate / 100
        df_prep["revenue"] = 0.0
        if payment_amt_col and mdr_rate_col and cost_rate_col:
          # Parse payment amount
          df_prep["_payment_amt"] = pd.to_numeric(
            df_prep[payment_amt_col].astype(str).str.replace(",", "").str.strip(),
            errors="coerce"
          ).fillna(0)
          # Parse MDR rate
          df_prep["_mdr_rate"] = pd.to_numeric(
            df_prep[mdr_rate_col].astype(str).str.replace(",", "").str.strip(),
            errors="coerce"
          ).fillna(0)
          # Parse Cost rate
          df_prep["_cost_rate"] = pd.to_numeric(
            df_prep[cost_rate_col].astype(str).str.replace(",", "").str.strip(),
            errors="coerce"
          ).fillna(0)
          # Calculate revenue: Payment Amount * MDR Rate / 100 - Amount * Cost Rate / 100
          df_prep["revenue"] = (
            df_prep["_payment_amt"] * df_prep["_mdr_rate"] / 100 -
            df_prep["amount_norm"] * df_prep["_cost_rate"] / 100
          ).round(2)
          # Clean up temp columns
          df_prep.drop(columns=["_payment_amt", "_mdr_rate", "_cost_rate"], inplace=True, errors="ignore")
        elif mdr_rate_col and cost_rate_col:
          # Fallback: use amount_norm as payment amount if payment_amt_col not found
          df_prep["_mdr_rate"] = pd.to_numeric(
            df_prep[mdr_rate_col].astype(str).str.replace(",", "").str.strip(),
            errors="coerce"
          ).fillna(0)
          df_prep["_cost_rate"] = pd.to_numeric(
            df_prep[cost_rate_col].astype(str).str.replace(",", "").str.strip(),
            errors="coerce"
          ).fillna(0)
          df_prep["revenue"] = (
            df_prep["amount_norm"] * df_prep["_mdr_rate"] / 100 -
            df_prep["amount_norm"] * df_prep["_cost_rate"] / 100
          ).round(2)
          df_prep.drop(columns=["_mdr_rate", "_cost_rate"], inplace=True, errors="ignore")

        # Build match_key: date|card_norm|amount
        df_prep["match_key"] = (
          df_prep["txn_date_norm"].fillna("") + "|" +
          df_prep["card_norm"].fillna("") + "|" +
          df_prep["amount_norm"].astype(str)
        )

        # Build output DataFrame - keep ALL original columns plus normalized ones
        df_prep["source_file"] = save_path.name
        # Store ALL original columns in raw_json
        original_cols = [c for c in df_prep.columns if c not in ["match_key", "txn_date_norm", "card_norm", "card_clean", "amount_norm", "prod_type_raw", "source_file", "raw_json", "revenue"]]
        df_prep["raw_json"] = df_prep.apply(lambda r: json.dumps({c: str(r[c]) for c in original_cols}, ensure_ascii=False), axis=1)

        # Keep all columns for full data export
        hnb_ipg_gmv_bank_frames.append(df_prep.copy())
        continue

      # ✅ Seylan Test (GMV) — bank: TranDate (DD/MM/YY) / CardNumber / TransactionAmt
      if ch == "ipg" and bk == "seylan_test":
        from recon_engine import _find_col_any, _find_header_row_hnb_cs_slt
        df_prep = df.copy()
        bank_keywords = ["TranDate", "Tran Date", "CardNumber", "Card Number", "TransactionAmt", "Transaction Amt", "Amount", "Date"]
        df_prep = _find_header_row_hnb_cs_slt(df_prep, bank_keywords)
        print(f"[Seylan Test bank] {save_path.name}: cols={list(df_prep.columns)[:12]}, rows={len(df_prep)}")

        date_col = _find_col_any(df_prep, ["TranDate", "Tran Date", "Transaction Date", "TRNX_DATE", "DATE"])
        card_col = _find_col_any(df_prep, ["CardNumber", "Card Number", "CARD_NUM", "CARD NO"])
        amt_col = _find_col_any(df_prep, ["TransactionAmt", "Transaction Amt", "Transaction Amount", "TXN_AMOUNT", "AMOUNT", "Amount"])
        if not all([date_col, card_col, amt_col]):
          print(f"[Seylan Test bank] {save_path.name}: SKIPPED - missing columns. date={date_col}, card={card_col}, amt={amt_col}")
          continue

        # Date: bank uses DD/MM/YY (e.g. 01/06/26 -> 2026-06-01)
        _raw_date = df_prep[date_col].astype(str).str.strip()
        _dt = pd.to_datetime(_raw_date, format="%d/%m/%y", errors="coerce")
        # Fallback for any rows not in DD/MM/YY (day-first general parse)
        _missing = _dt.isna()
        if _missing.any():
          _dt = _dt.fillna(pd.to_datetime(_raw_date.where(_missing), dayfirst=True, errors="coerce"))
        df_prep["txn_date_norm"] = _dt.dt.strftime("%Y-%m-%d")

        # Card: digits only, then first 4 + last 2
        df_prep["card_clean"] = df_prep[card_col].astype(str).str.replace(r"[^0-9]", "", regex=True)
        _cl = df_prep["card_clean"]
        # first 4 + last 1 digit when long enough, else keep full cleaned card
        df_prep["card_norm"] = _cl.where(_cl.str.len() < 5, _cl.str[:4] + _cl.str[-1:])
        # Amount
        df_prep["amount_norm"] = pd.to_numeric(
          df_prep[amt_col].astype(str).str.replace(",", "", regex=False).str.strip(),
          errors="coerce"
        ).round(2)

        # Drop rows missing any reconciliation field
        df_prep = df_prep[
          df_prep["txn_date_norm"].notna()
          & (df_prep["card_clean"].str.len() > 0)
          & df_prep["amount_norm"].notna()
        ].copy()
        if df_prep.empty:
          print(f"[Seylan Test bank] {save_path.name}: SKIPPED - no valid rows after cleaning.")
          continue

        df_prep["amount_norm"] = df_prep["amount_norm"].fillna(0).round(2)
        df_prep["match_key"] = (
          df_prep["txn_date_norm"].fillna("") + "|" +
          df_prep["card_norm"].fillna("") + "|" +
          df_prep["amount_norm"].astype(str)
        )
        df_prep["source_file"] = save_path.name
        original_cols = [c for c in df_prep.columns if c not in
                         ["match_key", "txn_date_norm", "card_norm", "card_clean", "amount_norm", "source_file", "raw_json"]]
        df_prep["raw_json"] = [
          json.dumps({c: str(rec.get(c, "")) for c in original_cols}, ensure_ascii=False)
          for rec in df_prep[original_cols].to_dict("records")
        ]
        seylan_test_bank_frames.append(df_prep.copy())
        continue

      # ✅ Seylan Justpay
      if ch == "ipg" and bk == "seylan_justpay":
        b = prep_bank_seylan_justpay(df, source_file=save_path.name)
        seylan_jp_bank_frames.append(b)
        continue

      # ✅ Sampath (GMV IPG)
      if ch == "ipg" and bk == "sampath":
        b = prep_bank_sampath(df, source_file=save_path.name)
        bank_frames.append(_as_hnb_cs_bank_df(b))
        continue

      # ✅ NTB IPG
      if ch == "ipg" and bk == "ntb":
        b = prep_bank_ntb_ipg(df, source_file=save_path.name)
        bank_frames.append(_as_hnb_cs_bank_df(b))
        continue

      # ✅ Commercial IPG
      if ch == "ipg" and bk == "commercial":
        b = prep_bank_commercial_ipg(df, source_file=save_path.name)
        bank_frames.append(_as_hnb_cs_bank_df(b))
        continue

      sig = ("bank", tuple(df.columns.tolist()), bank_prompt)

      if sig not in mapping_cache:
        sample = df.head(5).to_dict(orient="records")
        mapping_cache[sig] = infer_column_mapping(
          side="bank",
          columns=df.columns.tolist(),
          sample_rows=sample,
          user_prompt=bank_prompt,
        )

      bank_frames.append(prep_bank(df, source_file=save_path.name, mapping=mapping_cache[sig]))

  # -----------------------------
  # ✅ HNB POS MONTHLY: reconcile + export 2 files + RETURN (no DB flow)
  # -----------------------------
  if ch == "pos" and bk == "hnb_monthly":
    # Log run (optional, but keeps your history consistent)
    conn = db.connect()
    try:
      started_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
      cur = conn.execute(
        "INSERT INTO recon_runs(user_id, channel, bank, started_at, portal_files_json, bank_files_json) VALUES(?,?,?,?,?,?)",
        (int(user_id), ch, bk, started_at, json.dumps(saved_portal_files), json.dumps(saved_bank_files))
      )
      run_id = int(cur.lastrowid)

      # ✅ CARRY FORWARD: Fetch previously unreconciled portal items
      carried_forward_df = db.fetch_hnb_pos_carried_forward(user_id)
      # Map (MID, AMOUNT) -> _carried_id for deletion after EXACT match
      carried_forward_by_mid_amt = {}

      # Merge carried forward with new portal data
      combined_portal = portal_sum if portal_sum is not None else pd.DataFrame()
      if not carried_forward_df.empty:
        # Track carried forward IDs by (MID, AMOUNT) for precise matching
        for _, cf_row in carried_forward_df.iterrows():
          mid = str(cf_row["MID"])
          amt = round(float(cf_row["PORTAL_AMOUNT"] or 0), 2)
          key = (mid, amt)
          if key not in carried_forward_by_mid_amt:
            carried_forward_by_mid_amt[key] = []
          carried_forward_by_mid_amt[key].append(int(cf_row["_carried_id"]))

        # Mark carried forward items (include TRANSACTION_DATE for month/year export)
        cf_for_merge = carried_forward_df[["MID", "MERCHANT_NAME", "PORTAL_AMOUNT", "CARRIED_FORWARD", "CARRIED_FROM", "TRANSACTION_DATE"]].copy()
        # ✅ Keep the ORIGINAL month the item first appeared in — do NOT relabel it to the
        # new upload month. Fall back to the upload month only if the original is missing.
        cf_for_merge["TRANSACTION_DATE"] = cf_for_merge["TRANSACTION_DATE"].apply(
          lambda v: str(v)[:10]
          if (v is not None and str(v).strip() and str(v).strip().lower() != "nan")
          else (hnb_monthly_txn_date or None)
        )

        if combined_portal.empty:
          combined_portal = cf_for_merge.copy()
        else:
          # Add CARRIED_FORWARD column to new portal data (False for new items)
          if "CARRIED_FORWARD" not in combined_portal.columns:
            combined_portal["CARRIED_FORWARD"] = False
            combined_portal["CARRIED_FROM"] = None
          combined_portal = pd.concat([combined_portal, cf_for_merge], ignore_index=True)

      matched_df, mismatch_df, not_in_bank_df, not_in_portal_df = reconcile_hnb_pos_summary(
        combined_portal,
        bank_sum if bank_sum is not None else pd.DataFrame(),
        threshold=40,
      )
      recovered_df, still_not_in_bank_df = recheck_not_in_bank_by_mid_amount(not_in_bank_df, bank_sum)

      # ✅ CARRY FORWARD: Identify which carried forward items got matched
      # Match by EXACT (MID, AMOUNT) - different amounts for same MID are independent
      matched_carried_ids = []
      for df_part in (matched_df, mismatch_df, recovered_df):
        if df_part is not None and not df_part.empty:
          for _, r in df_part.iterrows():
            mid = str(r["MID"])
            amt = round(float(r.get("PORTAL_AMOUNT", 0) or 0), 2)
            key = (mid, amt)
            if key in carried_forward_by_mid_amt and carried_forward_by_mid_amt[key]:
              # This EXACT (MID, AMOUNT) got matched - mark for deletion
              # Only delete ONE matching carried forward (in case of duplicates)
              matched_carried_ids.append(carried_forward_by_mid_amt[key].pop(0))

      # Delete matched carried forward items from unreconciled_portal
      # Store backup for undo restoration
      carried_forward_backup = []
      if matched_carried_ids:
        carried_forward_backup = db.delete_carried_forward_by_ids(user_id, matched_carried_ids, run_id=run_id)

      # optional: overwrite the "not in bank" output with the refined list
      not_in_bank_df = still_not_in_bank_df

      out_mismatch = output_hnb_mismatch_path(user_id)
      out_not_in_bank = output_hnb_not_in_bank_path(user_id)

      export_hnb_pos_reports(
        mismatch_df,
        not_in_bank_df,
        out_mismatch_path=str(out_mismatch),
        out_not_in_bank_path=str(out_not_in_bank),
        upload_month=started_at,  # Pass upload timestamp for new items
      )

      # ---------------------------------------------------------------
      # ✅ Write to global reconciled / unreconciled tables
      # Portal side of reconciled = matched + mismatch (both have a bank counterpart)
      # Bank  side of reconciled  = same set, bank amounts
      # unreconciled_portal = not_in_bank (portal rows with no bank match)
      # unreconciled_bank   = not_in_portal (bank rows with no portal match)
      # ---------------------------------------------------------------
      now_ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
      p_source = " + ".join(saved_portal_files) if saved_portal_files else ""
      b_source = " + ".join(saved_bank_files)   if saved_bank_files   else ""

      # --- reconciled portal (matched + mismatch, portal-amount side) ---
      rec_p_rows = []
      for df_part in (matched_df, mismatch_df):
        if df_part is not None and not df_part.empty:
          _rc = json.dumps(list(df_part.columns))
          for _, r in df_part.iterrows():
            # ✅ Use form-provided month/year for HNB Monthly transaction_date
            if hnb_monthly_txn_date:
              txn_date = hnb_monthly_txn_date
            else:
              # Fallback to portal data (max date for the MID)
              txn_date = r.get("TRANSACTION_DATE") or None
              if txn_date and str(txn_date).strip():
                txn_date = str(txn_date).strip()[:10]  # Ensure YYYY-MM-DD format
              else:
                txn_date = None
            rec_p_rows.append((
              int(user_id), int(run_id), ch, bk,
              str(r["MID"]),                            # match_key
              str(r["MID"]),                            # mid
              None,                                     # tid
              None,                                     # card_raw
              None, None,                               # card_first4, card_last4
              float(r.get("PORTAL_AMOUNT") or 0),       # amount
              p_source,                                 # source_file
              _rc,                                      # raw_cols
              json.dumps({k: (None if pd.isna(v) else (v.item() if hasattr(v, "item") else v)) for k, v in r.to_dict().items()}, default=str),  # raw_json
              txn_date,                                 # transaction_date (max date for the MID)
              "gmv",                                    # type
            ))
      if rec_p_rows:
        conn.executemany(
          """INSERT INTO reconciled_portal(
               user_id, run_id, channel, bank, match_key, mid, tid, card_raw, card_first4, card_last4,
               amount, source_file, raw_cols, raw_json, transaction_date, `type`
             ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
          rec_p_rows
        )

      # --- reconciled bank (matched + mismatch, bank-amount side) ---
      rec_b_rows = []
      for df_part in (matched_df, mismatch_df):
        if df_part is not None and not df_part.empty:
          _rc = json.dumps(list(df_part.columns))
          for _, r in df_part.iterrows():
            rec_b_rows.append((
              int(user_id), int(run_id), ch, bk,
              str(r["MID"]),                            # match_key
              str(r["MID"]),                            # merchantid
              None,                                     # tid
              None,                                     # card_masked
              None, None,                               # card_first4, card_last4
              float(r.get("BANK_AMOUNT") or 0),         # amount
              b_source,                                 # source_file
              _rc,                                      # raw_cols
              json.dumps({k: (None if pd.isna(v) else (v.item() if hasattr(v, "item") else v)) for k, v in r.to_dict().items()}, default=str),  # raw_json
              None,                                     # transaction_date (summary — no single date)
              "gmv",                                    # type
            ))
      if rec_b_rows:
        conn.executemany(
          """INSERT INTO reconciled_bank(
               user_id, run_id, channel, bank, match_key, merchantid, tid, card_masked, card_first4, card_last4,
               amount, source_file, raw_cols, raw_json, transaction_date, `type`
             ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
          rec_b_rows
        )

      # --- unreconciled portal (not_in_bank) ---
      # ✅ CARRY FORWARD: Only insert NEW items (not already carried forward)
      # Items that were carried forward and still not matched stay in DB as-is
      unrec_p_rows = []
      if not_in_bank_df is not None and not not_in_bank_df.empty:
        _rc_nib = json.dumps(list(not_in_bank_df.columns))
        for _, r in not_in_bank_df.iterrows():
          # Skip if this is a carried forward item (already in DB)
          is_carried = r.get("CARRIED_FORWARD", False)
          if is_carried:
            continue  # Already in unreconciled_portal, don't duplicate

          # ✅ Use form-provided month/year for HNB Monthly transaction_date
          if hnb_monthly_txn_date:
            txn_date = hnb_monthly_txn_date
          else:
            # Fallback to portal data (max date for the MID)
            txn_date = r.get("TRANSACTION_DATE") or None
            if txn_date and str(txn_date).strip():
              txn_date = str(txn_date).strip()[:10]  # Ensure YYYY-MM-DD format
            else:
              txn_date = None

          unrec_p_rows.append((
            int(user_id), ch, bk, "hnb_pos_summary", int(run_id),
            str(r["MID"]),                              # match_key
            str(r["MID"]),                              # mid
            None, None, None, None,                     # tid, card_raw, card_first4, card_last4
            float(r.get("PORTAL_AMOUNT") or 0),
            p_source,                                   # source_file
            _rc_nib,                                    # raw_cols
            json.dumps({k: (None if pd.isna(v) else (v.item() if hasattr(v, "item") else v)) for k, v in r.to_dict().items()}, default=str),  # raw_json
            txn_date,                                   # transaction_date (max date for the MID)
            now_ts,                                     # inserted_at
            "gmv",                                      # type
          ))
      if unrec_p_rows:
        conn.executemany(
          """INSERT INTO unreconciled_portal(
               user_id, channel, bank, open_table, run_id, match_key, mid, tid, card_raw, card_first4, card_last4,
               amount, source_file, raw_cols, raw_json, transaction_date, inserted_at, `type`
             ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
          unrec_p_rows
        )

      # --- unreconciled bank (not_in_portal) ---
      unrec_b_rows = []
      if not_in_portal_df is not None and not not_in_portal_df.empty:
        _rc_nip = json.dumps(list(not_in_portal_df.columns))
        for _, r in not_in_portal_df.iterrows():
          unrec_b_rows.append((
            int(user_id), ch, bk, "hnb_pos_summary", int(run_id),
            str(r["MID"]),                              # match_key
            str(r["MID"]),                              # merchantid
            None, None, None, None,                     # tid, card_masked, card_first4, card_last4
            float(r.get("BANK_AMOUNT") or 0),
            b_source,                                   # source_file
            _rc_nip,                                    # raw_cols
            json.dumps({k: (None if pd.isna(v) else (v.item() if hasattr(v, "item") else v)) for k, v in r.to_dict().items()}, default=str),  # raw_json
            None,                                       # transaction_date (summary)
            now_ts,                                     # inserted_at
            "gmv",                                      # type
          ))
      if unrec_b_rows:
        conn.executemany(
          """INSERT INTO unreconciled_bank(
               user_id, channel, bank, open_table, run_id, match_key, merchantid, tid, card_masked, card_first4, card_last4,
               amount, source_file, raw_cols, raw_json, transaction_date, inserted_at, `type`
             ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
          unrec_b_rows
        )

      # ✅ CARRY FORWARD: Count carried forward items in not_in_bank
      carried_forward_count = 0
      new_not_in_bank_count = 0
      if not_in_bank_df is not None and not not_in_bank_df.empty:
        if "CARRIED_FORWARD" in not_in_bank_df.columns:
          carried_forward_count = int(not_in_bank_df["CARRIED_FORWARD"].sum())
          new_not_in_bank_count = len(not_in_bank_df) - carried_forward_count
        else:
          new_not_in_bank_count = len(not_in_bank_df)

      stats = {
        "hnb_mismatch_rows": int(len(mismatch_df)),
        "hnb_matched_rows": int(len(matched_df)),
        "hnb_portal_not_in_bank_rows": int(len(not_in_bank_df)),
        "hnb_portal_not_in_bank_carried_forward": carried_forward_count,
        "hnb_portal_not_in_bank_new": new_not_in_bank_count,
        "hnb_carried_forward_matched": len(matched_carried_ids),
        "hnb_bank_not_in_portal_rows": int(len(not_in_portal_df)),
        "portal_files": saved_portal_files,
        "bank_files": saved_bank_files,
        # ✅ Store backup of deleted carried forward items for undo restoration
        "carried_forward_backup": carried_forward_backup,
      }

      conn.execute(
        "UPDATE recon_runs SET finished_at=?, stats_json=? WHERE id=? AND user_id=?",
        (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), json.dumps(stats), int(run_id), int(user_id))
      )
      conn.commit()
    finally:
      conn.close()

    db.set_meta(db.last_run_key(ch, bk), datetime.now().strftime("%Y-%m-%d %H:%M:%S"), user_id=user_id)

    # ✅ HNB POS Monthly revenue: recalculate after reconcile run
    try:
      _recalculate_hnb_monthly_pos_revenue(int(user_id))
    except Exception as _rev_err:
      print(f"[HNB POS Monthly revenue recalc] {_rev_err}")

    # ✅ values for status
    portal_total = round(pd.to_numeric(portal_sum.get("PORTAL_AMOUNT", 0), errors="coerce").fillna(0).sum(), 2) if portal_sum is not None else 0.0
    bank_total   = round(pd.to_numeric(bank_sum.get("BANK_AMOUNT", 0), errors="coerce").fillna(0).sum(), 2) if bank_sum is not None else 0.0

    mismatch_total_abs_diff = round(pd.to_numeric(mismatch_df.get("DIFFERENCE", 0), errors="coerce").fillna(0).abs().sum(), 2) if mismatch_df is not None else 0.0
    not_in_bank_total = round(pd.to_numeric(not_in_bank_df.get("PORTAL_AMOUNT", 0), errors="coerce").fillna(0).sum(), 2) if not_in_bank_df is not None else 0.0

    # ✅ CARRY FORWARD: Build message with carry forward info
    cf_msg = ""
    if carried_forward_count > 0 or len(matched_carried_ids) > 0:
      cf_msg = f" | Carried forward: {carried_forward_count} (matched: {len(matched_carried_ids)})"

    return redirect(url_for(
      "home",
    msg=(
      f"HNB POS. "
      f"Portal rows: {sum(portal_file_rows.values())} (Value: {portal_total}) | "
      f"Bank rows: {sum(bank_file_rows.values())} (Value: {bank_total}) | "
      f"Mismatches: {len(mismatch_df)} (Abs diff: {mismatch_total_abs_diff}) | "
      f"Portal not-in-bank: {len(not_in_bank_df)} (Value: {not_in_bank_total}){cf_msg}."
    )
      ))

     # -----------------------------
  # ✅ REVENUE FLOW (DB + CARRY FORWARD)
  # -----------------------------
  # -----------------------------
  # ✅ HNB USD-USD REVENUE FLOW (2-file: portal + bank with carry-forward)
  # -----------------------------
  if metric == "revenue" and ch == "ipg" and bk == "hnb_usd_usd":

    commission_today = (
      pd.concat(hnb_usd_usd_portal_frames, ignore_index=True)
      if hnb_usd_usd_portal_frames else pd.DataFrame()
    )
    bank_today = (
      pd.concat(hnb_usd_usd_bank_frames, ignore_index=True)
      if hnb_usd_usd_bank_frames else pd.DataFrame()
    )

    run_bk = _run_bank_for_metric(ch, bk, metric)  # "hnb_usd_usd_revenue"

    conn = db.connect()
    try:
      started_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
      cur = conn.execute(
        "INSERT INTO recon_runs(user_id, channel, bank, started_at, portal_files_json, bank_files_json) "
        "VALUES(?,?,?,?,?,?)",
        (int(user_id), ch, run_bk, started_at, json.dumps(saved_portal_files), json.dumps(saved_bank_files))
      )
      run_id = int(cur.lastrowid)

      # Use new reconciliation function
      recon_result = calc_hnb_usd_usd_reconciliation(
        commission_today, bank_today,
        source_file_comm=", ".join(saved_portal_files) if saved_portal_files else "",
        source_file_bank=", ".join(saved_bank_files) if saved_bank_files else "",
      )

      stats = recon_result.get("stats", {})
      reconciled = recon_result.get("reconciled", [])
      possible_matches = recon_result.get("possible_matches", [])
      unreconciled_commission = recon_result.get("unreconciled_commission", [])
      unreconciled_bank = recon_result.get("unreconciled_bank", [])

      # Save reconciled rows to DB (type='revenue')
      for rec in reconciled:
        comm_data = rec.get("commission", {})
        bank_data = rec.get("bank", {})
        difference = rec.get("difference", 0)
        match_type = rec.get("match_type", "")

        txn_date = str(comm_data.get("TXN_DATE", bank_data.get("BANK_DATE", "")))[:10]
        amount = float(bank_data.get("CREDIT", 0) or 0)

        # Save with difference in raw_json
        raw_json = json.dumps({
          "commission": comm_data,
          "bank": bank_data,
          "difference": difference,
          "match_type": match_type,
        }, default=str)

        conn.execute(
          """INSERT INTO reconciled_portal(user_id, run_id, channel, bank, match_key, amount, transaction_date, `type`, raw_json)
             VALUES(?,?,?,?,?,?,?,?,?)""",
          (int(user_id), run_id, ch, bk, f"rec_{run_id}_{txn_date}", amount, txn_date, "revenue", raw_json)
        )

      # Save possible matches to DB (type='possible_match')
      for pm in possible_matches:
        comm_data = pm.get("commission", {})
        bank_data = pm.get("bank", {})
        difference = pm.get("difference", 0)
        match_type = pm.get("match_type", "")

        txn_date = str(comm_data.get("TXN_DATE", bank_data.get("BANK_DATE", "")))[:10]
        amount = float(bank_data.get("CREDIT", 0) or 0)

        raw_json = json.dumps({
          "commission": comm_data,
          "bank": bank_data,
          "difference": difference,
          "match_type": match_type,
        }, default=str)

        conn.execute(
          """INSERT INTO reconciled_portal(user_id, run_id, channel, bank, match_key, amount, transaction_date, `type`, raw_json)
             VALUES(?,?,?,?,?,?,?,?,?)""",
          (int(user_id), run_id, ch, bk, f"pm_{run_id}_{txn_date}", amount, txn_date, "possible_match", raw_json)
        )

      # Build daily_df from reconciled rows
      daily_data = []
      for rec in reconciled:
        bank_data = rec.get("bank", {})
        bank_date = str(bank_data.get("BANK_DATE", ""))[:10]
        credit = float(bank_data.get("CREDIT", 0) or 0)
        if bank_date:
          daily_data.append({"DATE": bank_date, "REVENUE": credit})

      if daily_data:
        daily_df = pd.DataFrame(daily_data)
        daily_df = daily_df.groupby("DATE", as_index=False)["REVENUE"].sum()
      else:
        daily_df = pd.DataFrame(columns=["DATE", "REVENUE"])

      # Update stats
      stats["possible_matches_count"] = len(possible_matches)

      conn.execute(
        "UPDATE recon_runs SET finished_at=?, stats_json=? WHERE id=? AND user_id=?",
        (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), json.dumps(stats), int(run_id), int(user_id))
      )
      conn.commit()

    except Exception as e:
      conn.rollback()
      return _reconciliation_error_response(e, label="HNB USD-USD Revenue")
    finally:
      conn.close()

    # Export reconciliation reports - ONE file with 3 sheets for HNB USD-USD
    # Use output_revenue_xlsx_path for consistency with download route
    out_file = output_revenue_xlsx_path(user_id, ch, bk)

    # Build RECONCILED sheet (matches within $2.50 threshold)
    rec_rows = []
    for rec in reconciled:
      comm = rec.get("commission", {})
      bank = rec.get("bank", {})
      # For weekly matches, use REVENUE_SUM; for one-to-one, use REVENUE
      revenue = comm.get("REVENUE_SUM", comm.get("REVENUE", comm.get("AMOUNT", 0)))
      expected = comm.get("EXPECTED_BANK", revenue)  # For net, expected = sum - CEFT
      rec_rows.append({
        "DATE/WEEK": comm.get("TXN_DATE", comm.get("WEEK_KEY", "")),
        "MERCHANT": comm.get("MERCHANT", ""),
        "SEGMENT_ID": comm.get("PARTICULARS_ID", comm.get("SEGMENT_ID", "")),
        "REVENUE_SUM": revenue,
        "EXPECTED_BANK": expected,
        "CEFT_CHARGE": comm.get("CEFT_CHARGE", 0),
        "BANK_DATE": bank.get("BANK_DATE", ""),
        "PARTICULARS": bank.get("PARTICULARS_RAW", ""),
        "BANK_CREDIT": bank.get("CREDIT", 0),
        "DIFFERENCE": rec.get("difference", 0),
        "MATCH_TYPE": rec.get("match_type", ""),
      })

    rec_df = pd.DataFrame(rec_rows) if rec_rows else pd.DataFrame(columns=[
      "DATE/WEEK", "MERCHANT", "SEGMENT_ID", "REVENUE_SUM", "EXPECTED_BANK", "CEFT_CHARGE",
      "BANK_DATE", "PARTICULARS", "BANK_CREDIT", "DIFFERENCE", "MATCH_TYPE"
    ])

    # Build POSSIBLE_MATCHES sheet (matches with differences > $2.50 threshold but still matched)
    pm_rows = []
    for pm in possible_matches:
      comm = pm.get("commission", {})
      bank = pm.get("bank", {})
      revenue = comm.get("REVENUE_SUM", comm.get("REVENUE", comm.get("AMOUNT", 0)))
      expected = comm.get("EXPECTED_BANK", revenue)
      pm_rows.append({
        "DATE/WEEK": comm.get("TXN_DATE", comm.get("WEEK_KEY", "")),
        "MERCHANT": comm.get("MERCHANT", ""),
        "SEGMENT_ID": comm.get("PARTICULARS_ID", comm.get("SEGMENT_ID", "")),
        "REVENUE_SUM": revenue,
        "EXPECTED_BANK": expected,
        "CEFT_CHARGE": comm.get("CEFT_CHARGE", 0),
        "BANK_DATE": bank.get("BANK_DATE", ""),
        "PARTICULARS": bank.get("PARTICULARS_RAW", ""),
        "BANK_CREDIT": bank.get("CREDIT", 0),
        "DIFFERENCE": pm.get("difference", 0),
        "MATCH_TYPE": pm.get("match_type", "POSSIBLE_MATCH"),
      })

    pm_df = pd.DataFrame(pm_rows) if pm_rows else pd.DataFrame(columns=[
      "DATE/WEEK", "MERCHANT", "SEGMENT_ID", "REVENUE_SUM", "EXPECTED_BANK", "CEFT_CHARGE",
      "BANK_DATE", "PARTICULARS", "BANK_CREDIT", "DIFFERENCE", "MATCH_TYPE"
    ])

    # Build UNRECONCILED sheet - combine commission and bank unmatched rows
    unrec_rows = []
    for uc in unreconciled_commission:
      unrec_rows.append({
        "SOURCE": "COMMISSION",
        "DATE": uc.get("TXN_DATE", uc.get("WEEK_KEY", "")),
        "MERCHANT": uc.get("MERCHANT", ""),
        "SEGMENT_ID": uc.get("PARTICULARS_ID", uc.get("SEGMENT_ID", "")),
        "AMOUNT": uc.get("AMOUNT", 0),
        "REVENUE": uc.get("REVENUE", uc.get("REVENUE_SUM", 0)),
        "EXPECTED_BANK": uc.get("EXPECTED_BANK", uc.get("REVENUE", 0)),
        "BANK_DATE": "",
        "PARTICULARS": "",
        "BANK_CREDIT": "",
      })

    for ub in unreconciled_bank:
      unrec_rows.append({
        "SOURCE": "BANK",
        "DATE": "",
        "MERCHANT": "",
        "SEGMENT_ID": ub.get("PARTICULARS_ID", ""),
        "AMOUNT": "",
        "REVENUE": "",
        "EXPECTED_BANK": "",
        "BANK_DATE": ub.get("BANK_DATE", ""),
        "PARTICULARS": ub.get("PARTICULARS_RAW", ""),
        "BANK_CREDIT": ub.get("CREDIT", 0),
      })

    unrec_df = pd.DataFrame(unrec_rows) if unrec_rows else pd.DataFrame(columns=[
      "SOURCE", "DATE", "MERCHANT", "SEGMENT_ID", "AMOUNT", "REVENUE", "EXPECTED_BANK",
      "BANK_DATE", "PARTICULARS", "BANK_CREDIT"
    ])

    # persist + rebuild 7-day combined dashboard
    conn2 = db.connect()
    try:
      db.prune_revenue_runs(conn2, user_id=int(user_id), channel=ch, bank=run_bk, days=7)
      db.upsert_revenue_daily_for_run(
        conn2,
        run_id=int(run_id),
        user_id=int(user_id),
        channel=ch,
        bank=run_bk,
        daily_df=daily_df,
      )
      combined_daily_df, combined_total = db.get_revenue_dashboard_7day(
        conn2,
        user_id=int(user_id),
        channel=ch,
        bank=run_bk,
        days=7,
      )
      conn2.commit()
    finally:
      conn2.close()

    # ✅ Get enhanced portal with reconciliation columns
    enhanced_portal = recon_result.get("enhanced_portal", pd.DataFrame())

    # Write Excel file with sheets: PORTAL_WITH_RECON (main sheet), RECONCILED, UNRECONCILED
    with pd.ExcelWriter(out_file, engine="openpyxl") as xw:
      # PORTAL_WITH_RECON sheet (main sheet with all portal rows + reconciliation column)
      if not enhanced_portal.empty:
        # Select and order columns for the main report (no Revenue - Bank Reconciliation column)
        export_cols = []
        for col in ["TXN_DATE", "MERCHANT", "PARTICULARS_ID", "AMOUNT", "MDR_AMOUNT", "COST_AMOUNT", "REVENUE",
                    "Reconciliation with Bank Statement"]:
          if col in enhanced_portal.columns:
            export_cols.append(col)
        # Add any remaining columns except the difference column
        for col in enhanced_portal.columns:
          if col not in export_cols and not col.startswith("_") and col != "Revenue - Bank Reconciliation":
            export_cols.append(col)
        enhanced_portal[export_cols].to_excel(xw, index=False, sheet_name="PORTAL_WITH_RECON")
      else:
        pd.DataFrame(columns=["No data"]).to_excel(xw, index=False, sheet_name="PORTAL_WITH_RECON")

      rec_df.to_excel(xw, index=False, sheet_name="RECONCILED")
      unrec_df.to_excel(xw, index=False, sheet_name="UNRECONCILED")

    db.set_meta(
      db.last_run_key(ch, run_bk),
      datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
      user_id=int(user_id),
    )

    return redirect(url_for(
      "home",
      msg=(
        f"HNB IPG USD-USD Revenue done. "
        f"Commission: {len(commission_today)} rows | Bank: {len(bank_today)} rows | "
        f"Reconciled: {stats.get('reconciled_count', 0)} | "
        f"Possible Matches: {stats.get('possible_matches_count', 0)} | "
        f"Unreconciled: {stats.get('unreconciled_commission_count', 0) + stats.get('unreconciled_bank_count', 0)} | "
        f"Days: {len(combined_daily_df)} | Total: {combined_total}"
      )
    ))

  # -----------------------------
# ✅ COMMERCIAL REVENUE DASHBOARD FLOW (DB GMV state + commission upload)
# -----------------------------
  if metric == "revenue" and ch == "ipg" and bk == "commercial":

    bank_comm = (
      pd.concat(bank_comm_rev_frames, ignore_index=True)
      if bank_comm_rev_frames else
      pd.DataFrame(columns=[
        "match_key", "TXN_DATE", "UOR", "AMOUNT",
        "DISCOUNT_PAYMENT_AMOUNT", "BANK_COMMISSION_RATE_PCT",
        "SOURCE_FILE"
      ])
    )

    conn = db.connect()
    try:
      # log run (so undo history stays consistent)
      started_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
      cur = conn.execute(
      "INSERT INTO recon_runs(user_id, channel, bank, started_at, portal_files_json, bank_files_json) VALUES(?,?,?,?,?,?)",
      (int(user_id), ch, _run_bank_for_metric(ch, bk, metric), started_at, json.dumps(saved_portal_files), json.dumps(saved_bank_files))
      )

      run_id = int(cur.lastrowid)

      # ✅ Commission upload only + GMV state from DB
      daily_df, total_rev, info = calc_commercial_ipg_revenue_dashboard_from_db(
        conn,
        user_id=user_id,
        commission_df=bank_comm
      )

      _matched_rows = info.pop("matched_rows", None)
      _excluded_rows = info.pop("excluded_rows", None)
      stats = {
        "commercial_daily_rows": int(len(daily_df)),
        "commercial_total_revenue": float(total_rev),
        "portal_files": saved_portal_files,  # usually []
        "bank_files": saved_bank_files,
        "info": info,
      }

      conn.execute(
        "UPDATE recon_runs SET finished_at=?, stats_json=? WHERE id=? AND user_id=?",
        (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), json.dumps(stats), int(run_id), int(user_id))
      )
      _save_revenue_rows_to_portals(conn, int(user_id), int(run_id), ch, bk, _matched_rows, _excluded_rows)
      conn.commit()

    except Exception as e:
      conn.rollback()
      return _reconciliation_error_response(e, label="Commercial Revenue")

    finally:
      conn.close()

    # persist + rebuild 7-day combined dashboard
    run_bk = _run_bank_for_metric(ch, bk, metric)  # "commercial_revenue"
    conn2 = db.connect()
    try:
      db.prune_revenue_runs(conn2, user_id=int(user_id), channel=ch, bank=run_bk, days=7)
      db.upsert_revenue_daily_for_run(
        conn2,
        run_id=int(run_id),
        user_id=int(user_id),
        channel=ch,
        bank=run_bk,
        daily_df=daily_df,
      )
      combined_daily_df, combined_total = db.get_revenue_dashboard_7day(
        conn2,
        user_id=int(user_id),
        channel=ch,
        bank=run_bk,
        days=7,
      )
      conn2.commit()
    finally:
      conn2.close()

    # ✅ write revenue workbook (so dashboard can read)
    out_path = output_revenue_xlsx_path(user_id, ch, bk)
    with pd.ExcelWriter(out_path, engine="openpyxl") as xw:
      combined_daily_df.to_excel(xw, index=False, sheet_name="DAILY_REVENUE")

    db.set_meta(
      db.last_run_key(ch, run_bk),
      datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
      user_id=user_id
    )

    return redirect(url_for(
      "home",
      msg=(
        f"Commercial IPG Revenue dashboard done. "
        f"Bank rows: {_rows_total(bank_file_rows)} (Value: {round(_safe_sum(bank_comm, 'DISCOUNT_PAYMENT_AMOUNT'), 2)}) | "
        f"Days: {len(combined_daily_df)} | Total revenue: {combined_total}"
      )
    ))

  # -----------------------------
  # ✅ SEYLAN JUSTPAY REVENUE DASHBOARD FLOW
  # -----------------------------
  if metric == "revenue" and ch == "ipg" and bk == "seylan_justpay":

    bank_comm = (
      pd.concat(bank_comm_rev_frames, ignore_index=True)
      if bank_comm_rev_frames else
     pd.DataFrame(columns=[
  "match_key", "TXN_DATE", "REF14", "AMOUNT", "COMMISSION", "SOURCE_FILE"
])

    )

    conn = db.connect()

    try:
      started_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
      cur = conn.execute(
        "INSERT INTO recon_runs(user_id, channel, bank, started_at, portal_files_json, bank_files_json) "
        "VALUES(?,?,?,?,?,?)",
        (
          int(user_id),
          ch,
          _run_bank_for_metric(ch, bk, metric),  # seylan_justpay_revenue
          started_at,
          json.dumps(saved_portal_files),
          json.dumps(saved_bank_files),
        )
      )
      run_id = int(cur.lastrowid)

      # ✅ HOTFIX: normalize existing GMV carry-forward match_key to ALWAYS have 3 parts
      # Some old rows may have match_key like "REF|AMT" (2 parts) which breaks legacy unpacking.
      pt, bt = db.ensure_mode_tables(conn, ch, "seylan_justpay")  # GMV tables (carry-forward source)

      # Portal table: if exactly one pipe -> prepend a pipe so split("|") => ["", ref, amt]
      conn.execute(
        f"""
        UPDATE {pt}
        SET match_key = '|' || match_key
        WHERE user_id=?
          AND (LENGTH(match_key) - LENGTH(REPLACE(match_key,'|',''))) = 1
        """,
        (int(user_id),)
      )

      # Bank table too (safe)
      conn.execute(
        f"""
        UPDATE {bt}
        SET match_key = '|' || match_key
        WHERE user_id=?
          AND (LENGTH(match_key) - LENGTH(REPLACE(match_key,'|',''))) = 1
        """,
        (int(user_id),)
      )

      # ✅ Commission upload + GMV unreconciled state from DB
      daily_df, total_rev, info = calc_seylan_justpay_revenue_dashboard_from_db(
        conn,
        user_id=user_id,
        commission_df=bank_comm,
      )

      _matched_rows = info.pop("matched_rows", None)
      _excluded_rows = info.pop("excluded_rows", None)
      stats = {
        "justpay_daily_rows": int(len(daily_df)),
        "justpay_total_revenue": float(total_rev),
        "bank_files": saved_bank_files,
        "info": info,
      }

      conn.execute(
        "UPDATE recon_runs SET finished_at=?, stats_json=? WHERE id=? AND user_id=?",
        (
          datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
          json.dumps(stats),
          int(run_id),
          int(user_id),
        )
      )
      conn.commit()

    except Exception as e:
      conn.rollback()
      return _reconciliation_error_response(e, label="Seylan JustPay Revenue")

    finally:
      conn.close()

      # ✅ Store this run’s daily revenue rows (so tomorrow also shows it)
    run_bk = _run_bank_for_metric(ch, bk, metric)  # "seylan_justpay_revenue"

    conn2 = db.connect()
    try:
      # purge expired runs first (older than 7 days by upload date)
      db.prune_revenue_runs(conn2, user_id=int(user_id), channel=ch, bank=run_bk, days=7)

      # store per-run rows
      db.upsert_revenue_daily_for_run(
        conn2,
        run_id=int(run_id),
        user_id=int(user_id),
        channel=ch,
        bank=run_bk,
        daily_df=daily_df,
      )

      conn2.commit()

      # rebuild combined dashboard across last 7 days (non-undone)
      combined_daily_df, combined_total = db.get_revenue_dashboard_7day(
        conn2,
        user_id=int(user_id),
        channel=ch,
        bank=run_bk,
        days=7,
      )
      _save_revenue_rows_to_portals(conn2, int(user_id), int(run_id), ch, bk, _matched_rows, _excluded_rows)
      conn2.commit()
    finally:
      conn2.close()

    # ✅ Write COMBINED revenue workbook (this is what home reads)
    out_path = output_revenue_xlsx_path(user_id, ch, bk)
    with pd.ExcelWriter(out_path, engine="openpyxl") as xw:
      combined_daily_df.to_excel(xw, index=False, sheet_name="DAILY_REVENUE")

    # (optional) if you show total somewhere, you can use combined_total

    db.set_meta(
      db.last_run_key(ch, _run_bank_for_metric(ch, bk, metric)),
      datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
      user_id=user_id,
    )

    return redirect(url_for(
      "home",
      msg=(
        f"Seylan JustPay Revenue done. "
        f"Bank rows: {_rows_total(bank_file_rows)} (Value: {round(_safe_sum(bank_comm, 'AMOUNT'), 2)}) | "
        f"Days: {len(daily_df)} | Total revenue: {total_rev}"
      )
    ))

  # -----------------------------
  # ✅ SEYLAN MPGS REVENUE DASHBOARD FLOW (all 5 banks)
  # -----------------------------
  if metric == "revenue" and ch == "ipg" and bk == "seylan_mpgs_revenue":

    bank_comm = (
      pd.concat(bank_comm_rev_frames, ignore_index=True)
      if bank_comm_rev_frames else
      pd.DataFrame(columns=[
        "match_key","TXN_DATE","CARD_FIRST6","CARD_LAST1","AMOUNT","MDR_AMOUNT","BANK_COST","GATEWAY","SOURCE_FILE"
      ])
    )

    run_bk = _run_bank_for_metric(ch, bk, metric)  # -> "seylan_mpgs_revenue"

    # --------- run + calc (conn1) ---------
    conn = db.connect()
    try:
      started_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

      cur = conn.execute(
        "INSERT INTO recon_runs(user_id, channel, bank, started_at, portal_files_json, bank_files_json) "
        "VALUES(?,?,?,?,?,?)",
        (int(user_id), ch, run_bk, started_at, json.dumps(saved_portal_files), json.dumps(saved_bank_files))
      )
      run_id = int(cur.lastrowid)

      daily_df, total_rev, info, matched_rows, excluded_rows = calc_seylan_mpgs_revenue_dashboard_from_db(
        conn,
        user_id=int(user_id),
        commission_df=bank_comm,
      )

      stats = {
        "seylan_mpgs_revenue_daily_rows": int(len(daily_df)),
        "seylan_mpgs_revenue_total_revenue": float(total_rev),
        "seylan_mpgs_revenue_matched_rows": int(len(matched_rows)),
        "seylan_mpgs_revenue_excluded_rows": int(len(excluded_rows)),
        "bank_files": saved_bank_files,
        "info": info,
      }

      conn.execute(
        "UPDATE recon_runs SET finished_at=?, stats_json=? WHERE id=? AND user_id=?",
        (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), json.dumps(stats), int(run_id), int(user_id))
      )
      conn.commit()

    except Exception as e:
      conn.rollback()
      return _reconciliation_error_response(e, label="Seylan MPGS Revenue")
    finally:
      conn.close()

    # --------- Update revenue on GMV rows (conn2) ---------
    conn2 = db.connect()
    try:
      # Update revenue column on existing GMV rows in reconciled_portal
      _save_revenue_rows_to_portals(conn2, int(user_id), int(run_id), ch, bk, matched_rows, excluded_rows)
      conn2.commit()
    finally:
      conn2.close()

    # --------- write workbook (what home reads) ---------
    out_path = output_revenue_xlsx_path(user_id, ch, bk)

    # Write Excel output with daily revenue data
    with pd.ExcelWriter(str(out_path), engine="openpyxl") as writer:
      sheet_df = daily_df if daily_df is not None else pd.DataFrame(columns=["DATE","REVENUE"])
      sheet_df.to_excel(writer, sheet_name="Daily Revenue", index=False)

      # Add summary sheet
      summary_df = pd.DataFrame({
        "Metric": ["Total Revenue", "Days", "Commission Rows"],
        "Value": [
          float(total_rev or 0.0),
          int(len(sheet_df)),
          int(info.get("commission_rows_after_exclusion", 0))
        ]
      })
      summary_df.to_excel(writer, sheet_name="Summary", index=False)

    db.set_meta(
      db.last_run_key(ch, run_bk),
      datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
      user_id=int(user_id),
    )

    return redirect(url_for(
      "home",
      msg=(
        f"Seylan MPGS Revenue done (all 5 banks). "
        f"Commission rows: {info.get('commission_rows_after_exclusion', 0)} | "
        f"Days: {len(daily_df)} | Total revenue: {round(total_rev, 2)}"
      )
    ))

  # -----------------------------
  # ✅ HNB REVENUE (Calculate from bank report, fill into GMV rows)
  # -----------------------------
  if metric == "revenue" and ch == "ipg" and bk == "hnb_revenue":
    bank_comm = (
      pd.concat(bank_comm_rev_frames, ignore_index=True)
      if bank_comm_rev_frames else
      pd.DataFrame(columns=["TXN_DATE", "GATEWAY", "PAYMENT_AMOUNT", "AMOUNT", "MDR_RATE", "COST_RATE", "REVENUE", "SOURCE_FILE"])
    )

    run_bk = "hnb_revenue"

    conn = db.connect()
    try:
      started_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

      cur = conn.execute(
        "INSERT INTO recon_runs(user_id, channel, bank, started_at, portal_files_json, bank_files_json) "
        "VALUES(?,?,?,?,?,?)",
        (int(user_id), ch, run_bk, started_at, json.dumps(saved_portal_files), json.dumps(saved_bank_files))
      )
      run_id = int(cur.lastrowid)

      # Calculate daily revenue aggregation
      if not bank_comm.empty and "TXN_DATE" in bank_comm.columns and "REVENUE" in bank_comm.columns:
        daily_df = bank_comm.groupby("TXN_DATE").agg({
          "REVENUE": "sum",
          "PAYMENT_AMOUNT": "sum" if "PAYMENT_AMOUNT" in bank_comm.columns else lambda x: 0,
          "AMOUNT": "sum" if "AMOUNT" in bank_comm.columns else lambda x: 0,
        }).reset_index()
        daily_df.columns = ["DATE", "REVENUE", "PAYMENT_AMOUNT", "AMOUNT"]
        daily_df = daily_df.sort_values("DATE")
        total_rev = float(daily_df["REVENUE"].sum())
      else:
        daily_df = pd.DataFrame(columns=["DATE", "REVENUE", "PAYMENT_AMOUNT", "AMOUNT"])
        total_rev = 0.0

      stats = {
        "hnb_revenue_daily_rows": int(len(daily_df)),
        "hnb_revenue_total_revenue": float(total_rev),
        "hnb_revenue_bank_rows": int(len(bank_comm)),
        "bank_files": saved_bank_files,
      }

      conn.execute(
        "UPDATE recon_runs SET finished_at=?, stats_json=? WHERE id=? AND user_id=?",
        (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), json.dumps(stats), int(run_id), int(user_id))
      )

      # UPDATE revenue onto existing HNB GMV rows in reconciled_portal
      # Group bank_comm by (GATEWAY, TXN_DATE) and distribute revenue proportionally by amount
      if not bank_comm.empty:
        grouped_rev = bank_comm.groupby(["GATEWAY", "TXN_DATE"]).agg(
          REVENUE=("REVENUE", "sum"),
          PAYMENT_AMOUNT=("PAYMENT_AMOUNT", "sum"),
        ).reset_index()

        for _, grp in grouped_rev.iterrows():
          gateway = str(grp["GATEWAY"]).strip()
          txn_date = str(grp["TXN_DATE"]).strip()
          total_revenue = float(grp["REVENUE"] or 0)

          if not txn_date or txn_date.lower() in ("nat", "none", "null", "nan"):
            continue

          # Find matching GMV rows in reconciled_portal for this gateway + date
          gmv_rows = conn.execute(
            """SELECT id, amount FROM reconciled_portal
               WHERE user_id=? AND channel=? AND bank=?
               AND DATE(transaction_date)=?
               AND (`type`='gmv' OR `type` IS NULL OR `type`='')""",
            (int(user_id), ch, gateway, txn_date)
          ).fetchall()

          if not gmv_rows:
            continue

          total_amount = sum(float(r["amount"] or 0) for r in gmv_rows)

          for gmv_row in gmv_rows:
            row_amount = float(gmv_row["amount"] or 0)
            if total_amount > 0:
              row_revenue = round(total_revenue * row_amount / total_amount, 2)
            else:
              row_revenue = round(total_revenue / len(gmv_rows), 2)
            # Store NULL instead of 0 so zero-revenue rows aren't counted
            row_revenue = row_revenue if row_revenue != 0 else None

            conn.execute(
              "UPDATE reconciled_portal SET revenue=? WHERE id=?",
              (row_revenue, int(gmv_row["id"]))
            )

      conn.commit()

    except Exception as e:
      conn.rollback()
      return _reconciliation_error_response(e, label="HNB Revenue")
    finally:
      conn.close()

    # Write workbook
    out_path = output_revenue_xlsx_path(user_id, ch, bk)
    with pd.ExcelWriter(str(out_path), engine="openpyxl") as writer:
      sheet_df = daily_df if daily_df is not None else pd.DataFrame(columns=["DATE", "REVENUE"])
      sheet_df.to_excel(writer, sheet_name="Daily Revenue", index=False)

      # Summary sheet
      summary_df = pd.DataFrame({
        "Metric": ["Total Revenue", "Days", "Bank Rows"],
        "Value": [
          float(total_rev or 0.0),
          int(len(sheet_df)),
          int(len(bank_comm))
        ]
      })
      summary_df.to_excel(writer, sheet_name="Summary", index=False)

    db.set_meta(
      db.last_run_key(ch, run_bk),
      datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
      user_id=int(user_id),
    )

    return redirect(url_for(
      "home",
      msg=(
        f"HNB Revenue done. "
        f"Bank rows: {len(bank_comm)} | "
        f"Days: {len(daily_df)} | Total revenue: {round(total_rev, 2)}"
      )
    ))

   # -----------------------------
  # ✅ SEYLAN JUSTPAY GMV (CARRY-FORWARD)  ✅ DATE REMOVED
  #   - Uses DB open tables as carry-forward pool
  #   - Adds new uploads to pool
  #   - Reconciles REF14 + AMOUNT (tol=2)
  #   - Rewrites open tables with remaining unreconciled
  #
  # ✅ IMPORTANT FOR UNDO:
  #   - Snapshot CURRENT open rows into recon_deleted_* BEFORE wiping tables
  #   - Then undo can restore them using restore_matched_rows=True
  # -----------------------------
  if metric == "gmv" and ch == "ipg" and bk == "seylan_justpay":

    # 1) new uploads (this run)
    portal_new = (
      pd.concat(seylan_jp_portal_frames, ignore_index=True)
      if seylan_jp_portal_frames else
      pd.DataFrame(columns=["ref14","calc_amount_norm","PAYMENT_AMOUNT","source_file","raw_cols","raw_json"])
    )

    bank_new = (
      pd.concat(seylan_jp_bank_frames, ignore_index=True)
      if seylan_jp_bank_frames else
      pd.DataFrame(columns=["ref14","amount_norm","source_file","raw_cols","raw_json"])
    )

    # ensure required columns exist
    for c in ["ref14","calc_amount_norm","PAYMENT_AMOUNT","source_file","raw_cols","raw_json"]:
      if c not in portal_new.columns:
        portal_new[c] = None
    for c in ["ref14","amount_norm","source_file","raw_cols","raw_json"]:
      if c not in bank_new.columns:
        bank_new[c] = None

    conn = db.connect()
    try:
      started_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

      # 2) log run (so history/undo is consistent)
      cur = conn.execute(
        "INSERT INTO recon_runs(user_id, channel, bank, started_at, portal_files_json, bank_files_json) "
        "VALUES(?,?,?,?,?,?)",
        (int(user_id), ch, bk, started_at, json.dumps(saved_portal_files), json.dumps(saved_bank_files))
      )
      run_id = int(cur.lastrowid)

      pt, bt = db.ensure_mode_tables(conn, ch, bk)

      # 3) load existing open (carry-forward pool) from DB
      #    (Just REF14 + amount; date removed)
      db_portal = conn.read_sql(
        f"SELECT card_raw AS ref14, amount AS calc_amount_norm, source_file, raw_cols, raw_json "
        f"FROM {pt} WHERE user_id=?",
        params=(int(user_id),)
      )
      db_bank = conn.read_sql(
        f"SELECT card_masked AS ref14, amount AS amount_norm, source_file, raw_cols, raw_json "
        f"FROM {bt} WHERE user_id=?",
        params=(int(user_id),)
      )

      if not db_portal.empty:
        db_portal["ref14"] = db_portal["ref14"].astype(str).str.strip()
      if not db_bank.empty:
        db_bank["ref14"] = db_bank["ref14"].astype(str).str.strip()

      # 4) build combined pool = (previous open) + (new uploads)
      portal_pool = pd.concat([db_portal, portal_new], ignore_index=True)
      bank_pool   = pd.concat([db_bank, bank_new], ignore_index=True)

      # 5) reconcile on combined pool (REF14 + AMOUNT only)
      reconciled_df, unrecon_portal_df, unrecon_bank_df = reconcile_seylan_justpay_gmv_tol2(
        portal_pool,
        bank_pool,
        tol_amount=2.0
      )

      # 6) write output workbook (reconciled + remaining)
      out_path = output_xlsx_path(user_id, ch, bk)
      export_seylan_justpay_gmv_recon_report(
        reconciled_df=reconciled_df,
        unreconciled_portal_df=unrecon_portal_df,
        unreconciled_bank_df=unrecon_bank_df,
        out_path=str(out_path),
      )


      # ✅ archive this run’s workbook (so undo can restore previous reconciled file)
      archive_path = APP_DIR / f"gmv_user_{int(user_id)}_{ch}_{bk}_run_{int(run_id)}.xlsx"
      try:
        shutil.copyfile(str(out_path), str(archive_path))
      except Exception:
        pass


      # 7) ✅ SNAPSHOT CURRENT OPEN STATE BEFORE WIPE (so undo can restore)
      now_ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

      old_p = conn.execute(
        f"""SELECT
              id, match_key, mid, tid,
              card_raw, card_first4, card_last4,
              amount, source_file, raw_cols, raw_json, inserted_at
            FROM {pt}
            WHERE user_id=?""",
        (int(user_id),)
      ).fetchall()

      if old_p:
        conn.executemany(
          """
          INSERT INTO recon_deleted_portal(
            run_id, user_id, channel, bank, open_table, orig_id,
            match_key, mid, tid, card_raw, card_first4, card_last4,
            amount, source_file, raw_cols, raw_json, inserted_at
          ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
          """,
          [
            (
              int(run_id), int(user_id), ch, bk, pt, int(r["id"]),
              str(r["match_key"] or ""), str(r["mid"] or ""), str(r["tid"] or ""),
              str(r["card_raw"] or ""), str(r["card_first4"] or ""), str(r["card_last4"] or ""),
              float(r["amount"] or 0),
              str(r["source_file"] or ""), str(r["raw_cols"] or ""), str(r["raw_json"] or ""),
              str(r["inserted_at"] or now_ts),
            )
            for r in old_p
          ]
        )

      old_b = conn.execute(
        f"""SELECT
              id, match_key, merchantid, tid,
              card_masked, card_first4, card_last4,
              amount, source_file, raw_cols, raw_json, inserted_at
            FROM {bt}
            WHERE user_id=?""",
        (int(user_id),)
      ).fetchall()

      if old_b:
        conn.executemany(
          """
          INSERT INTO recon_deleted_bank(
            run_id, user_id, channel, bank, open_table, orig_id,
            match_key, merchantid, tid, card_masked, card_first4, card_last4,
            amount, source_file, raw_cols, raw_json, inserted_at
          ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
          """,
          [
            (
              int(run_id), int(user_id), ch, bk, bt, int(r["id"]),
              str(r["match_key"] or ""), str(r["merchantid"] or ""), str(r["tid"] or ""),
              str(r["card_masked"] or ""), str(r["card_first4"] or ""), str(r["card_last4"] or ""),
              float(r["amount"] or 0),
              str(r["source_file"] or ""), str(r["raw_cols"] or ""), str(r["raw_json"] or ""),
              str(r["inserted_at"] or now_ts),
            )
            for r in old_b
          ]
        )

      # 8) ✅ REWRITE DB open tables with remaining unreconciled (carry-forward state)
      conn.execute(f"DELETE FROM {pt} WHERE user_id=?", (int(user_id),))
      conn.execute(f"DELETE FROM {bt} WHERE user_id=?", (int(user_id),))

      # insert remaining portal (match_key = REF14 only)
      if unrecon_portal_df is None:
        unrecon_portal_df = pd.DataFrame()
      if not unrecon_portal_df.empty:
        for c in ["ref14","calc_amount_norm","source_file","raw_cols","raw_json"]:
          if c not in unrecon_portal_df.columns:
            unrecon_portal_df[c] = None

        rows = []
        for _, r in unrecon_portal_df.iterrows():
          ref = str(r.get("ref14") or "").strip()
          rows.append((
            int(user_id),
            int(run_id),
            ref,            # match_key
            "", "",         # mid, tid
            ref,            # card_raw stores REF14
            "", "",         # card_first4, card_last4
            float(r.get("calc_amount_norm", 0) or 0),
            str(r.get("source_file", "")),
            str(r.get("raw_cols", "")),
            str(r.get("raw_json", "")),
            now_ts,
          ))

        conn.executemany(
          f"""INSERT INTO {pt}(
            user_id, run_id, match_key, mid, tid,
            card_raw, card_first4, card_last4,
            amount, source_file, raw_cols, raw_json, inserted_at
          ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)""",
          rows
        )

      # insert remaining bank (match_key = REF14 only)
      if unrecon_bank_df is None:
        unrecon_bank_df = pd.DataFrame()
      if not unrecon_bank_df.empty:
        for c in ["ref14","amount_norm","source_file","raw_cols","raw_json"]:
          if c not in unrecon_bank_df.columns:
            unrecon_bank_df[c] = None

        rows = []
        for _, r in unrecon_bank_df.iterrows():
          ref = str(r.get("ref14") or "").strip()
          rows.append((
            int(user_id),
            int(run_id),
            ref,            # match_key
            "", "",         # merchantid, tid
            ref,            # card_masked stores REF14
            "", "",         # card_first4, card_last4
            float(r.get("amount_norm", 0) or 0),
            str(r.get("source_file", "")),
            str(r.get("raw_cols", "")),
            str(r.get("raw_json", "")),
            now_ts,
          ))

        conn.executemany(
          f"""INSERT INTO {bt}(
            user_id, run_id, match_key, merchantid, tid,
            card_masked, card_first4, card_last4,
            amount, source_file, raw_cols, raw_json, inserted_at
          ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)""",
          rows
        )

      # 9) finalize run stats
      stats = {
        "matched_count": int(len(reconciled_df) if reconciled_df is not None else 0),
        "open_portal_after": int(len(unrecon_portal_df) if unrecon_portal_df is not None else 0),
        "open_bank_after": int(len(unrecon_bank_df) if unrecon_bank_df is not None else 0),
        "portal_files": saved_portal_files,
        "bank_files": saved_bank_files,
      }

      conn.execute(
        "UPDATE recon_runs SET finished_at=?, stats_json=? WHERE id=? AND user_id=?",
        (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), json.dumps(stats), int(run_id), int(user_id))
      )
      conn.commit()

    finally:
      conn.close()

    db.set_meta(db.last_run_key(ch, bk), datetime.now().strftime("%Y-%m-%d %H:%M:%S"), user_id=user_id)

    return redirect(url_for(
      "home",
      msg=(
        f"Seylan JustPay GMV (carry-forward) done (tol=2). "
        f"Portal rows: {_rows_total(portal_file_rows)} (Value: {round(_safe_sum(portal_new, 'calc_amount_norm'), 2)}) | "
        f"Bank rows: {_rows_total(bank_file_rows)} (Value: {round(_safe_sum(bank_new, 'amount_norm'), 2)}) | "
        f"Reconciled: {_fmt(len(reconciled_df))} | "
        f"Open Portal (carried): {len(unrecon_portal_df)} | "
        f"Open Bank (carried): {len(unrecon_bank_df)}"
      )
    ))

  # -----------------------------
  # ✅ HNB IPG GMV (1-to-1 matching by date + card + amount)
  # -----------------------------
  if ch == "ipg" and bk == "hnb_ipg_gmv":
    import re
    portal_cols = ["match_key", "txn_date_norm", "card_norm", "card_clean", "amount_norm", "gateway_raw", "source_file", "raw_json"]
    bank_cols = ["match_key", "txn_date_norm", "card_norm", "card_clean", "amount_norm", "prod_type_raw", "source_file", "raw_json"]

    new_portal = pd.concat(hnb_ipg_gmv_portal_frames, ignore_index=True) if hnb_ipg_gmv_portal_frames else pd.DataFrame(columns=portal_cols)
    new_bank = pd.concat(hnb_ipg_gmv_bank_frames, ignore_index=True) if hnb_ipg_gmv_bank_frames else pd.DataFrame(columns=bank_cols)

    out_path = output_xlsx_path(user_id, ch, bk)

    # Diagnostic: log frame counts
    print(f"[HNB IPG GMV] Portal frames: {len(hnb_ipg_gmv_portal_frames)}, Bank frames: {len(hnb_ipg_gmv_bank_frames)}")
    print(f"[HNB IPG GMV] Portal rows: {len(new_portal)}, Bank rows: {len(new_bank)}")
    if not new_portal.empty:
      gw_vals = new_portal.get("gateway_raw", pd.Series(dtype=str)).dropna().unique().tolist()
      print(f"[HNB IPG GMV] Gateway values in portal: {gw_vals[:10]}")

    conn = db.connect()
    try:
      started_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
      cur = conn.execute(
        "INSERT INTO recon_runs(user_id, channel, bank, started_at, portal_files_json, bank_files_json) VALUES(?,?,?,?,?,?)",
        (int(user_id), ch, bk, started_at, json.dumps(saved_portal_files), json.dumps(saved_bank_files))
      )
      run_id = int(cur.lastrowid)

      pt, bt = db.ensure_mode_tables(conn, ch, bk)

      # ---- 1-to-1 Matching by match_key ----
      matched_portal_idx = set()
      matched_bank_idx = set()
      matched_portal_rows = []
      matched_bank_rows = []

      # Build bank lookup: match_key -> list of (idx, row)
      bank_lookup = defaultdict(list)
      for idx, row in new_bank.iterrows():
        mk = str(row.get("match_key", "")).strip()
        if mk:
          bank_lookup[mk].append((idx, row))

      # ---- FIRST PASS: Standard matching (first 6 + last 2 digits) ----
      for p_idx, p_row in new_portal.iterrows():
        p_mk = str(p_row.get("match_key", "")).strip()
        if not p_mk or p_idx in matched_portal_idx:
          continue

        # Find unmatched bank row with same match_key
        if p_mk in bank_lookup:
          for b_idx, b_row in bank_lookup[p_mk]:
            if b_idx not in matched_bank_idx:
              # Match found - store full rows
              matched_portal_idx.add(p_idx)
              matched_bank_idx.add(b_idx)
              matched_portal_rows.append(p_row)
              matched_bank_rows.append(b_row)
              break

      # ---- SECOND PASS: Match remaining unreconciled using only last 4 digits ----
      # Build bank lookup using last 4 digits of ORIGINAL cleaned card (not normalized)
      bank_lookup_last4 = defaultdict(list)
      for idx, row in new_bank.iterrows():
        if idx in matched_bank_idx:
          continue  # Skip already matched
        # Use card_clean (original digits only) for last 4 matching
        card_clean = str(row.get("card_clean", ""))
        card_last4 = card_clean[-4:] if len(card_clean) >= 4 else card_clean
        txn_date = str(row.get("txn_date_norm", "")).strip()
        amount = str(row.get("amount_norm", "")).strip()
        alt_mk = f"{txn_date}|{card_last4}|{amount}"
        bank_lookup_last4[alt_mk].append((idx, row))

      # Try matching unreconciled portal rows with last 4 digit keys
      for p_idx, p_row in new_portal.iterrows():
        if p_idx in matched_portal_idx:
          continue  # Skip already matched

        # Use card_clean (original digits only) for last 4 matching
        card_clean = str(p_row.get("card_clean", ""))
        card_last4 = card_clean[-4:] if len(card_clean) >= 4 else card_clean
        txn_date = str(p_row.get("txn_date_norm", "")).strip()
        amount = str(p_row.get("amount_norm", "")).strip()
        p_mk_last4 = f"{txn_date}|{card_last4}|{amount}"

        if p_mk_last4 in bank_lookup_last4:
          for b_idx, b_row in bank_lookup_last4[p_mk_last4]:
            if b_idx not in matched_bank_idx:
              # Match found via last 4 digits
              matched_portal_idx.add(p_idx)
              matched_bank_idx.add(b_idx)
              matched_portal_rows.append(p_row)
              matched_bank_rows.append(b_row)
              break

      # Unmatched - keep ALL original columns
      unrecon_portal = new_portal.loc[~new_portal.index.isin(matched_portal_idx)].copy()
      unrecon_bank = new_bank.loc[~new_bank.index.isin(matched_bank_idx)].copy()

      now_ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

      # Insert reconciled into global tables with FULL data including revenue
      total_revenue = 0.0
      for p_row, b_row in zip(matched_portal_rows, matched_bank_rows):
        gateway_name = str(p_row.get("gateway_raw", "")).strip()
        portal_raw = str(p_row.get("raw_json", "{}"))
        bank_raw = str(b_row.get("raw_json", "{}"))
        # Get revenue from bank row (calculated during bank file processing)
        # Store NULL instead of 0 so revenue counts only include rows with actual revenue
        _raw_revenue = float(b_row.get("revenue", 0) or 0)
        row_revenue = _raw_revenue if _raw_revenue != 0 else None
        total_revenue += _raw_revenue
        _td = str(p_row.get("txn_date_norm", "") or "").strip()
        txn_date = None if (not _td or _td.lower() in ("nat", "none", "null", "nan")) else _td

        conn.execute(
          """INSERT INTO reconciled_portal(
            user_id, run_id, channel, bank, match_key, mid, tid,
            card_raw, card_first4, card_last4, amount, gateway, transaction_date, source_file, raw_cols, raw_json, reconciled_at, revenue
          ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
          (int(user_id), int(run_id), ch, gateway_name, str(p_row.get("match_key", "")),
           "", "", str(p_row.get("card_norm", "")), "", "",
           float(p_row.get("amount_norm", 0)), gateway_name, txn_date,
           str(p_row.get("source_file", "")), "", portal_raw, now_ts, row_revenue)
        )
        conn.execute(
          """INSERT INTO reconciled_bank(
            user_id, run_id, channel, bank, match_key, merchantid, tid,
            card_masked, card_first4, card_last4, amount, transaction_date, source_file, raw_cols, raw_json, reconciled_at, revenue
          ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
          (int(user_id), int(run_id), ch, gateway_name, str(b_row.get("match_key", "")),
           "", "", str(b_row.get("card_norm", "")), "", "",
           float(b_row.get("amount_norm", 0)), txn_date, str(b_row.get("source_file", "")),
           "", bank_raw, now_ts, row_revenue)
        )

      # Insert unreconciled portal with FULL data (both mode-specific and global tables)
      if not unrecon_portal.empty:
        for _, r in unrecon_portal.iterrows():
          gateway_name = str(r.get("gateway_raw", "")).strip()
          raw_json_str = str(r.get("raw_json", "{}"))
          # Insert into mode-specific open_portal table
          conn.execute(
            f"""INSERT INTO {pt}(
              user_id, run_id, match_key, mid, tid,
              card_raw, card_first4, card_last4, amount, source_file, raw_cols, raw_json, inserted_at
            ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)""",
            (int(user_id), int(run_id), str(r.get("match_key", "")),
             "", "", str(r.get("card_norm", "")), "", "",
             float(r.get("amount_norm", 0)), str(r.get("source_file", "")),
             gateway_name, raw_json_str, now_ts)
          )
          # Also insert into global unreconciled_portal table
          _utd = str(r.get("txn_date_norm", "") or "").strip()
          unrec_txn_date = None if (not _utd or _utd.lower() in ("nat", "none", "null", "nan")) else _utd
          conn.execute(
            """INSERT INTO unreconciled_portal(
              user_id, channel, bank, open_table, run_id, match_key, mid, tid,
              card_raw, card_first4, card_last4, amount, gateway, transaction_date, source_file, raw_cols, raw_json, inserted_at
            ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
            (int(user_id), ch, gateway_name, pt, int(run_id), str(r.get("match_key", "")),
             "", "", str(r.get("card_norm", "")), "", "",
             float(r.get("amount_norm", 0)), gateway_name, unrec_txn_date, str(r.get("source_file", "")),
             "", raw_json_str, now_ts)
          )

      # Insert unreconciled bank with FULL data (both mode-specific and global tables)
      if not unrecon_bank.empty:
        for _, r in unrecon_bank.iterrows():
          prod_type = str(r.get("prod_type_raw", "")).strip()
          raw_json_str = str(r.get("raw_json", "{}"))
          unrec_bank_revenue = float(r.get("revenue", 0) or 0)
          _ubtd = str(r.get("txn_date_norm", "") or "").strip()
          unrec_bank_txn_date = None if (not _ubtd or _ubtd.lower() in ("nat", "none", "null", "nan")) else _ubtd
          # Insert into mode-specific open_bank table
          conn.execute(
            f"""INSERT INTO {bt}(
              user_id, run_id, match_key, merchantid, tid,
              card_masked, card_first4, card_last4, amount, source_file, raw_cols, raw_json, inserted_at
            ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)""",
            (int(user_id), int(run_id), str(r.get("match_key", "")),
             "", "", str(r.get("card_norm", "")), "", "",
             float(r.get("amount_norm", 0)), str(r.get("source_file", "")),
             prod_type, raw_json_str, now_ts)
          )
          # Also insert into global unreconciled_bank table (with revenue and transaction_date)
          conn.execute(
            """INSERT INTO unreconciled_bank(
              user_id, channel, bank, open_table, run_id, match_key, merchantid, tid,
              card_masked, card_first4, card_last4, amount, transaction_date, source_file, raw_cols, raw_json, inserted_at, revenue
            ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
            (int(user_id), ch, prod_type if prod_type else bk, bt, int(run_id), str(r.get("match_key", "")),
             "", "", str(r.get("card_norm", "")), "", "",
             float(r.get("amount_norm", 0)), unrec_bank_txn_date, str(r.get("source_file", "")),
             prod_type, raw_json_str, now_ts, unrec_bank_revenue)
          )

      stats = {
        "new_portal": len(new_portal),
        "new_bank": len(new_bank),
        "matched": len(matched_portal_rows),
        "unreconciled_portal": len(unrecon_portal),
        "unreconciled_bank": len(unrecon_bank),
        "total_revenue": round(total_revenue, 2),
      }

      conn.execute(
        "UPDATE recon_runs SET finished_at=?, stats_json=? WHERE id=? AND user_id=?",
        (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), json.dumps(stats), int(run_id), int(user_id))
      )
      conn.commit()

      # Export unreconciled to Excel with ALL columns (full data including gateway)
      with pd.ExcelWriter(str(out_path), engine="openpyxl") as writer:
        sheets_written = False
        if not unrecon_portal.empty:
          # Export all columns - gateway_raw is already included
          unrecon_portal.to_excel(writer, sheet_name="Portal Not in Bank", index=False)
          sheets_written = True
        if not unrecon_bank.empty:
          # Export all columns - prod_type_raw is already included
          unrecon_bank.to_excel(writer, sheet_name="Bank Not in Portal", index=False)
          sheets_written = True
        # Always ensure at least one sheet exists
        if not sheets_written:
          pd.DataFrame({"Message": ["All transactions reconciled successfully!"]}).to_excel(writer, sheet_name="Info", index=False)

    except Exception as _hnb_gmv_err:
      conn.rollback()
      return _reconciliation_error_response(_hnb_gmv_err, label="HNB IPG GMV reconciliation")
    finally:
      conn.close()

    db.set_meta(db.last_run_key(ch, bk), datetime.now().strftime("%Y-%m-%d %H:%M:%S"), user_id=user_id)

    if stats.get('new_portal', 0) == 0:
      return redirect(url_for(
        "home",
        msg=f"WARNING: No portal rows found in uploaded file(s). Check that your portal file has a Gateway column with HNB rows. Bank={stats.get('new_bank', 0)} rows loaded."
      ))

    return redirect(url_for(
      "home",
      msg=f"HNB IPG GMV reconciliation complete. Portal={stats.get('new_portal', 0)} Bank={stats.get('new_bank', 0)} Matched={stats.get('matched', 0)} Unreconciled Portal={stats.get('unreconciled_portal', 0)} Unreconciled Bank={stats.get('unreconciled_bank', 0)} Revenue={stats.get('total_revenue', 0)}"
    ))

  # -----------------------------
  # ✅ SEYLAN TEST (GMV) reconciliation — 1 portal vs many bank files
  # -----------------------------
  if ch == "ipg" and bk == "seylan_test":
    BANK_LABEL = SEYLAN_TEST_DISPLAY_NAME
    portal_cols = ["match_key", "txn_date_norm", "card_norm", "card_clean", "amount_norm", "gateway_raw", "source_file", "raw_json"]
    bank_cols = ["match_key", "txn_date_norm", "card_norm", "card_clean", "amount_norm", "source_file", "raw_json"]

    new_portal = pd.concat(seylan_test_portal_frames, ignore_index=True) if seylan_test_portal_frames else pd.DataFrame(columns=portal_cols)
    new_bank = pd.concat(seylan_test_bank_frames, ignore_index=True) if seylan_test_bank_frames else pd.DataFrame(columns=bank_cols)

    out_path = output_xlsx_path(user_id, ch, bk)
    print(f"[Seylan Test] Portal frames: {len(seylan_test_portal_frames)}, Bank frames: {len(seylan_test_bank_frames)}")
    print(f"[Seylan Test] Portal rows: {len(new_portal)}, Bank rows: {len(new_bank)}")

    conn = db.connect()
    try:
      started_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
      cur = conn.execute(
        "INSERT INTO recon_runs(user_id, channel, bank, started_at, portal_files_json, bank_files_json) VALUES(?,?,?,?,?,?)",
        (int(user_id), ch, bk, started_at, json.dumps(saved_portal_files), json.dumps(saved_bank_files))
      )
      run_id = int(cur.lastrowid)
      pt, bt = db.ensure_mode_tables(conn, ch, bk)

      now_ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
      portal_recs = new_portal.to_dict("records") if not new_portal.empty else []
      bank_recs = new_bank.to_dict("records") if not new_bank.empty else []

      # Load the previous open balance. These rows must be reconsidered whenever
      # the opposite side is uploaded on a later run.
      old_portal_rows = conn.execute(
        f"""SELECT id, run_id, match_key, mid, tid, card_raw, card_first4,
                   card_last4, amount, source_file, raw_cols, raw_json,
                   transaction_date, inserted_at
            FROM {pt} WHERE user_id=? ORDER BY id""",
        (int(user_id),)
      ).fetchall()
      old_bank_rows = conn.execute(
        f"""SELECT id, run_id, match_key, merchantid, tid, card_masked,
                   card_first4, card_last4, amount, source_file, raw_cols,
                   raw_json, transaction_date, inserted_at
            FROM {bt} WHERE user_id=? ORDER BY id""",
        (int(user_id),)
      ).fetchall()

      def _old_record(row, card_field):
        record = dict(row)
        parts = str(record.get("match_key", "") or "").split("|")
        card = str(record.get(card_field, "") or (parts[1] if len(parts) > 1 else ""))
        txn_date = str(record.get("transaction_date", "") or (parts[0] if parts else ""))
        record.update({
          "txn_date_norm": txn_date,
          "card_norm": card,
          "card_clean": "".join(ch for ch in card if ch.isdigit()),
          "amount_norm": float(record.get("amount", 0) or 0),
          "_open_id": int(record["id"]),
        })
        return record

      old_portal_recs = [_old_record(row, "card_raw") for row in old_portal_rows]
      old_bank_recs = [_old_record(row, "card_masked") for row in old_bank_rows]

      # Repair counts inflated by the earlier behavior. For identical rows
      # uploaded in several runs, retain the largest multiplicity from any one
      # upload (so real duplicate transactions within a report are preserved).
      old_portal_recs, repeated_old_portal = _consolidate_seylan_test_open_records(
        old_portal_recs
      )
      old_bank_recs, repeated_old_bank = _consolidate_seylan_test_open_records(
        old_bank_recs
      )

      # Cumulative/repeated reports often contain a row already present in the
      # open balance. Treat the upload and stored row as the same occurrence so
      # rerunning a report cannot inflate the current unresolved count.
      portal_recs, repeated_portal_rows = _dedupe_seylan_test_new_records(
        portal_recs, old_portal_recs
      )
      bank_recs, repeated_bank_rows = _dedupe_seylan_test_new_records(
        bank_recs, old_bank_recs
      )
      matched_portal_mask = [False] * len(portal_recs)
      matched_bank_mask = [False] * len(bank_recs)

      # 1) Current portal against current bank.
      current_pairs, remaining_portal_idx, remaining_bank_idx = _match_seylan_test_records(
        portal_recs, bank_recs
      )
      for pi, bi in current_pairs:
        matched_portal_mask[pi] = True
        matched_bank_mask[bi] = True

      # 2) Still-unmatched current portal against the previous open bank balance.
      remaining_portal_recs = [portal_recs[i] for i in remaining_portal_idx]
      portal_old_bank_pairs, _, remaining_old_bank_idx = _match_seylan_test_records(
        remaining_portal_recs, old_bank_recs
      )
      matched_new_portal_old_bank = []
      for local_pi, old_bi in portal_old_bank_pairs:
        pi = remaining_portal_idx[local_pi]
        matched_portal_mask[pi] = True
        matched_new_portal_old_bank.append((pi, old_bank_recs[old_bi]))

      # 3) Previous open portal balance against still-unmatched current bank.
      remaining_bank_recs = [bank_recs[i] for i in remaining_bank_idx]
      old_portal_bank_pairs, remaining_old_portal_idx, _ = _match_seylan_test_records(
        old_portal_recs, remaining_bank_recs
      )
      matched_old_portal_new_bank = []
      for old_pi, local_bi in old_portal_bank_pairs:
        bi = remaining_bank_idx[local_bi]
        matched_bank_mask[bi] = True
        matched_old_portal_new_bank.append((old_portal_recs[old_pi], bi))

      # 4) Clean up any matching portal/bank rows that both accumulated in the
      # open balance under the old behavior.
      remaining_old_portal = [old_portal_recs[i] for i in remaining_old_portal_idx]
      remaining_old_bank = [old_bank_recs[i] for i in remaining_old_bank_idx]
      old_balance_pairs, _, _ = _match_seylan_test_records(
        remaining_old_portal, remaining_old_bank
      )
      matched_old_balance = [
        (remaining_old_portal[pi], remaining_old_bank[bi])
        for pi, bi in old_balance_pairs
      ]

      matched_record_pairs = [
        (portal_recs[pi], bank_recs[bi]) for pi, bi in current_pairs
      ]
      matched_record_pairs.extend(
        (portal_recs[pi], old_bank) for pi, old_bank in matched_new_portal_old_bank
      )
      matched_record_pairs.extend(
        (old_portal, bank_recs[bi]) for old_portal, bi in matched_old_portal_new_bank
      )
      matched_record_pairs.extend(matched_old_balance)
      matched_pairs = matched_record_pairs

      def _norm_date(rec):
        _td = str(rec.get("txn_date_norm", "") or "").strip()
        return None if (not _td or _td.lower() in ("nat", "none", "null", "nan")) else _td

      # Snapshot and remove prior open rows that reconciled during this run. The
      # snapshots preserve the existing undo behavior.
      matched_old_portal = [p for p, _ in matched_old_portal_new_bank]
      matched_old_portal.extend(p for p, _ in matched_old_balance)
      matched_old_bank = [b for _, b in matched_new_portal_old_bank]
      matched_old_bank.extend(b for _, b in matched_old_balance)
      removed_old_portal = matched_old_portal + repeated_old_portal
      removed_old_bank = matched_old_bank + repeated_old_bank

      if removed_old_portal:
        conn.executemany(
          """INSERT OR REPLACE INTO recon_deleted_portal(
               run_id, user_id, channel, bank, open_table, orig_id, match_key,
               mid, tid, card_raw, card_first4, card_last4, amount, source_file,
               raw_cols, raw_json, transaction_date, inserted_at
             ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
          [(
            int(run_id), int(user_id), ch, BANK_LABEL, pt, int(r["_open_id"]),
            r.get("match_key", ""), r.get("mid", ""), r.get("tid", ""),
            r.get("card_raw", ""), r.get("card_first4", ""), r.get("card_last4", ""),
            float(r.get("amount", 0) or 0), r.get("source_file", ""),
            r.get("raw_cols", ""), r.get("raw_json", "{}"),
            r.get("transaction_date"), r.get("inserted_at")
          ) for r in removed_old_portal]
        )
        conn.executemany(
          "DELETE FROM unreconciled_portal WHERE user_id=? AND channel=? AND bank=? AND open_table=? AND match_key=? AND inserted_at=? LIMIT 1",
          [(
            int(user_id), ch, BANK_LABEL, pt, r.get("match_key", ""), r.get("inserted_at")
          ) for r in removed_old_portal]
        )
        conn.executemany(
          f"DELETE FROM {pt} WHERE user_id=? AND id=?",
          [(int(user_id), int(r["_open_id"])) for r in removed_old_portal]
        )

      if removed_old_bank:
        conn.executemany(
          """INSERT OR REPLACE INTO recon_deleted_bank(
               run_id, user_id, channel, bank, open_table, orig_id, match_key,
               merchantid, tid, card_masked, card_first4, card_last4, amount,
               source_file, raw_cols, raw_json, transaction_date, inserted_at
             ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
          [(
            int(run_id), int(user_id), ch, BANK_LABEL, bt, int(r["_open_id"]),
            r.get("match_key", ""), r.get("merchantid", ""), r.get("tid", ""),
            r.get("card_masked", ""), r.get("card_first4", ""), r.get("card_last4", ""),
            float(r.get("amount", 0) or 0), r.get("source_file", ""),
            r.get("raw_cols", ""), r.get("raw_json", "{}"),
            r.get("transaction_date"), r.get("inserted_at")
          ) for r in removed_old_bank]
        )
        conn.executemany(
          "DELETE FROM unreconciled_bank WHERE user_id=? AND channel=? AND bank=? AND open_table=? AND match_key=? AND inserted_at=? LIMIT 1",
          [(
            int(user_id), ch, BANK_LABEL, bt, r.get("match_key", ""), r.get("inserted_at")
          ) for r in removed_old_bank]
        )
        conn.executemany(
          f"DELETE FROM {bt} WHERE user_id=? AND id=?",
          [(int(user_id), int(r["_open_id"])) for r in removed_old_bank]
        )

      # ---- Reconciled (matched) inserts ----
      rp_rows, rb_rows = [], []
      for p, b in matched_pairs:
        txn_date = _norm_date(p)
        rp_rows.append((
          int(user_id), int(run_id), ch, BANK_LABEL, str(p.get("match_key", "")),
          "", "", str(p.get("card_norm", "")), "", "",
          float(p.get("amount_norm", 0) or 0), BANK_LABEL, txn_date,
          str(p.get("source_file", "")), "", str(p.get("raw_json", "{}")), now_ts, None
        ))
        rb_rows.append((
          int(user_id), int(run_id), ch, BANK_LABEL, str(b.get("match_key", "")),
          "", "", str(b.get("card_norm", "")), "", "",
          float(b.get("amount_norm", 0) or 0), txn_date, str(b.get("source_file", "")),
          "", str(b.get("raw_json", "{}")), now_ts, None
        ))
      if rp_rows:
        conn.executemany(
          """INSERT INTO reconciled_portal(
            user_id, run_id, channel, bank, match_key, mid, tid,
            card_raw, card_first4, card_last4, amount, gateway, transaction_date, source_file, raw_cols, raw_json, reconciled_at, revenue
          ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""", rp_rows
        )
      if rb_rows:
        conn.executemany(
          """INSERT INTO reconciled_bank(
            user_id, run_id, channel, bank, match_key, merchantid, tid,
            card_masked, card_first4, card_last4, amount, transaction_date, source_file, raw_cols, raw_json, reconciled_at, revenue
          ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""", rb_rows
        )

      # ---- Unreconciled portal ----
      unmatched_portal_idx = [i for i, m in enumerate(matched_portal_mask) if not m]
      unmatched_bank_idx = [i for i, m in enumerate(matched_bank_mask) if not m]

      op_open, op_glob = [], []
      for i in unmatched_portal_idx:
        r = portal_recs[i]
        raw_json_str = str(r.get("raw_json", "{}"))
        txn_date = _norm_date(r)
        op_open.append((
          int(user_id), int(run_id), str(r.get("match_key", "")),
          "", "", str(r.get("card_norm", "")), "", "",
          float(r.get("amount_norm", 0) or 0), str(r.get("source_file", "")),
          BANK_LABEL, raw_json_str, txn_date, now_ts
        ))
        op_glob.append((
          int(user_id), ch, BANK_LABEL, pt, int(run_id), str(r.get("match_key", "")),
          "", "", str(r.get("card_norm", "")), "", "",
          float(r.get("amount_norm", 0) or 0), BANK_LABEL, txn_date, str(r.get("source_file", "")),
          "", raw_json_str, now_ts
        ))
      if op_open:
        conn.executemany(
          f"""INSERT INTO {pt}(
            user_id, run_id, match_key, mid, tid,
            card_raw, card_first4, card_last4, amount, source_file, raw_cols,
            raw_json, transaction_date, inserted_at
          ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)""", op_open
        )
        conn.executemany(
          """INSERT INTO unreconciled_portal(
            user_id, channel, bank, open_table, run_id, match_key, mid, tid,
            card_raw, card_first4, card_last4, amount, gateway, transaction_date, source_file, raw_cols, raw_json, inserted_at
          ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""", op_glob
        )

      # ---- Unreconciled bank ----
      ob_open, ob_glob = [], []
      for i in unmatched_bank_idx:
        r = bank_recs[i]
        raw_json_str = str(r.get("raw_json", "{}"))
        txn_date = _norm_date(r)
        ob_open.append((
          int(user_id), int(run_id), str(r.get("match_key", "")),
          "", "", str(r.get("card_norm", "")), "", "",
          float(r.get("amount_norm", 0) or 0), str(r.get("source_file", "")),
          BANK_LABEL, raw_json_str, txn_date, now_ts
        ))
        ob_glob.append((
          int(user_id), ch, BANK_LABEL, bt, int(run_id), str(r.get("match_key", "")),
          "", "", str(r.get("card_norm", "")), "", "",
          float(r.get("amount_norm", 0) or 0), txn_date, str(r.get("source_file", "")),
          "", raw_json_str, now_ts, None
        ))
      if ob_open:
        conn.executemany(
          f"""INSERT INTO {bt}(
            user_id, run_id, match_key, merchantid, tid,
            card_masked, card_first4, card_last4, amount, source_file, raw_cols,
            raw_json, transaction_date, inserted_at
          ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)""", ob_open
        )
        conn.executemany(
          """INSERT INTO unreconciled_bank(
            user_id, channel, bank, open_table, run_id, match_key, merchantid, tid,
            card_masked, card_first4, card_last4, amount, transaction_date, source_file, raw_cols, raw_json, inserted_at, revenue
          ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""", ob_glob
        )

      current_open_portal = int(conn.execute(
        f"SELECT COUNT(*) AS c FROM {pt} WHERE user_id=?", (int(user_id),)
      ).fetchone()["c"] or 0)
      current_open_bank = int(conn.execute(
        f"SELECT COUNT(*) AS c FROM {bt} WHERE user_id=?", (int(user_id),)
      ).fetchone()["c"] or 0)

      stats = {
        "new_portal": len(new_portal),
        "new_bank": len(new_bank),
        "matched": len(matched_pairs),
        "matched_previous_portal": len(matched_old_portal),
        "matched_previous_bank": len(matched_old_bank),
        "repeated_portal_rows_ignored": repeated_portal_rows,
        "repeated_bank_rows_ignored": repeated_bank_rows,
        "historical_portal_duplicates_removed": len(repeated_old_portal),
        "historical_bank_duplicates_removed": len(repeated_old_bank),
        "unreconciled_portal": current_open_portal,
        "unreconciled_bank": current_open_bank,
      }
      conn.execute(
        "UPDATE recon_runs SET finished_at=?, stats_json=? WHERE id=? AND user_id=?",
        (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), json.dumps(stats), int(run_id), int(user_id))
      )
      conn.commit()

      # Export the complete current open balance, including still-open rows from
      # earlier runs and excluding earlier rows matched during this run.
      export_unreconciled(
        conn, str(out_path), user_id=user_id,
        open_portal_table=pt, open_bank_table=bt,
        channel=ch, bank=BANK_LABEL,
        portal_sheet_name="Portal Not in Bank",
        bank_sheet_name="Bank Not in Portal",
      )

    except Exception as _seylan_err:
      conn.rollback()
      return _reconciliation_error_response(_seylan_err, label="Seylan reconciliation")
    finally:
      conn.close()

    db.set_meta(db.last_run_key(ch, bk), datetime.now().strftime("%Y-%m-%d %H:%M:%S"), user_id=user_id)

    if stats.get("new_portal", 0) == 0 and stats.get("matched", 0) == 0:
      return redirect(url_for(
        "home",
        msg=f"WARNING: No Seylan/Google portal rows found. Check the portal Gateway column. Bank={stats.get('new_bank', 0)} rows loaded."
      ))

    return redirect(url_for(
      "home",
      msg=f"Seylan reconciliation complete. Portal={stats.get('new_portal', 0)} Bank={stats.get('new_bank', 0)} Matched={stats.get('matched', 0)} Unreconciled Portal={stats.get('unreconciled_portal', 0)} Unreconciled Bank={stats.get('unreconciled_bank', 0)}"
    ))

  # -----------------------------
  # ✅ NORMAL (DB-based) FLOW
  # -----------------------------
  portal_cols = ["match_key","mid_norm","tid_norm","card_raw","card_first4","card_last4","amount_norm","source_file","raw_cols","raw_json"]
  bank_cols   = ["match_key","mid_norm","tid_norm","card_masked","card_first4","card_last4","amount_norm","source_file","raw_cols","raw_json"]

  new_portal = pd.concat(portal_frames, ignore_index=True) if portal_frames else pd.DataFrame(columns=portal_cols)
  new_bank   = pd.concat(bank_frames, ignore_index=True) if bank_frames else pd.DataFrame(columns=bank_cols)

  out_path = output_xlsx_path(user_id, ch, bk)

  conn = db.connect()
  try:
    started_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    cur = conn.execute(
      "INSERT INTO recon_runs(user_id, channel, bank, started_at, portal_files_json, bank_files_json) VALUES(?,?,?,?,?,?)",
      (int(user_id), ch, bk, started_at, json.dumps(saved_portal_files), json.dumps(saved_bank_files))
    )
    run_id = int(cur.lastrowid)

    pt, bt = db.ensure_mode_tables(conn, ch, bk)
    stats = reconcile_and_update_db(
      conn,
      new_portal,
      new_bank,
      user_id=user_id,
      run_id=run_id,
      open_portal_table=pt,
      open_bank_table=bt,
      channel=ch,
      bank=bk,
      metric=metric,
    )
    conn.execute(
      "UPDATE recon_runs SET finished_at=?, stats_json=? WHERE id=? AND user_id=?",
      (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), json.dumps(stats), int(run_id), int(user_id))
    )
    conn.commit()
    export_unreconciled(conn, str(out_path), user_id=user_id, open_portal_table=pt, open_bank_table=bt, channel=ch, bank=bk)
  finally:
    conn.close()

  db.set_meta(db.last_run_key(ch, bk), datetime.now().strftime("%Y-%m-%d %H:%M:%S"), user_id=user_id)

  # ✅ HNB POS revenue: recalculate after HNB Daily reconcile run
  if ch == "pos" and bk == "hnb":
    try:
      _recalculate_hnb_pos_revenue(int(user_id))
    except Exception as _rev_err:
      print(f"[HNB POS revenue recalc] {_rev_err}")

  # ✅ DFCC POS revenue: recalculate after DFCC Daily reconcile run
  if ch == "pos" and bk == "dfcc":
    try:
      _recalculate_dfcc_pos_revenue(int(user_id))
    except Exception as _rev_err:
      print(f"[DFCC POS revenue recalc] {_rev_err}")

  # ✅ values for status
  portal_total = round(_safe_sum(new_portal, "amount_norm"), 2)
  bank_total   = round(_safe_sum(new_bank, "amount_norm"), 2)

  mismatch_cnt = (
    stats.get("mismatch_count")
    if isinstance(stats, dict) and ("mismatch_count" in stats)
    else (stats.get("mismatches") if isinstance(stats, dict) and ("mismatches" in stats) else None)
  )
  pnib_cnt = (
    stats.get("portal_not_in_bank_count")
    if isinstance(stats, dict) and ("portal_not_in_bank_count" in stats)
    else (stats.get("portal_not_in_bank") if isinstance(stats, dict) and ("portal_not_in_bank" in stats) else None)
  )

  msg = (
    f"Status: {str(bk).upper()} {str(ch).upper()} done. "
    f"Portal rows: {_rows_total(portal_file_rows)} (Value: {portal_total}) | "
    f"Bank rows: {_rows_total(bank_file_rows)} (Value: {bank_total}) | "
    f"Matched this run: {stats.get('matched_count') if isinstance(stats, dict) else ''}."
  )

  if mismatch_cnt is not None:
    msg += f" Mismatches: {mismatch_cnt}."
  if pnib_cnt is not None:
    msg += f" Portal not-in-bank: {pnib_cnt}."

  return redirect(url_for("home", msg=msg))

def _delete_uploaded_files(file_names):
  for name in file_names or []:
    try:
      p = UPLOAD_DIR / name
      if p.exists() and p.is_file():
        p.unlink()
    except Exception:
      pass

def _undo_run(conn, user_id: int, run_id: int, *, restore_matched_rows: bool = True) -> dict:
  rr = conn.execute(
    "SELECT portal_files_json, bank_files_json, channel, bank FROM recon_runs WHERE id=? AND user_id=? AND undone_at IS NULL",
    (int(run_id), int(user_id))
  ).fetchone()
  if not rr:
    return {"ok": False, "msg": "Nothing to undo."}

  rch = (rr["channel"] or "pos").strip().lower()
  rbk = (rr["bank"] or "dfcc").strip().lower()
  try:
    rch, rbk = db.validate_mode(rch, rbk)
  except Exception:
    rch, rbk = "pos", "dfcc"

  # ✅ HNB POS Monthly undo: mark undone + delete uploaded files (KEEP Excel outputs)
  if rch == "pos" and rbk == "hnb_monthly":
    try:
      portal_files = json.loads(rr["portal_files_json"] or "[]")
    except Exception:
      portal_files = []
    try:
      bank_files = json.loads(rr["bank_files_json"] or "[]")
    except Exception:
      bank_files = []

    conn.execute(
      "UPDATE recon_runs SET undone_at=? WHERE id=? AND user_id=?",
      (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), int(run_id), int(user_id))
    )
    _delete_uploaded_files(portal_files)
    _delete_uploaded_files(bank_files)

    # ✅ KEEP Excel files after undo so user can still download them
    # Do NOT delete output files - user may want to review them

    # clean up global reconciled / unreconciled rows that were written for this run
    conn.execute("DELETE FROM reconciled_portal   WHERE run_id=? AND user_id=?", (int(run_id), int(user_id)))
    conn.execute("DELETE FROM reconciled_bank     WHERE run_id=? AND user_id=?", (int(run_id), int(user_id)))
    conn.execute("DELETE FROM unreconciled_portal WHERE run_id=? AND user_id=?", (int(run_id), int(user_id)))
    conn.execute("DELETE FROM unreconciled_bank   WHERE run_id=? AND user_id=?", (int(run_id), int(user_id)))

    # ✅ RESTORE carried forward items that were matched in this run
    try:
      stats_data = json.loads(rr.get("stats_json") or "{}")
      cf_backup = stats_data.get("carried_forward_backup", [])
      if cf_backup:
        restored = db.restore_carried_forward_items(int(user_id), cf_backup)
    except Exception:
      restored = 0

    return {"ok": True, "msg": f"Undid HNB POS run {run_id}. Carried forward items restored. Excel files preserved."}

  # Normal DB-based undo
  pt, bt = db.ensure_mode_tables(conn, rch, rbk)

  try:
    portal_files = json.loads(rr["portal_files_json"] or "[]")
  except Exception:
    portal_files = []
  try:
    bank_files = json.loads(rr["bank_files_json"] or "[]")
  except Exception:
    bank_files = []

  del_p = 0
  del_b = 0

  if portal_files:
    ph = ",".join(["?"] * len(portal_files))
    del_p += conn.execute(
      f"DELETE FROM {pt} WHERE user_id=? AND source_file IN ({ph}) AND (run_id=? OR run_id IS NULL)",
      [int(user_id), *portal_files, int(run_id)]
    ).rowcount

  if bank_files:
    ph = ",".join(["?"] * len(bank_files))
    del_b += conn.execute(
      f"DELETE FROM {bt} WHERE user_id=? AND source_file IN ({ph}) AND (run_id=? OR run_id IS NULL)",
      [int(user_id), *bank_files, int(run_id)]
    ).rowcount

  del_p += conn.execute(
    f"DELETE FROM {pt} WHERE user_id=? AND run_id=?",
    (int(user_id), int(run_id))
  ).rowcount
  del_b += conn.execute(
    f"DELETE FROM {bt} WHERE user_id=? AND run_id=?",
    (int(user_id), int(run_id))
  ).rowcount

  # Clean up global tables for this run only
  conn.execute("DELETE FROM reconciled_portal WHERE run_id=? AND user_id=?", (int(run_id), int(user_id)))
  conn.execute("DELETE FROM reconciled_bank WHERE run_id=? AND user_id=?", (int(run_id), int(user_id)))
  conn.execute("DELETE FROM unreconciled_portal WHERE run_id=? AND user_id=?", (int(run_id), int(user_id)))
  conn.execute("DELETE FROM unreconciled_bank WHERE run_id=? AND user_id=?", (int(run_id), int(user_id)))

  restored_p = 0
  restored_b = 0
  if restore_matched_rows:
    rp = conn.execute(
      "SELECT * FROM recon_deleted_portal WHERE run_id=? AND user_id=? ORDER BY orig_id",
      (int(run_id), int(user_id))
    ).fetchall()
    rb = conn.execute(
      "SELECT * FROM recon_deleted_bank WHERE run_id=? AND user_id=? ORDER BY orig_id",
      (int(run_id), int(user_id))
    ).fetchall()

    if rp:
      buckets = {}
      for r in rp:
        t = (r["open_table"] or pt)
        buckets.setdefault(t, []).append(r)
      for t, rows in buckets.items():
        conn.executemany(
          f"""INSERT OR IGNORE INTO {t}(
               id, user_id, run_id, match_key, mid, tid, card_raw, card_first4, card_last4,
               amount, source_file, raw_cols, raw_json, transaction_date, inserted_at
             ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
          [
            (
              int(r["orig_id"]), int(user_id), None, r["match_key"], r["mid"], r["tid"], r["card_raw"],
              r["card_first4"], r["card_last4"], r["amount"], r["source_file"], r["raw_cols"], r["raw_json"], r.get("transaction_date"), r["inserted_at"]
            )
            for r in rows
          ]
        )
      restored_p = len(rp)

    if rb:
      buckets = {}
      for r in rb:
        t = (r["open_table"] or bt)
        buckets.setdefault(t, []).append(r)
      for t, rows in buckets.items():
        conn.executemany(
          f"""INSERT OR IGNORE INTO {t}(
               id, user_id, run_id, match_key, merchantid, tid, card_masked, card_first4, card_last4,
               amount, source_file, raw_cols, raw_json, transaction_date, inserted_at
             ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
          [
            (
              int(r["orig_id"]), int(user_id), None, r["match_key"], r["merchantid"], r["tid"], r["card_masked"],
              r["card_first4"], r["card_last4"], r["amount"], r["source_file"], r["raw_cols"], r["raw_json"], r.get("transaction_date"), r["inserted_at"]
            )
            for r in rows
          ]
        )
      restored_b = len(rb)

    # Re-insert restored rows back into global unreconciled tables
    if rp:
      conn.executemany(
        """INSERT INTO unreconciled_portal(user_id, channel, bank, open_table, run_id, match_key, mid, tid, card_raw,
                                           card_first4, card_last4, amount, source_file, raw_cols, raw_json, transaction_date, inserted_at, `type`)
           VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
        [
          (int(r["user_id"]), r["channel"] or rch, r["bank"] or rbk, r["open_table"] or pt, None,
           r["match_key"], r["mid"], r["tid"], r["card_raw"], r["card_first4"], r["card_last4"],
           r["amount"], r["source_file"], r["raw_cols"], r["raw_json"], r.get("transaction_date"), r["inserted_at"], "gmv")
          for r in rp
        ]
      )
    if rb:
      conn.executemany(
        """INSERT INTO unreconciled_bank(user_id, channel, bank, open_table, run_id, match_key, merchantid, tid, card_masked,
                                         card_first4, card_last4, amount, source_file, raw_cols, raw_json, transaction_date, inserted_at, `type`)
           VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
        [
          (int(r["user_id"]), r["channel"] or rch, r["bank"] or rbk, r["open_table"] or bt, None,
           r["match_key"], r["merchantid"], r["tid"], r["card_masked"], r["card_first4"], r["card_last4"],
           r["amount"], r["source_file"], r["raw_cols"], r["raw_json"], r.get("transaction_date"), r["inserted_at"], "gmv")
          for r in rb
        ]
      )

    # Clean up deletion logs now that rows have been restored
    conn.execute("DELETE FROM recon_deleted_portal WHERE run_id=? AND user_id=?", (int(run_id), int(user_id)))
    conn.execute("DELETE FROM recon_deleted_bank WHERE run_id=? AND user_id=?", (int(run_id), int(user_id)))

  conn.execute(
    "UPDATE recon_runs SET undone_at=? WHERE id=? AND user_id=?",
    (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), int(run_id), int(user_id))
  )

  _delete_uploaded_files(portal_files)
  _delete_uploaded_files(bank_files)

  return {
    "ok": True,
    "msg": (
      f"Undid run {run_id}. Deleted {del_p} portal + {del_b} bank unreconciled rows from the last uploaded file(s)."
      + (f" Restored {restored_p} portal + {restored_b} bank previously-matched rows." if restore_matched_rows else "")
    ),
  }

def _undo_revenue_only_run(conn, *, user_id: int, run_id: int, channel: str, revenue_bank_key: str):
  # 1) get run files (so we delete only those uploads)
  row = conn.execute(
    "SELECT portal_files_json, bank_files_json FROM recon_runs WHERE id=? AND user_id=?",
    (int(run_id), int(user_id))
  ).fetchone()

  portal_files = []
  bank_files = []
  if row:
    try:
      portal_files = json.loads(row["portal_files_json"] or "[]") or []
    except Exception:
      portal_files = []
    try:
      bank_files = json.loads(row["bank_files_json"] or "[]") or []
    except Exception:
      bank_files = []

  # 2) mark undone
  conn.execute(
    "UPDATE recon_runs SET undone_at=? WHERE id=? AND user_id=?",
    (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), int(run_id), int(user_id))
  )

  # 3) delete ONLY this run's revenue_daily rows
  db.delete_revenue_daily_for_run(conn, run_id=int(run_id))

  # 4) delete this run's rows from reconciled_portal (will be rebuilt from remaining runs)
  conn.execute(
    "DELETE FROM reconciled_portal WHERE run_id=? AND user_id=? AND `type`='revenue'",
    (int(run_id), int(user_id))
  )
  conn.execute(
    "DELETE FROM unreconciled_portal WHERE run_id=? AND user_id=? AND `type`='revenue'",
    (int(run_id), int(user_id))
  )

  # 5) delete uploaded files (commission uploads for this run only)
  _delete_uploaded_files(portal_files)
  _delete_uploaded_files(bank_files)

  return {"ok": True, "msg": f"Undid revenue run {run_id} (revenue only)."}


@app.post("/undo_last")
@login_required
def undo_last():
  cleanup_old_gmv_archives(days=5)
  user_id = int(session["user_id"])
  ch, bk = _get_current_mode()

  metric = _get_current_metric()

  # Seylan Test uses the display bank "Seylan - Total" in global dashboard
  # tables, so it needs a mode-specific restore/sync after undo.
  if metric == "gmv" and ch == "ipg" and bk == "seylan_test":
    conn = db.connect()
    try:
      row = conn.execute(
        "SELECT id FROM recon_runs "
        "WHERE user_id=? AND channel=? AND bank=? AND undone_at IS NULL "
        "ORDER BY id DESC LIMIT 1",
        (int(user_id), ch, bk)
      ).fetchone()
      if not row:
        return redirect(url_for("home", msg="Nothing to undo."))

      run_id = int(row["id"])
      result = _undo_run(
        conn, user_id=user_id, run_id=run_id, restore_matched_rows=True
      )
      pt, bt = db.ensure_mode_tables(conn, ch, bk)
      counts = _sync_seylan_test_unreconciled(conn, user_id, pt, bt)
      conn.commit()

      export_unreconciled(
        conn, str(output_xlsx_path(user_id, ch, bk)), user_id=user_id,
        open_portal_table=pt, open_bank_table=bt,
        channel=ch, bank=SEYLAN_TEST_DISPLAY_NAME,
        portal_sheet_name="Portal Not in Bank",
        bank_sheet_name="Bank Not in Portal",
      )
    finally:
      conn.close()

    return redirect(url_for(
      "home",
      msg=(
        f"{result.get('msg') or f'Undid Seylan run {run_id}.'} "
        f"Current open portal: {counts['open_portal']}; "
        f"current open bank: {counts['open_bank']}."
      )
    ))

  # ✅ GMV undo-last (Seylan JustPay carry-forward)
  if metric == "gmv" and ch == "ipg" and bk == "seylan_justpay":
    conn = db.connect()
    try:
      # latest active run
      r = conn.execute(
        "SELECT id FROM recon_runs "
        "WHERE user_id=? AND channel=? AND bank=? AND undone_at IS NULL "
        "ORDER BY id DESC LIMIT 1",
        (int(user_id), ch, bk)
      ).fetchone()

      if not r:
        return redirect(url_for("home", msg="Nothing to undo."))

      run_id = int(r["id"])

      # ✅ undo this run (restores DB open tables snapshot + marks undone + deletes uploaded files)
      res = _undo_run(conn, user_id=user_id, run_id=run_id, restore_matched_rows=True)
      conn.commit()

      # ✅ after undo: find the new "current" run (latest non-undone)
      rr = conn.execute(
        """
        SELECT id, COALESCE(finished_at, started_at) AS ts
        FROM recon_runs
        WHERE user_id=? AND channel=? AND bank=? AND undone_at IS NULL
        ORDER BY id DESC
        LIMIT 1
        """,
        (int(user_id), ch, bk)
      ).fetchone()

      out_path = output_xlsx_path(int(user_id), ch, bk)

      # ✅ if a previous run exists, restore its archived workbook (FULL previous reconciled file)
      if rr:
        prev_run_id = int(rr["id"])
        ts = (rr["ts"] or "")

        archive_path = APP_DIR / f"gmv_user_{int(user_id)}_{ch}_{bk}_run_{int(prev_run_id)}.xlsx"
        if archive_path.exists():
          try:
            shutil.copyfile(str(archive_path), str(out_path))
          except Exception:
            pass
        else:
          # fallback: rebuild from current DB open tables (unreconciled only)
          pt, bt = db.ensure_mode_tables(conn, ch, bk)

          p = conn.read_sql(
            f"SELECT card_raw AS ref14, amount AS calc_amount_norm, source_file, raw_cols, raw_json, inserted_at "
            f"FROM {pt} WHERE user_id=? ORDER BY inserted_at DESC",
            params=(int(user_id),)
          )
          b = conn.read_sql(
            f"SELECT card_masked AS ref14, amount AS amount_norm, source_file, raw_cols, raw_json, inserted_at "
            f"FROM {bt} WHERE user_id=? ORDER BY inserted_at DESC",
            params=(int(user_id),)
          )

          reconciled_df = pd.DataFrame(columns=["TXN_DATE","REF14","PORTAL_AMOUNT","BANK_AMOUNT","DIFFERENCE","MATCH_TYPE"])
          export_seylan_justpay_gmv_recon_report(
            reconciled_df=reconciled_df,
            unreconciled_portal_df=p,
            unreconciled_bank_df=b,
            out_path=str(out_path),
          )

        # ✅ last_run should reflect latest non-undone run
        db.set_meta(db.last_run_key(ch, bk), ts, user_id=int(user_id))

        return redirect(url_for(
          "home",
          msg=res.get("msg") or f"Undid GMV run {run_id}. Restored run {prev_run_id} output."
        ))

      # ✅ if no previous run exists, rebuild from DB open tables (or delete workbook)
      pt, bt = db.ensure_mode_tables(conn, ch, bk)

      p = conn.read_sql(
        f"SELECT card_raw AS ref14, amount AS calc_amount_norm, source_file, raw_cols, raw_json, inserted_at "
        f"FROM {pt} WHERE user_id=? ORDER BY inserted_at DESC",
        params=(int(user_id),)
      )
      b = conn.read_sql(
        f"SELECT card_masked AS ref14, amount AS amount_norm, source_file, raw_cols, raw_json, inserted_at "
        f"FROM {bt} WHERE user_id=? ORDER BY inserted_at DESC",
        params=(int(user_id),)
      )

      reconciled_df = pd.DataFrame(columns=["TXN_DATE","REF14","PORTAL_AMOUNT","BANK_AMOUNT","DIFFERENCE","MATCH_TYPE"])
      export_seylan_justpay_gmv_recon_report(
        reconciled_df=reconciled_df,
        unreconciled_portal_df=p,
        unreconciled_bank_df=b,
        out_path=str(out_path),
      )

      db.set_meta(db.last_run_key(ch, bk), "", user_id=int(user_id))

      return redirect(url_for(
        "home",
        msg=res.get("msg") or f"Undid GMV run {run_id}. No previous run to restore."
      ))

    finally:
      conn.close()

  # ✅ Revenue undo-last (HNB USD-USD) — 2-file flow
  if metric == "revenue" and ch == "ipg" and bk == "hnb_usd_usd":
    run_bk = _run_bank_for_metric(ch, bk, metric)  # "hnb_usd_usd_revenue"
    conn = db.connect()
    try:
      r = conn.execute(
        "SELECT id FROM recon_runs WHERE user_id=? AND channel=? AND bank=? AND undone_at IS NULL ORDER BY id DESC LIMIT 1",
        (int(user_id), ch, run_bk)
      ).fetchone()
      if not r:
        return redirect(url_for("home", msg="Nothing to undo."))

      run_id = int(r["id"])
      conn.execute(
        "UPDATE recon_runs SET undone_at=? WHERE id=? AND user_id=?",
        (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), run_id, int(user_id))
      )
      db.delete_revenue_daily_for_run(conn, run_id=run_id)
      conn.execute(
        "DELETE FROM reconciled_portal WHERE run_id=? AND user_id=? AND `type`='revenue'",
        (run_id, int(user_id))
      )
      conn.execute(
        "DELETE FROM unreconciled_portal WHERE run_id=? AND user_id=? AND `type`='revenue'",
        (run_id, int(user_id))
      )
      # Restore carry-forward state to before this run
      undo_hnb_ipg_usd_usd_revenue_run(conn, user_id=int(user_id), run_id=run_id)
      conn.commit()
    finally:
      conn.close()

    # rebuild combined dashboard workbook from remaining active runs
    conn2 = db.connect()
    try:
      combined_daily_df, _ = db.get_revenue_dashboard_7day(
        conn2, user_id=int(user_id), channel=ch, bank=run_bk, days=7
      )
      _save_revenue_to_portal(conn2, int(user_id), int(run_id), ch, bk, combined_daily_df)
      conn2.commit()
    finally:
      conn2.close()

    try:
      p = output_revenue_xlsx_path(user_id, ch, bk)
      if combined_daily_df is None or combined_daily_df.empty:
        if p.exists(): p.unlink()
      else:
        with pd.ExcelWriter(p, engine="openpyxl") as xw:
          combined_daily_df.to_excel(xw, index=False, sheet_name="DAILY_REVENUE")
    except Exception:
      pass

    db.set_meta(db.last_run_key(ch, run_bk), "", user_id=user_id)
    return redirect(url_for("home", msg=f"Undid HNB USD-USD revenue run {run_id}."))
  
    # ✅ Revenue undo-last (Commercial IPG) - MUST NOT touch GMV tables
  if metric == "revenue" and ch == "ipg" and bk == "commercial":
    conn = db.connect()
    try:
      run_bk = "commercial_revenue"
      r = conn.execute(
        "SELECT id FROM recon_runs WHERE user_id=? AND channel=? AND bank=? AND undone_at IS NULL ORDER BY id DESC LIMIT 1",
        (int(user_id), ch, run_bk)
      ).fetchone()
      if not r:
        return redirect(url_for("home", msg="Nothing to undo."))

      run_id = int(r["id"])
      conn.execute(
        "UPDATE recon_runs SET undone_at=? WHERE id=? AND user_id=?",
        (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), run_id, int(user_id))
      )
      db.delete_revenue_daily_for_run(conn, run_id=run_id)
      conn.execute(
        "DELETE FROM reconciled_portal WHERE run_id=? AND user_id=? AND `type`='revenue'",
        (run_id, int(user_id))
      )
      conn.execute(
        "DELETE FROM unreconciled_portal WHERE run_id=? AND user_id=? AND `type`='revenue'",
        (run_id, int(user_id))
      )
      conn.commit()
    finally:
      conn.close()

    # rebuild portal from remaining active runs' daily aggregates
    conn2 = db.connect()
    try:
      combined_daily_df, _ = db.get_revenue_dashboard_7day(
        conn2, user_id=int(user_id), channel=ch, bank="commercial_revenue", days=7
      )
      _save_revenue_to_portal(conn2, int(user_id), int(run_id), ch, bk, combined_daily_df)
      conn2.commit()
    finally:
      conn2.close()

    try:
      p = output_revenue_xlsx_path(user_id, ch, bk)
      if combined_daily_df is None or combined_daily_df.empty:
        if p.exists(): p.unlink()
      else:
        with pd.ExcelWriter(p, engine="openpyxl") as xw:
          combined_daily_df.to_excel(xw, index=False, sheet_name="DAILY_REVENUE")
    except Exception:
      pass

    db.set_meta(db.last_run_key(ch, "commercial_revenue"), "", user_id=user_id)
    return redirect(url_for("home", msg=f"Undid Commercial Revenue run {run_id} (GMV unchanged)."))

  # ✅ Revenue undo-last (Seylan JustPay) - ONLY revenue, GMV untouched
  if metric == "revenue" and ch == "ipg" and bk == "seylan_justpay":
    run_bk = _run_bank_for_metric(ch, bk, metric)  # "seylan_justpay_revenue"

    conn = db.connect()
    try:
      r = conn.execute(
        "SELECT id FROM recon_runs "
        "WHERE user_id=? AND channel=? AND bank=? AND undone_at IS NULL "
        "ORDER BY id DESC LIMIT 1",
        (int(user_id), ch, run_bk)
      ).fetchone()

      if not r:
        return redirect(url_for("home", msg="Nothing to undo (no revenue runs)."))

      run_id = int(r["id"])

      res = _undo_revenue_only_run(conn, user_id=user_id, run_id=run_id, channel=ch, revenue_bank_key=run_bk)
      conn.commit()
    finally:
      conn.close()

    # delete revenue workbook
    # ✅ rebuild revenue workbook from remaining (last 7 days, non-undone)
    conn3 = db.connect()
    try:
      run_bk2 = _run_bank_for_metric(ch, bk, metric)  # seylan_justpay_revenue
      db.prune_revenue_runs(conn3, user_id=int(user_id), channel=ch, bank=run_bk2, days=7)

      combined_daily_df, combined_total = db.get_revenue_dashboard_7day(
        conn3,
        user_id=int(user_id),
        channel=ch,
        bank=run_bk2,
        days=7,
      )
      _save_revenue_to_portal(conn3, int(user_id), int(run_id), ch, bk, combined_daily_df)
      conn3.commit()
    finally:
      conn3.close()

    out_path = output_revenue_xlsx_path(user_id, ch, bk)
    if combined_daily_df is None or combined_daily_df.empty:
      try:
        if out_path.exists():
          out_path.unlink()
      except Exception:
        pass
    else:
      with pd.ExcelWriter(out_path, engine="openpyxl") as xw:
        combined_daily_df.to_excel(xw, index=False, sheet_name="DAILY_REVENUE")


    # clear meta
    db.set_meta(db.last_run_key(ch, run_bk), "", user_id=user_id)

    return redirect(url_for("home", msg=res.get("msg") or f"Undid Seylan JustPay revenue run {run_id} (GMV unchanged)."))

  # =========================================================
  # SEYLAN MPGS REVENUE undo-last
  # Revenue is stored on GMV rows, so we clear the revenue column
  # =========================================================
  if metric == "revenue" and ch == "ipg" and bk == "seylan_mpgs_revenue":
    run_bk = "seylan_mpgs_revenue"

    conn = db.connect()
    try:
      r = conn.execute(
        "SELECT id FROM recon_runs WHERE user_id=? AND channel=? AND bank=? AND undone_at IS NULL ORDER BY id DESC LIMIT 1",
        (user_id, ch, run_bk)
      ).fetchone()

      if not r:
        return redirect(url_for("home", msg="Nothing to undo."))

      run_id = int(r["id"])

      # Mark run as undone
      conn.execute(
        "UPDATE recon_runs SET undone_at=? WHERE id=? AND user_id=?",
        (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), run_id, int(user_id))
      )

      # Clear ALL revenue from MPGS GMV rows
      conn.execute(
        """UPDATE reconciled_portal SET revenue=NULL
           WHERE user_id=? AND channel=? AND `type`='gmv'
           AND bank IN ('seylan_mpgs_288', 'seylan_mpgs_250', 'seylan_mpgs_251', 'seylan_mpgs_313', 'seylan_mpgs_326')""",
        (int(user_id), ch)
      )

      conn.commit()
    finally:
      conn.close()

    # Delete output file
    out_path = output_revenue_xlsx_path(user_id, ch, bk)
    try:
      if out_path.exists():
        out_path.unlink()
    except Exception:
      pass

    db.set_meta(db.last_run_key(ch, run_bk), "", user_id=user_id)
    return redirect(url_for("home", msg=f"Undid Seylan MPGS Revenue run {run_id}. Revenue cleared from GMV rows."))

  # =========================================================
  # HNB REVENUE undo-last
  # =========================================================
  if metric == "revenue" and ch == "ipg" and bk == "hnb_revenue":
    run_bk = "hnb_revenue"

    conn = db.connect()
    try:
      r = conn.execute(
        "SELECT id FROM recon_runs WHERE user_id=? AND channel=? AND bank=? AND undone_at IS NULL ORDER BY id DESC LIMIT 1",
        (user_id, ch, run_bk)
      ).fetchone()

      if not r:
        return redirect(url_for("home", msg="Nothing to undo."))

      run_id = int(r["id"])

      # Mark run as undone
      conn.execute(
        "UPDATE recon_runs SET undone_at=? WHERE id=? AND user_id=?",
        (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), run_id, int(user_id))
      )

      # Revenue is now stored on GMV rows — NULL it out and clean legacy type='revenue' rows
      conn.execute(
        "UPDATE reconciled_portal SET revenue=NULL WHERE user_id=? AND channel=? AND UPPER(bank) LIKE 'HNB %' AND (`type`='gmv' OR `type` IS NULL OR `type`='')",
        (int(user_id), ch)
      )
      conn.execute(
        "DELETE FROM reconciled_portal WHERE user_id=? AND channel=? AND UPPER(bank) LIKE 'HNB %' AND `type`='revenue'",
        (int(user_id), ch)
      )

      conn.commit()
    finally:
      conn.close()

    # Delete output file
    out_path = output_revenue_xlsx_path(user_id, ch, bk)
    try:
      if out_path.exists():
        out_path.unlink()
    except Exception:
      pass

    db.set_meta(db.last_run_key(ch, run_bk), "", user_id=user_id)
    return redirect(url_for("home", msg=f"Undid HNB Revenue run {run_id}."))

  # ✅ HNB POS Monthly undo-last: mark last run undone + delete its DB rows + restore carried forward
  if ch == "pos" and bk == "hnb_monthly":
    conn = db.connect()
    restored_count = 0
    try:
      r = conn.execute(
        "SELECT id, portal_files_json, bank_files_json, stats_json FROM recon_runs "
        "WHERE user_id=? AND channel=? AND bank=? AND undone_at IS NULL "
        "ORDER BY id DESC LIMIT 1",
        (int(user_id), ch, bk)
      ).fetchone()
      if not r:
        return redirect(url_for("home", msg="Nothing to undo (no HNB POS runs found)."))

      run_id = int(r["id"])
      conn.execute(
        "UPDATE recon_runs SET undone_at=? WHERE id=? AND user_id=?",
        (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), run_id, int(user_id))
      )
      conn.execute("DELETE FROM reconciled_portal   WHERE run_id=? AND user_id=?", (run_id, int(user_id)))
      conn.execute("DELETE FROM reconciled_bank     WHERE run_id=? AND user_id=?", (run_id, int(user_id)))
      conn.execute("DELETE FROM unreconciled_portal WHERE run_id=? AND user_id=?", (run_id, int(user_id)))
      conn.execute("DELETE FROM unreconciled_bank   WHERE run_id=? AND user_id=?", (run_id, int(user_id)))
      conn.commit()

      try:
        _delete_uploaded_files(json.loads(r["portal_files_json"] or "[]"))
        _delete_uploaded_files(json.loads(r["bank_files_json"] or "[]"))
      except Exception:
        pass

      # ✅ RESTORE carried forward items that were matched in this run
      try:
        stats_data = json.loads(r.get("stats_json") or "{}")
        cf_backup = stats_data.get("carried_forward_backup", [])
        if cf_backup:
          restored_count = db.restore_carried_forward_items(int(user_id), cf_backup)
      except Exception:
        pass

      # ✅ CLEAR HNB Excel files after undo
      try:
        mismatch_path = output_hnb_mismatch_path(user_id)
        not_in_bank_path = output_hnb_not_in_bank_path(user_id)
        if mismatch_path.exists():
          mismatch_path.unlink()
        if not_in_bank_path.exists():
          not_in_bank_path.unlink()
      except Exception:
        pass

    finally:
      conn.close()

    cf_msg = f" Restored {restored_count} carried forward item(s)." if restored_count > 0 else ""
    return redirect(url_for("home", msg=f"Undid HNB POS run {run_id}.{cf_msg} Excel files cleared."))

  conn = db.connect()
  try:
    r = conn.execute(
      "SELECT id FROM recon_runs WHERE user_id=? AND channel=? AND bank=? AND undone_at IS NULL ORDER BY id DESC LIMIT 1",
      (int(user_id), ch, bk)
    ).fetchone()
    if not r:
      pt, bt = db.ensure_mode_tables(conn, ch, bk)
      last_ts = conn.execute(
        f"SELECT MAX(inserted_at) AS ts FROM (SELECT inserted_at FROM {pt} WHERE user_id=? UNION ALL SELECT inserted_at FROM {bt} WHERE user_id=?) AS _sub",
        (int(user_id), int(user_id))
      ).fetchone()["ts"]
      if not last_ts:
        return redirect(url_for("home", msg="Nothing to undo."))
      del_p = conn.execute(
        f"DELETE FROM {pt} WHERE user_id=? AND inserted_at=?",
        (int(user_id), last_ts)
      ).rowcount
      del_b = conn.execute(
        f"DELETE FROM {bt}   WHERE user_id=? AND inserted_at=?",
        (int(user_id), last_ts)
      ).rowcount
      conn.commit()
      res = {"msg": f"Deleted last-upload unreconciled rows: {del_p} portal + {del_b} bank."}
    else:
      res = _undo_run(conn, user_id=user_id, run_id=int(r["id"]))
      conn.commit()
  finally:
    conn.close()

  out_path = output_xlsx_path(user_id, ch, bk)
  conn2 = db.connect()
  try:
    pt, bt = db.ensure_mode_tables(conn2, ch, bk)
    export_unreconciled(conn2, str(out_path), user_id=user_id, open_portal_table=pt, open_bank_table=bt, channel=ch, bank=bk)
  finally:
    conn2.close()

  return redirect(url_for("home", msg=res.get("msg") or "Undone."))

@app.post("/undo_today")
@login_required
def undo_today():
  cleanup_old_gmv_archives(days=5)

  user_id = int(session["user_id"])
  ch, bk = _get_current_mode()
  metric = _get_current_metric()
  today = datetime.now().strftime("%Y-%m-%d")

  # =========================================================
  # ✅ GMV undo-today (Seylan JustPay carry-forward)
  # =========================================================
  if metric == "gmv" and ch == "ipg" and bk == "seylan_justpay":
    conn = db.connect()
    try:
      runs = conn.execute(
        """
        SELECT id
        FROM recon_runs
        WHERE user_id=? AND channel=? AND bank=? AND undone_at IS NULL
          AND date(started_at) = CURDATE()
        ORDER BY id DESC
        """,
        (int(user_id), ch, bk)
      ).fetchall()

      if not runs:
        return redirect(url_for("home", msg="No GMV runs today to undo."))

      count = 0
      for rr in runs:
        _undo_run(conn, user_id=user_id, run_id=int(rr["id"]), restore_matched_rows=True)
        count += 1

      conn.commit()

      # restore latest remaining run’s archived workbook (keeps RECONCILED too)
      rr2 = conn.execute(
        """
        SELECT id, COALESCE(finished_at, started_at) AS ts
        FROM recon_runs
        WHERE user_id=? AND channel=? AND bank=? AND undone_at IS NULL
        ORDER BY id DESC
        LIMIT 1
        """,
        (int(user_id), ch, bk)
      ).fetchone()

      out_path = output_xlsx_path(int(user_id), ch, bk)

      if rr2:
        prev_run_id = int(rr2["id"])
        ts = (rr2["ts"] or "")

        archive_path = APP_DIR / f"gmv_user_{int(user_id)}_{ch}_{bk}_run_{int(prev_run_id)}.xlsx"
        if archive_path.exists():
          try:
            shutil.copyfile(str(archive_path), str(out_path))
          except Exception:
            pass
        else:
          # fallback: rebuild from DB open tables (unreconciled only)
          pt, bt = db.ensure_mode_tables(conn, ch, bk)
          p = conn.read_sql(
            f"SELECT card_raw AS ref14, amount AS calc_amount_norm, source_file, raw_cols, raw_json, inserted_at "
            f"FROM {pt} WHERE user_id=? ORDER BY inserted_at DESC",
            params=(int(user_id),)
          )
          b = conn.read_sql(
            f"SELECT card_masked AS ref14, amount AS amount_norm, source_file, raw_cols, raw_json, inserted_at "
            f"FROM {bt} WHERE user_id=? ORDER BY inserted_at DESC",
            params=(int(user_id),)
          )
          reconciled_df = pd.DataFrame(columns=["TXN_DATE","REF14","PORTAL_AMOUNT","BANK_AMOUNT","DIFFERENCE","MATCH_TYPE"])
          export_seylan_justpay_gmv_recon_report(
            reconciled_df=reconciled_df,
            unreconciled_portal_df=p,
            unreconciled_bank_df=b,
            out_path=str(out_path),
          )

        db.set_meta(db.last_run_key(ch, bk), ts, user_id=int(user_id))
        return redirect(url_for(
          "home",
          msg=f"Undid {count} GMV run(s) for today ({today}). Restored run {prev_run_id} output."
        ))

      # no runs left after undo: rebuild workbook from DB open tables (or keep empty)
      pt, bt = db.ensure_mode_tables(conn, ch, bk)
      p = conn.read_sql(
        f"SELECT card_raw AS ref14, amount AS calc_amount_norm, source_file, raw_cols, raw_json, inserted_at "
        f"FROM {pt} WHERE user_id=? ORDER BY inserted_at DESC",
        params=(int(user_id),)
      )
      b = conn.read_sql(
        f"SELECT card_masked AS ref14, amount AS amount_norm, source_file, raw_cols, raw_json, inserted_at "
        f"FROM {bt} WHERE user_id=? ORDER BY inserted_at DESC",
        params=(int(user_id),)
      )
      reconciled_df = pd.DataFrame(columns=["TXN_DATE","REF14","PORTAL_AMOUNT","BANK_AMOUNT","DIFFERENCE","MATCH_TYPE"])
      export_seylan_justpay_gmv_recon_report(
        reconciled_df=reconciled_df,
        unreconciled_portal_df=p,
        unreconciled_bank_df=b,
        out_path=str(out_path),
      )

      db.set_meta(db.last_run_key(ch, bk), "", user_id=int(user_id))
      return redirect(url_for(
        "home",
        msg=f"Undid {count} GMV run(s) for today ({today}). No previous run to restore."
      ))
    finally:
      conn.close()

  # =========================================================
  # ✅ HNB REVENUE undo-today
  # =========================================================
  if metric == "revenue" and ch == "ipg" and bk == "hnb_revenue":
    run_bk = "hnb_revenue"
    conn = db.connect()
    try:
      runs = conn.execute(
        """SELECT id FROM recon_runs
           WHERE user_id=? AND channel=? AND bank=? AND undone_at IS NULL
           AND DATE(started_at) = CURDATE()
           ORDER BY id DESC""",
        (int(user_id), ch, run_bk)
      ).fetchall()

      if not runs:
        return redirect(url_for("home", msg="No HNB Revenue runs today to undo."))

      for rr in runs:
        conn.execute(
          "UPDATE recon_runs SET undone_at=? WHERE id=? AND user_id=?",
          (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), int(rr["id"]), int(user_id))
        )

      # NULL out revenue on all HNB GMV rows and clean legacy type='revenue' rows
      conn.execute(
        "UPDATE reconciled_portal SET revenue=NULL WHERE user_id=? AND channel=? AND UPPER(bank) LIKE 'HNB %' AND (`type`='gmv' OR `type` IS NULL OR `type`='')",
        (int(user_id), ch)
      )
      conn.execute(
        "DELETE FROM reconciled_portal WHERE user_id=? AND channel=? AND UPPER(bank) LIKE 'HNB %' AND `type`='revenue'",
        (int(user_id), ch)
      )
      conn.commit()
    finally:
      conn.close()

    out_path = output_revenue_xlsx_path(user_id, ch, bk)
    try:
      if out_path.exists():
        out_path.unlink()
    except Exception:
      pass

    db.set_meta(db.last_run_key(ch, run_bk), "", user_id=user_id)
    return redirect(url_for("home", msg=f"Undid {len(runs)} HNB Revenue run(s) for today. Revenue cleared."))

  # =========================================================
  # ✅ HNB USD-USD Revenue undo-today — 2-file flow
  # =========================================================
  if metric == "revenue" and ch == "ipg" and bk == "hnb_usd_usd":
    run_bk = _run_bank_for_metric(ch, bk, metric)  # "hnb_usd_usd_revenue"
    conn = db.connect()
    try:
      runs = conn.execute(
        """
        SELECT id
        FROM recon_runs
        WHERE user_id=? AND channel=? AND bank=? AND undone_at IS NULL
          AND date(started_at) = CURDATE()
        ORDER BY id DESC
        """,
        (int(user_id), ch, run_bk)
      ).fetchall()

      if not runs:
        return redirect(url_for("home", msg=f"No HNB USD-USD revenue runs today to undo ({today})."))

      last_run_id = int(runs[-1]["id"]) if runs else 0
      for r in runs:
        run_id_i = int(r["id"])
        conn.execute(
          "UPDATE recon_runs SET undone_at=? WHERE id=? AND user_id=?",
          (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), run_id_i, int(user_id))
        )
        db.delete_revenue_daily_for_run(conn, run_id=run_id_i)
        conn.execute(
          "DELETE FROM reconciled_portal WHERE run_id=? AND user_id=? AND `type`='revenue'",
          (run_id_i, int(user_id))
        )
        conn.execute(
          "DELETE FROM unreconciled_portal WHERE run_id=? AND user_id=? AND `type`='revenue'",
          (run_id_i, int(user_id))
        )
        undo_hnb_ipg_usd_usd_revenue_run(conn, user_id=int(user_id), run_id=run_id_i)

      conn.commit()
    finally:
      conn.close()

    # rebuild combined dashboard workbook from remaining active runs
    conn2 = db.connect()
    try:
      combined_daily_df, combined_total = db.get_revenue_dashboard_7day(
        conn2, user_id=int(user_id), channel=ch, bank=run_bk, days=7
      )
      _save_revenue_to_portal(conn2, int(user_id), last_run_id, ch, bk, combined_daily_df)
      conn2.commit()
    finally:
      conn2.close()

    out_path = output_revenue_xlsx_path(user_id, ch, bk)
    if combined_daily_df.empty:
      if out_path.exists(): out_path.unlink()
    else:
      with pd.ExcelWriter(out_path, engine="openpyxl") as xw:
        combined_daily_df.to_excel(xw, index=False, sheet_name="DAILY_REVENUE")

    db.set_meta(db.last_run_key(ch, run_bk), "", user_id=user_id)
    return redirect(url_for("home", msg=f"Undid {len(runs)} HNB USD-USD revenue run(s) today ({today})."))

  # =========================================================
  # ✅ Commercial Revenue undo-today (same behavior as undo_last)
  # =========================================================
  if metric == "revenue" and ch == "ipg" and bk == "commercial":
    run_bk = "commercial_revenue"

    conn = db.connect()
    try:
      runs = conn.execute(
        """
        SELECT id
        FROM recon_runs
        WHERE user_id=? AND channel=? AND bank=? AND undone_at IS NULL
          AND date(started_at) = CURDATE()
        ORDER BY id DESC
        """,
        (int(user_id), ch, run_bk)
      ).fetchall()

      if not runs:
        return redirect(url_for("home", msg=f"No Commercial Revenue runs today to undo ({today})."))

      last_run_id = int(runs[-1]["id"]) if runs else 0
      for r in runs:
        run_id = int(r["id"])
        conn.execute(
          "UPDATE recon_runs SET undone_at=? WHERE id=? AND user_id=?",
          (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), run_id, int(user_id))
        )
        db.delete_revenue_daily_for_run(conn, run_id=run_id)
        conn.execute(
          "DELETE FROM reconciled_portal WHERE run_id=? AND user_id=? AND `type`='revenue'",
          (run_id, int(user_id))
        )
        conn.execute(
          "DELETE FROM unreconciled_portal WHERE run_id=? AND user_id=? AND `type`='revenue'",
          (run_id, int(user_id))
        )

      conn.commit()
    finally:
      conn.close()

    # rebuild portal from remaining active runs' daily aggregates
    conn2 = db.connect()
    try:
      combined_daily_df, _ = db.get_revenue_dashboard_7day(
        conn2, user_id=int(user_id), channel=ch, bank=run_bk, days=7
      )
      _save_revenue_to_portal(conn2, int(user_id), last_run_id, ch, bk, combined_daily_df)
      conn2.commit()
    finally:
      conn2.close()

    try:
      p = output_revenue_xlsx_path(user_id, ch, bk)
      if combined_daily_df is None or combined_daily_df.empty:
        if p.exists(): p.unlink()
      else:
        with pd.ExcelWriter(p, engine="openpyxl") as xw:
          combined_daily_df.to_excel(xw, index=False, sheet_name="DAILY_REVENUE")
    except Exception:
      pass

    db.set_meta(db.last_run_key(ch, run_bk), "", user_id=user_id)
    return redirect(url_for("home", msg=f"Undid {len(runs)} Commercial Revenue run(s) today ({today}) (GMV unchanged)."))

  # =========================================================
  # ✅ Seylan JustPay Revenue undo-today (revenue-only; GMV untouched)
  # =========================================================
  if metric == "revenue" and ch == "ipg" and bk == "seylan_justpay":
    run_bk = _run_bank_for_metric(ch, bk, metric)  # "seylan_justpay_revenue"

    conn = db.connect()
    try:
      runs = conn.execute(
        """
        SELECT id
        FROM recon_runs
        WHERE user_id=? AND channel=? AND bank=? AND undone_at IS NULL
          AND date(started_at) = CURDATE()
        ORDER BY id DESC
        """,
        (int(user_id), ch, run_bk)
      ).fetchall()

      if not runs:
        return redirect(url_for("home", msg=f"No Seylan JustPay REVENUE runs today to undo ({today})."))

      for rr in runs:
        _undo_revenue_only_run(conn, user_id=int(user_id), run_id=int(rr["id"]), channel=ch, revenue_bank_key=run_bk)

      conn.commit()
      count = len(runs)
    finally:
      conn.close()

    # rebuild revenue workbook from remaining (last 7 days, non-undone)
    conn3 = db.connect()
    try:
      db.prune_revenue_runs(conn3, user_id=int(user_id), channel=ch, bank=run_bk, days=7)
      combined_daily_df, combined_total = db.get_revenue_dashboard_7day(
        conn3, user_id=int(user_id), channel=ch, bank=run_bk, days=7
      )
      last_run_id = runs[-1]["id"] if runs else 0
      _save_revenue_to_portal(conn3, int(user_id), int(last_run_id), ch, bk, combined_daily_df)
      conn3.commit()
    finally:
      conn3.close()

    out_path = output_revenue_xlsx_path(user_id, ch, bk)
    if combined_daily_df is None or combined_daily_df.empty:
      try:
        if out_path.exists():
          out_path.unlink()
      except Exception:
        pass
      db.set_meta(db.last_run_key(ch, run_bk), "", user_id=int(user_id))
    else:
      with pd.ExcelWriter(out_path, engine="openpyxl") as xw:
        combined_daily_df.to_excel(xw, index=False, sheet_name="DAILY_REVENUE")
      db.set_meta(db.last_run_key(ch, run_bk), "", user_id=int(user_id))

    return redirect(url_for("home", msg=f"Undid {count} Seylan JustPay REVENUE run(s) today ({today}). GMV unchanged."))

  # =========================================================
  # SEYLAN MPGS REVENUE undo-today
  # Revenue is stored on GMV rows, so we clear the revenue column
  # =========================================================
  if metric == "revenue" and ch == "ipg" and bk == "seylan_mpgs_revenue":
    run_bk = "seylan_mpgs_revenue"

    conn = db.connect()
    try:
      runs = conn.execute(
        """
        SELECT id
        FROM recon_runs
        WHERE user_id=? AND channel=? AND bank=? AND undone_at IS NULL
          AND date(started_at) = CURDATE()
        ORDER BY id DESC
        """,
        (int(user_id), ch, run_bk)
      ).fetchall()

      if not runs:
        return redirect(url_for("home", msg=f"No Seylan MPGS Revenue runs today ({today})."))

      for r in runs:
        run_id = int(r["id"])
        conn.execute(
          "UPDATE recon_runs SET undone_at=? WHERE id=? AND user_id=?",
          (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), run_id, int(user_id))
        )

      # Clear ALL revenue from MPGS GMV rows
      conn.execute(
        """UPDATE reconciled_portal SET revenue=NULL
           WHERE user_id=? AND channel=? AND `type`='gmv'
           AND bank IN ('seylan_mpgs_288', 'seylan_mpgs_250', 'seylan_mpgs_251', 'seylan_mpgs_313', 'seylan_mpgs_326')""",
        (int(user_id), ch)
      )

      conn.commit()
      count = len(runs)
    finally:
      conn.close()

    # Delete output file
    out_path = output_revenue_xlsx_path(user_id, ch, bk)
    try:
      if out_path.exists():
        out_path.unlink()
    except Exception:
      pass

    db.set_meta(db.last_run_key(ch, run_bk), "", user_id=user_id)
    return redirect(url_for("home", msg=f"Undid {count} Seylan MPGS Revenue run(s) today ({today}). Revenue cleared from GMV rows."))

  # =========================================================
  # ✅ HNB POS Monthly undo-today: mark all today's runs undone + delete DB rows + restore carried forward
  # =========================================================
  if ch == "pos" and bk == "hnb_monthly":
    conn = db.connect()
    total_restored = 0
    try:
      runs = conn.execute(
        """SELECT id, portal_files_json, bank_files_json, stats_json FROM recon_runs
           WHERE user_id=? AND channel=? AND bank=? AND undone_at IS NULL
             AND date(started_at) = CURDATE()
           ORDER BY id DESC""",
        (int(user_id), ch, bk)
      ).fetchall()

      if not runs:
        return redirect(url_for("home", msg=f"No HNB POS runs today to undo ({today})."))

      for r in runs:
        run_id_i = int(r["id"])
        conn.execute(
          "UPDATE recon_runs SET undone_at=? WHERE id=? AND user_id=?",
          (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), run_id_i, int(user_id))
        )
        conn.execute("DELETE FROM reconciled_portal   WHERE run_id=? AND user_id=?", (run_id_i, int(user_id)))
        conn.execute("DELETE FROM reconciled_bank     WHERE run_id=? AND user_id=?", (run_id_i, int(user_id)))
        conn.execute("DELETE FROM unreconciled_portal WHERE run_id=? AND user_id=?", (run_id_i, int(user_id)))
        conn.execute("DELETE FROM unreconciled_bank   WHERE run_id=? AND user_id=?", (run_id_i, int(user_id)))
        try:
          _delete_uploaded_files(json.loads(r["portal_files_json"] or "[]"))
          _delete_uploaded_files(json.loads(r["bank_files_json"] or "[]"))
        except Exception:
          pass

      conn.commit()

      # ✅ RESTORE carried forward items for all undone runs
      for r in runs:
        try:
          stats_data = json.loads(r.get("stats_json") or "{}")
          cf_backup = stats_data.get("carried_forward_backup", [])
          if cf_backup:
            total_restored += db.restore_carried_forward_items(int(user_id), cf_backup)
        except Exception:
          pass

      # ✅ CLEAR HNB Excel files after undo
      try:
        mismatch_path = output_hnb_mismatch_path(user_id)
        not_in_bank_path = output_hnb_not_in_bank_path(user_id)
        if mismatch_path.exists():
          mismatch_path.unlink()
        if not_in_bank_path.exists():
          not_in_bank_path.unlink()
      except Exception:
        pass

    finally:
      conn.close()

    cf_msg = f" Restored {total_restored} carried forward item(s)." if total_restored > 0 else ""
    return redirect(url_for("home", msg=f"Undid {len(runs)} HNB POS run(s) today ({today}).{cf_msg} Excel files cleared."))

  # =========================================================
  # ✅ DEFAULT DB undo-today
  # =========================================================
  conn = db.connect()
  try:
    runs = conn.execute(
      """SELECT id FROM recon_runs
         WHERE user_id=? AND channel=? AND bank=? AND undone_at IS NULL
           AND date(started_at) = CURDATE()
         ORDER BY id DESC""",
      (int(user_id), ch, bk)
    ).fetchall()

    # 1) Undo each of today's runs (restores matched rows, cleans reconciled/unreconciled by run_id)
    count = 0
    for r in runs:
      _undo_run(conn, user_id=user_id, run_id=int(r["id"]))
      count += 1

    # 2) Date-based sweep: remove anything from today across all tables for this mode
    pt, bt = db.ensure_mode_tables(conn, ch, bk)
    conn.execute(f"DELETE FROM {pt} WHERE user_id=? AND date(inserted_at)=CURDATE()", (int(user_id),))
    conn.execute(f"DELETE FROM {bt} WHERE user_id=? AND date(inserted_at)=CURDATE()", (int(user_id),))
    conn.execute(
      "DELETE FROM reconciled_portal WHERE user_id=? AND channel=? AND bank=? AND date(reconciled_at)=CURDATE()",
      (int(user_id), ch, bk)
    )
    conn.execute(
      "DELETE FROM reconciled_bank WHERE user_id=? AND channel=? AND bank=? AND date(reconciled_at)=CURDATE()",
      (int(user_id), ch, bk)
    )
    conn.execute(
      "DELETE FROM unreconciled_portal WHERE user_id=? AND channel=? AND bank=? AND date(inserted_at)=CURDATE()",
      (int(user_id), ch, bk)
    )
    conn.execute(
      "DELETE FROM unreconciled_bank WHERE user_id=? AND channel=? AND bank=? AND date(inserted_at)=CURDATE()",
      (int(user_id), ch, bk)
    )

    conn.commit()
  finally:
    conn.close()

  out_path = output_xlsx_path(user_id, ch, bk)
  conn2 = db.connect()
  try:
    pt, bt = db.ensure_mode_tables(conn2, ch, bk)
    export_unreconciled(conn2, str(out_path), user_id=user_id, open_portal_table=pt, open_bank_table=bt, channel=ch, bank=bk)
  finally:
    conn2.close()

  return redirect(url_for(
    "home",
    msg=f"Undid {count} run(s) for today ({today})."
  ))


# ✅ DFCC Revenue Comparison Report Download (with date filter, separate sheets)
@app.get("/report/dfcc_revenue_download")
@login_required
def dfcc_revenue_download():
  """
  Download DFCC revenue comparison report:
  - Transaction details (MID, TID, Amount, Date, etc.)
  - WEBXPAY INCOME (actual from bank)
  - Calculated Revenue (from MDR config)
  - Difference
  - Separate sheets for Reconciled and Unreconciled
  """
  user_id = int(session["user_id"])
  date_from = request.args.get("date_from", "").strip()
  date_to = request.args.get("date_to", "").strip()
  conn = db.connect()

  try:
    # Build date filter clause
    date_filter = ""
    params = [int(user_id)]
    if date_from:
      date_filter += " AND p.transaction_date >= ?"
      params.append(date_from)
    if date_to:
      date_filter += " AND p.transaction_date <= ?"
      params.append(date_to)

    # Get all DFCC reconciled transactions with both portal and bank data
    rows = conn.execute(
      f"""SELECT
           p.id, p.mid, p.transaction_date, p.amount as portal_amount, p.revenue as calculated_revenue,
           p.raw_json as portal_raw_json,
           b.raw_json as bank_raw_json
         FROM reconciled_portal p
         LEFT JOIN reconciled_bank b ON b.user_id = p.user_id
           AND b.channel = p.channel AND b.bank = p.bank
           AND b.match_key = p.match_key
         WHERE p.user_id=? AND p.channel='pos' AND p.bank='dfcc'{date_filter}
         ORDER BY p.transaction_date, p.mid""",
      params
    ).fetchall()

    def build_row_data(row):
      portal_data = {}
      bank_data = {}
      webxpay_income = None

      if row["portal_raw_json"]:
        try:
          portal_data = json.loads(row["portal_raw_json"])
        except:
          pass

      if row["bank_raw_json"]:
        try:
          bank_data = json.loads(row["bank_raw_json"])
          webxpay_income = float(bank_data.get("WEBXPAY INCOME") or bank_data.get("WEBXPAY_INCOME") or 0)
        except:
          pass

      calculated_rev = float(row["calculated_revenue"] or 0)
      difference = round(webxpay_income - calculated_rev, 2) if webxpay_income is not None else None

      return {
        "TRANSACTION DATE": row["transaction_date"],
        "MID": row["mid"],
        "MERCHANT NAME": portal_data.get("MERCHANT NAME", ""),
        "TID": portal_data.get("TID", ""),
        "AMOUNT": row["portal_amount"],
        "CARD NUMBER": portal_data.get("CARD NUMBER", ""),
        "RRN": portal_data.get("RRN", ""),
        "MDR (%)": bank_data.get("MDR", ""),
        "DFCC MDR (%)": bank_data.get("DFCC MDR ", ""),
        "WEBXPAY INCOME (Actual)": webxpay_income,
        "CALCULATED REVENUE": calculated_rev,
        "DIFFERENCE": difference,
      }

    # Build reconciled data only (no unreconciled for DFCC revenue)
    reconciled_data = [build_row_data(row) for row in rows]

    # Create Excel file
    out_path = APP_DIR / f"dfcc_revenue_report_user_{user_id}.xlsx"

    with pd.ExcelWriter(str(out_path), engine="openpyxl") as writer:
      # DFCC Revenue sheet (reconciled only)
      if reconciled_data:
        pd.DataFrame(reconciled_data).to_excel(writer, sheet_name="DFCC_Revenue", index=False)
      else:
        pd.DataFrame({"Message": ["No reconciled transactions found"]}).to_excel(writer, sheet_name="DFCC_Revenue", index=False)

      # Summary sheet
      summary_data = {
        "Metric": [
          "Total Transactions",
          "Total WEBXPAY INCOME",
          "Total Calculated Revenue",
          "Total Difference",
          "Date From",
          "Date To",
        ],
        "Value": [
          len(reconciled_data),
          round(sum(r["WEBXPAY INCOME (Actual)"] or 0 for r in reconciled_data), 2),
          round(sum(r["CALCULATED REVENUE"] or 0 for r in reconciled_data), 2),
          round(sum(r["DIFFERENCE"] or 0 for r in reconciled_data if r["DIFFERENCE"] is not None), 2),
          date_from or "All",
          date_to or "All",
        ]
      }
      pd.DataFrame(summary_data).to_excel(writer, sheet_name="Summary", index=False)

    return send_file(out_path, as_attachment=True, download_name="DFCC_Revenue_Comparison_Report.xlsx")

  finally:
    conn.close()


# ✅ HNB POS Revenue Report Download (with date filter) - Daily and Monthly
@app.get("/report/hnb_revenue_download")
@login_required
def hnb_revenue_download():
  """
  Download HNB POS revenue report:
  - Daily: Reconciled transactions only (bank='hnb')
  - Monthly: Reconciled, Unreconciled, Mismatches sheets with revenue comparison (bank='hnb_monthly')
  """
  user_id = int(session["user_id"])
  date_from = request.args.get("date_from", "").strip()
  date_to = request.args.get("date_to", "").strip()
  report_type = request.args.get("report_type", "daily").strip().lower()

  # ✅ For Monthly mode: Use month/year picker values instead of date range
  if report_type == "monthly":
    hnb_month = request.args.get("hnb_month", "").strip()
    hnb_year = request.args.get("hnb_year", "").strip()
    if hnb_month and hnb_year:
      # Set date_from to first day of month, date_to to last day of month
      import calendar
      year_int = int(hnb_year)
      month_int = int(hnb_month)
      last_day = calendar.monthrange(year_int, month_int)[1]
      date_from = f"{hnb_year}-{hnb_month}-01"
      date_to = f"{hnb_year}-{hnb_month}-{last_day:02d}"

  # Helper to get value from portal_data with multiple possible keys
  def _get_portal_value(data: dict, keys: list) -> str:
    for k in keys:
      val = data.get(k)
      if val is not None and str(val).strip():
        return str(val).strip()
    return ""

  conn = db.connect()

  try:
    if report_type == "monthly":
      # ============================
      # HNB MONTHLY REPORT
      # ============================
      return _generate_hnb_monthly_revenue_report(conn, user_id, date_from, date_to, _get_portal_value)
    else:
      # ============================
      # HNB DAILY REPORT (existing behavior)
      # ============================
      # Build date filter clause
      date_filter = ""
      params = [int(user_id)]
      if date_from:
        date_filter += " AND p.transaction_date >= ?"
        params.append(date_from)
      if date_to:
        date_filter += " AND p.transaction_date <= ?"
        params.append(date_to)

      # Get HNB reconciled transactions with revenue
      rows = conn.execute(
        f"""SELECT
             p.id, p.mid, p.transaction_date, p.amount as portal_amount, p.revenue,
             p.raw_json as portal_raw_json
           FROM reconciled_portal p
           WHERE p.user_id=? AND p.channel='pos' AND p.bank='hnb'{date_filter}
           ORDER BY p.transaction_date, p.mid""",
        params
      ).fetchall()

      # Build report data
      report_data = []
      for row in rows:
        portal_data = {}
        if row["portal_raw_json"]:
          try:
            portal_data = json.loads(row["portal_raw_json"])
          except:
            pass

        # Look for merchant name with multiple possible column names
        merchant_name = _get_portal_value(portal_data, [
          "MERCHANT NAME", "Merchant Name", "Sub Merchant Name", "Sub-Merchant Name",
          "Merchant", "MERCHANT", "MerchantName", "SubMerchantName"
        ])

        # Look for TID with multiple possible column names
        tid = _get_portal_value(portal_data, [
          "TID", "Terminal ID", "TERMINAL ID", "Terminal_ID", "TERMINAL_ID",
          "TerminalID", "Terminal Id", "Tid"
        ])

        report_data.append({
          "TRANSACTION DATE": row["transaction_date"],
          "MID": row["mid"],
          "MERCHANT NAME": merchant_name,
          "TID": tid,
          "AMOUNT": row["portal_amount"],
          "CARD NUMBER": _get_portal_value(portal_data, ["CARD NUMBER", "Card Number", "CardNumber", "Card No", "CARD_NUMBER"]),
          "RRN": _get_portal_value(portal_data, ["RRN", "Rrn", "Reference Number", "Ref No", "REF_NO"]),
          "REVENUE": float(row["revenue"] or 0),
        })

      # Create Excel file
      out_path = APP_DIR / f"hnb_revenue_report_user_{user_id}.xlsx"

      with pd.ExcelWriter(str(out_path), engine="openpyxl") as writer:
        # HNB Revenue sheet
        if report_data:
          pd.DataFrame(report_data).to_excel(writer, sheet_name="HNB_Revenue", index=False)
        else:
          pd.DataFrame({"Message": ["No reconciled transactions found"]}).to_excel(writer, sheet_name="HNB_Revenue", index=False)

        # Summary sheet
        summary_data = {
          "Metric": [
            "Total Transactions",
            "Total Amount",
            "Total Revenue",
            "Date From",
            "Date To",
          ],
          "Value": [
            len(report_data),
            round(sum(r["AMOUNT"] or 0 for r in report_data), 2),
            round(sum(r["REVENUE"] or 0 for r in report_data), 2),
            date_from or "All",
            date_to or "All",
          ]
        }
        pd.DataFrame(summary_data).to_excel(writer, sheet_name="Summary", index=False)

      return send_file(out_path, as_attachment=True, download_name="HNB_Daily_Revenue_Report.xlsx")

  finally:
    conn.close()


def _generate_hnb_monthly_revenue_report(conn, user_id: int, date_from: str, date_to: str, _get_portal_value):
  """
  Generate HNB Monthly Revenue Report with:
  - Reconciled sheet
  - Unreconciled sheet
  - Mismatches sheet (where calculated revenue != bank revenue)
  Each row has: Calculated Revenue, Bank Revenue, Difference, Revenue Reconciled (Yes/No)
  """
  # Build date filter clauses - filter by transaction_date
  date_filter_portal = ""
  date_filter_unrec = ""
  date_filter_bank = ""
  params_portal = [int(user_id)]
  params_unrec = [int(user_id)]
  params_bank = [int(user_id)]

  if date_from and date_to:
    # Include rows where transaction_date IS NULL OR falls within the date range
    date_filter_portal += " AND (p.transaction_date IS NULL OR (DATE(p.transaction_date) >= ? AND DATE(p.transaction_date) <= ?))"
    date_filter_unrec += " AND (p.transaction_date IS NULL OR (DATE(p.transaction_date) >= ? AND DATE(p.transaction_date) <= ?))"
    date_filter_bank += " AND (b.transaction_date IS NULL OR (DATE(b.transaction_date) >= ? AND DATE(b.transaction_date) <= ?))"
    params_portal.extend([date_from, date_to])
    params_unrec.extend([date_from, date_to])
    params_bank.extend([date_from, date_to])
  elif date_from:
    date_filter_portal += " AND (p.transaction_date IS NULL OR DATE(p.transaction_date) >= ?)"
    date_filter_unrec += " AND (p.transaction_date IS NULL OR DATE(p.transaction_date) >= ?)"
    date_filter_bank += " AND (b.transaction_date IS NULL OR DATE(b.transaction_date) >= ?)"
    params_portal.append(date_from)
    params_unrec.append(date_from)
    params_bank.append(date_from)
  elif date_to:
    date_filter_portal += " AND (p.transaction_date IS NULL OR DATE(p.transaction_date) <= ?)"
    date_filter_unrec += " AND (p.transaction_date IS NULL OR DATE(p.transaction_date) <= ?)"
    date_filter_bank += " AND (b.transaction_date IS NULL OR DATE(b.transaction_date) <= ?)"
    params_portal.append(date_to)
    params_unrec.append(date_to)
    params_bank.append(date_to)

  # ============================
  # 1. RECONCILED TRANSACTIONS
  # ============================
  rec_portal_rows = conn.execute(
    f"""SELECT
         p.id, p.mid, p.transaction_date, p.amount as portal_amount, p.revenue as calculated_revenue,
         p.raw_json as portal_raw_json, p.match_key, p.reconciled_at
       FROM reconciled_portal p
       WHERE p.user_id=? AND p.channel='pos' AND p.bank='hnb_monthly'{date_filter_portal}
       ORDER BY p.reconciled_at DESC, p.mid""",
    params_portal
  ).fetchall()

  # Get matched bank data for reconciled transactions
  rec_bank_rows = conn.execute(
    f"""SELECT
         b.id, b.merchantid, b.transaction_date, b.amount as bank_amount, b.raw_json as bank_raw_json, b.match_key
       FROM reconciled_bank b
       WHERE b.user_id=? AND b.channel='pos' AND b.bank='hnb_monthly'{date_filter_bank}""",
    params_bank
  ).fetchall()

  # Build bank lookup by match_key
  bank_by_match_key = {}
  for brow in rec_bank_rows:
    mk = brow["match_key"]
    if mk:
      bank_by_match_key[mk] = brow

  reconciled_data = []
  mismatches_data = []

  for row in rec_portal_rows:
    portal_data = {}
    if row["portal_raw_json"]:
      try:
        portal_data = json.loads(row["portal_raw_json"])
      except:
        pass

    # HNB Monthly stores merchant name as MERCHANT_NAME in raw_json
    merchant_name = _get_portal_value(portal_data, [
      "MERCHANT_NAME", "MERCHANT NAME", "Merchant Name", "Sub Merchant Name", "Sub-Merchant Name",
      "Merchant", "MERCHANT", "MerchantName", "SubMerchantName"
    ])
    tid = _get_portal_value(portal_data, [
      "TID", "Terminal ID", "TERMINAL ID", "Terminal_ID", "TERMINAL_ID",
      "TerminalID", "Terminal Id", "Tid"
    ])

    calculated_rev = float(row["calculated_revenue"] or 0)

    # Find matched bank data
    bank_row = bank_by_match_key.get(row["match_key"])
    bank_amount = float(bank_row["bank_amount"] or 0) if bank_row else 0

    # For revenue comparison, use bank amount as the "actual" bank revenue
    # The bank amount is the settled amount, and calculated_rev is what we expect to earn
    # Difference = calculated_rev - 0 (since bank doesn't have a specific revenue field)
    # Actually, let's compare portal amount vs bank amount for amount mismatch
    portal_amount = float(row["portal_amount"] or 0)
    amount_diff = round(portal_amount - bank_amount, 2) if bank_row else 0

    # Revenue reconciled: if amounts match, revenue is considered reconciled
    rev_reconciled = "Yes" if abs(amount_diff) < 0.01 else "No"

    # Use transaction_date if available, otherwise fall back to reconciled_at
    txn_date = row.get("transaction_date") or ""
    if txn_date and str(txn_date).strip():
      display_date = str(txn_date).strip()[:10]
    else:
      display_date = str(row.get("reconciled_at", ""))[:10] if row.get("reconciled_at") else ""

    record = {
      "TRANSACTION DATE": display_date,
      "MID": row["mid"],
      "MERCHANT NAME": merchant_name,
      "TID": tid,
      "PORTAL AMOUNT": portal_amount,
      "BANK AMOUNT": bank_amount if bank_row else "",
      "AMOUNT DIFFERENCE": amount_diff if bank_row else "",
      "CALCULATED REVENUE": calculated_rev,
      "REVENUE RECONCILED": rev_reconciled,
    }

    reconciled_data.append(record)

    # Track mismatches (where amounts don't match)
    if bank_row and abs(amount_diff) >= 0.01:
      mismatches_data.append(record)

  # ============================
  # 2. UNRECONCILED TRANSACTIONS
  # ============================
  unrec_rows = conn.execute(
    f"""SELECT
         p.id, p.mid, p.transaction_date, p.amount as portal_amount, p.revenue as calculated_revenue,
         p.raw_json as portal_raw_json, p.inserted_at
       FROM unreconciled_portal p
       WHERE p.user_id=? AND p.channel='pos' AND p.bank='hnb_monthly'{date_filter_unrec}
       ORDER BY p.inserted_at DESC, p.mid""",
    params_unrec
  ).fetchall()

  unreconciled_data = []
  for row in unrec_rows:
    portal_data = {}
    if row["portal_raw_json"]:
      try:
        portal_data = json.loads(row["portal_raw_json"])
      except:
        pass

    # HNB Monthly stores merchant name as MERCHANT_NAME in raw_json
    merchant_name = _get_portal_value(portal_data, [
      "MERCHANT_NAME", "MERCHANT NAME", "Merchant Name", "Sub Merchant Name", "Sub-Merchant Name",
      "Merchant", "MERCHANT", "MerchantName", "SubMerchantName"
    ])
    tid = _get_portal_value(portal_data, [
      "TID", "Terminal ID", "TERMINAL ID", "Terminal_ID", "TERMINAL_ID",
      "TerminalID", "Terminal Id", "Tid"
    ])

    calculated_rev = float(row["calculated_revenue"] or 0)

    # Use transaction_date if available, otherwise fall back to inserted_at
    txn_date = row.get("transaction_date") or ""
    if txn_date and str(txn_date).strip():
      display_date = str(txn_date).strip()[:10]
    else:
      display_date = str(row.get("inserted_at", ""))[:10] if row.get("inserted_at") else ""

    unreconciled_data.append({
      "TRANSACTION DATE": display_date,
      "MID": row["mid"],
      "MERCHANT NAME": merchant_name,
      "TID": tid,
      "PORTAL AMOUNT": float(row["portal_amount"] or 0),
      "BANK AMOUNT": "",
      "AMOUNT DIFFERENCE": "",
      "CALCULATED REVENUE": calculated_rev,
      "REVENUE RECONCILED": "No (Unreconciled)",
    })

  # ============================
  # CREATE EXCEL FILE
  # ============================
  out_path = APP_DIR / f"hnb_monthly_revenue_report_user_{user_id}.xlsx"

  with pd.ExcelWriter(str(out_path), engine="openpyxl") as writer:
    # Reconciled sheet
    if reconciled_data:
      pd.DataFrame(reconciled_data).to_excel(writer, sheet_name="Reconciled", index=False)
    else:
      pd.DataFrame({"Message": ["No reconciled transactions found"]}).to_excel(writer, sheet_name="Reconciled", index=False)

    # Unreconciled sheet
    if unreconciled_data:
      pd.DataFrame(unreconciled_data).to_excel(writer, sheet_name="Unreconciled", index=False)
    else:
      pd.DataFrame({"Message": ["No unreconciled transactions found"]}).to_excel(writer, sheet_name="Unreconciled", index=False)

    # Mismatches sheet
    if mismatches_data:
      pd.DataFrame(mismatches_data).to_excel(writer, sheet_name="Mismatches", index=False)
    else:
      pd.DataFrame({"Message": ["No mismatches found"]}).to_excel(writer, sheet_name="Mismatches", index=False)

    # Summary sheet
    total_rec_amount = sum(r["PORTAL AMOUNT"] or 0 for r in reconciled_data)
    total_rec_rev = sum(r["CALCULATED REVENUE"] or 0 for r in reconciled_data)
    total_unrec_amount = sum(r["PORTAL AMOUNT"] or 0 for r in unreconciled_data)
    total_unrec_rev = sum(r["CALCULATED REVENUE"] or 0 for r in unreconciled_data)
    total_mismatch_amount = sum(r["PORTAL AMOUNT"] or 0 for r in mismatches_data)
    rev_reconciled_count = sum(1 for r in reconciled_data if r["REVENUE RECONCILED"] == "Yes")

    summary_data = {
      "Metric": [
        "Reconciled Transactions",
        "Reconciled Amount",
        "Reconciled Calculated Revenue",
        "Revenue Reconciled Count",
        "",
        "Unreconciled Transactions",
        "Unreconciled Amount",
        "Unreconciled Calculated Revenue",
        "",
        "Mismatch Transactions",
        "Mismatch Amount",
        "",
        "Date From",
        "Date To",
      ],
      "Value": [
        len(reconciled_data),
        round(total_rec_amount, 2),
        round(total_rec_rev, 2),
        rev_reconciled_count,
        "",
        len(unreconciled_data),
        round(total_unrec_amount, 2),
        round(total_unrec_rev, 2),
        "",
        len(mismatches_data),
        round(total_mismatch_amount, 2),
        "",
        date_from or "All",
        date_to or "All",
      ]
    }
    pd.DataFrame(summary_data).to_excel(writer, sheet_name="Summary", index=False)

  return send_file(out_path, as_attachment=True, download_name="HNB_Monthly_Revenue_Report.xlsx")


# ✅ NEW: HNB POS downloads (2 files)
@app.get("/download_hnb_mismatch")
@login_required
def download_hnb_mismatch():
  user_id = int(session["user_id"])
  p = output_hnb_mismatch_path(user_id)
  if not p.exists():
    return redirect(url_for("home", msg="No HNB mismatch file yet. Run reconciliation first."))
  return send_file(p, as_attachment=True, download_name="HNB_POS_AMOUNT_MISMATCH.xlsx")

@app.get("/download_hnb_not_in_bank")
@login_required
def download_hnb_not_in_bank():
  user_id = int(session["user_id"])
  p = output_hnb_not_in_bank_path(user_id)
  if not p.exists():
    return redirect(url_for("home", msg="No HNB not-in-bank file yet. Run reconciliation first."))
  return send_file(p, as_attachment=True, download_name="HNB_POS_NOT_IN_BANK.xlsx")

@app.get("/download")
@login_required
def download():
  user_id = int(session["user_id"])
  ch, bk = _get_current_mode()
  metric = _get_current_metric()

  # For HNB Monthly, use the two dedicated endpoints
  if ch == "pos" and bk == "hnb_monthly":
    return redirect(url_for("home", msg="HNB (Monthly) has 2 downloads: Mismatch + Not-in-Bank."))

  # ✅ Revenue output
  if metric == "revenue" and ch == "ipg" and bk in ("hnb_usd_usd", "commercial", "seylan_justpay", "seylan_mpgs_revenue", "hnb_revenue"):
    out_path = output_revenue_xlsx_path(user_id, ch, bk)
    if not out_path.exists():
      return redirect(url_for("home", msg="No revenue output yet. Please run revenue reconciliation first."))
    return send_file(out_path, as_attachment=True, download_name=f"revenue_{ch}_{bk}.xlsx")

  # ✅ GMV (Seylan JustPay) already generates a final workbook with RECONCILED + unreconciled sheets.
  #    DO NOT overwrite it using export_unreconciled().
  if metric == "gmv" and ch == "ipg" and bk == "seylan_justpay":
    out_path = output_xlsx_path(user_id, ch, bk)
    if not out_path.exists():
      return redirect(url_for("home", msg="No GMV output yet. Please run GMV reconciliation first."))
    return send_file(out_path, as_attachment=True, download_name=f"gmv_{ch}_{bk}.xlsx")

  # ✅ HNB IPG GMV already generates the Excel during reconciliation - just serve it
  if metric == "gmv" and ch == "ipg" and bk == "hnb_ipg_gmv":
    out_path = output_xlsx_path(user_id, ch, bk)
    if not out_path.exists():
      return redirect(url_for("home", msg="No output yet. Please run HNB IPG GMV reconciliation first."))
    return send_file(out_path, as_attachment=True, download_name=f"unreconciled_{ch}_{bk}.xlsx")

  # ✅ Seylan Test already generates the Excel during reconciliation - just serve it
  if metric == "gmv" and ch == "ipg" and bk == "seylan_test":
    out_path = output_xlsx_path(user_id, ch, bk)
    if not out_path.exists():
      return redirect(url_for("home", msg="No output yet. Please run Seylan reconciliation first."))
    return send_file(out_path, as_attachment=True, download_name=f"unreconciled_{ch}_{bk}.xlsx")

  out_path = output_xlsx_path(user_id, ch, bk)

  conn = db.connect()
  try:
    pt, bt = db.ensure_mode_tables(conn, ch, bk)
    export_unreconciled(conn, str(out_path), user_id=user_id, open_portal_table=pt, open_bank_table=bt, channel=ch, bank=bk)
  finally:
    conn.close()

  if not out_path.exists():
    return redirect(url_for("home", msg="No output yet. Please run reconciliation first."))
  return send_file(out_path, as_attachment=True, download_name=f"unreconciled_{ch}_{bk}.xlsx")

@app.post("/upload_hnb_mdr")
@login_required
def upload_hnb_mdr():
  """
  Upload an MDR config file (Excel/CSV) containing MID, MDR%, and Bank Cost columns.
  Handles BOTH HNB and DFCC rows from the same file.
  Saves rows to mdr_config with bank column ('hnb' or 'dfcc'), then recalculates all revenue.
  """
  user_id = int(session["user_id"])
  f = request.files.get("mdr_file")
  if not f or not f.filename:
    return redirect(url_for("home", msg="No MDR file selected."))

  # Get effective_from date (when the new rates should apply)
  effective_from = request.form.get("effective_from", "").strip()
  if not effective_from:
    effective_from = None  # Will default to uploaded_at date in calculation

  fname = secure_filename(f.filename)
  save_path = UPLOAD_DIR / fname
  f.save(str(save_path))

  try:
    df = read_excel_any(str(save_path))
  except Exception as e:
    return redirect(url_for("home", msg=f"Failed to read MDR file: {e}"))
  finally:
    try:
      save_path.unlink()
    except Exception:
      pass

  if df is None or df.empty:
    return redirect(url_for("home", msg="MDR file is empty."))

  # ✅ Skip rows before column names - find the header row
  header_keywords = ["bank", "mid", "mdr rate", "cost rate", "mdr_rate", "cost_rate"]
  header_row_idx = None
  for idx, row in df.iterrows():
    row_vals = [str(v).strip().lower() for v in row.values if pd.notna(v)]
    if any(kw in row_vals for kw in header_keywords):
      header_row_idx = idx
      break

  if header_row_idx is not None and header_row_idx > 0:
    # Re-read with correct header
    try:
      df = read_excel_any(str(save_path), header=header_row_idx)
    except:
      pass

  # Detect required columns by exact name (case-insensitive lookup)
  col_map = {str(c).strip().upper(): c for c in df.columns}
  bank_col = col_map.get("BANK")
  mid_col  = col_map.get("MID")
  mdr_col  = col_map.get("MDR RATE") or col_map.get("MDR_RATE")
  cost_col = col_map.get("COST RATE") or col_map.get("COST_RATE")

  if not bank_col or not mid_col or not mdr_col or not cost_col:
    missing = []
    if not bank_col:  missing.append("Bank")
    if not mid_col:   missing.append("MID")
    if not mdr_col:   missing.append("MDR Rate")
    if not cost_col:  missing.append("Cost Rate")
    return redirect(url_for("home", msg=f"MDR file missing columns: {', '.join(missing)}. Need Bank, MID, MDR Rate, Cost Rate."))

  uploaded_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
  hnb_rows = []
  dfcc_rows = []

  for _, row in df.iterrows():
    # Skip NaN bank values
    if pd.isna(row[bank_col]):
      continue
    bank_val = str(row[bank_col]).strip().upper()

    # Skip header rows (where Bank column contains "BANK")
    if bank_val == "BANK":
      continue

    # Skip NaN MID values
    if pd.isna(row[mid_col]):
      continue
    mid_val = str(row[mid_col]).strip()
    if not mid_val or mid_val.lower() == "nan" or mid_val.lower() == "mid":
      continue

    mdr_val  = row[mdr_col]
    cost_val = row[cost_col]
    try:
      mdr_f  = float(mdr_val)
      cost_f = float(cost_val)
      if math.isnan(mdr_f) or math.isnan(cost_f):
        continue
    except Exception:
      continue

    # ✅ Filter by bank - HNB or DFCC (includes effective_from date)
    if bank_val == "HNB":
      hnb_rows.append((int(user_id), mid_val, mdr_f, cost_f, "hnb", effective_from, uploaded_at, fname))
    elif bank_val == "DFCC":
      dfcc_rows.append((int(user_id), mid_val, mdr_f, cost_f, "dfcc", effective_from, uploaded_at, fname))

  if not hnb_rows and not dfcc_rows:
    return redirect(url_for("home", msg="MDR file had no HNB or DFCC rows (need Bank=HNB or DFCC, MID, MDR Rate, Cost Rate)."))

  conn = db.connect()
  try:
    # Insert HNB rows to mdr_config with bank='hnb'
    if hnb_rows:
      conn.executemany(
        "INSERT INTO mdr_config (user_id, mid, mdr_pct, bank_cost, bank, effective_from, uploaded_at, source_file) "
        "VALUES (?,?,?,?,?,?,?,?)",
        hnb_rows
      )
    # Insert DFCC rows to mdr_config with bank='dfcc'
    if dfcc_rows:
      conn.executemany(
        "INSERT INTO mdr_config (user_id, mid, mdr_pct, bank_cost, bank, effective_from, uploaded_at, source_file) "
        "VALUES (?,?,?,?,?,?,?,?)",
        dfcc_rows
      )
    conn.commit()
  finally:
    conn.close()

  # Recalculate revenue for both banks (HNB Daily, HNB Monthly, DFCC)
  if hnb_rows:
    _recalculate_hnb_pos_revenue(user_id)
    _recalculate_hnb_monthly_pos_revenue(user_id)
  if dfcc_rows:
    _recalculate_dfcc_pos_revenue(user_id)

  msg_parts = []
  if hnb_rows:
    msg_parts.append(f"HNB: {len(hnb_rows)} MIDs")
  if dfcc_rows:
    msg_parts.append(f"DFCC: {len(dfcc_rows)} MIDs")
  eff_msg = f" Effective from: {effective_from}." if effective_from else ""
  return redirect(url_for("home", msg=f"MDR config uploaded ({', '.join(msg_parts)}).{eff_msg} Revenue recalculated."))


@app.post("/undo_hnb_mdr_last")
@login_required
def undo_hnb_mdr_last():
  """Delete the most recent MDR upload batch for this user (HNB and DFCC) and recalculate revenue."""
  user_id = int(session["user_id"])
  conn = db.connect()
  hnb_deleted = False
  dfcc_deleted = False
  msg_parts = []

  try:
    # Delete last HNB MDR config
    last_hnb = conn.execute(
      "SELECT uploaded_at FROM mdr_config WHERE user_id=? AND bank='hnb' ORDER BY uploaded_at DESC LIMIT 1",
      (user_id,)
    ).fetchone()
    if last_hnb:
      conn.execute(
        "DELETE FROM mdr_config WHERE user_id=? AND bank='hnb' AND uploaded_at=?",
        (user_id, last_hnb["uploaded_at"])
      )
      hnb_deleted = True
      msg_parts.append(f"HNB ({last_hnb['uploaded_at']})")

    # Delete last DFCC MDR config
    last_dfcc = conn.execute(
      "SELECT uploaded_at FROM mdr_config WHERE user_id=? AND bank='dfcc' ORDER BY uploaded_at DESC LIMIT 1",
      (user_id,)
    ).fetchone()
    if last_dfcc:
      conn.execute(
        "DELETE FROM mdr_config WHERE user_id=? AND bank='dfcc' AND uploaded_at=?",
        (user_id, last_dfcc["uploaded_at"])
      )
      dfcc_deleted = True
      msg_parts.append(f"DFCC ({last_dfcc['uploaded_at']})")

    conn.commit()
  finally:
    conn.close()

  if not hnb_deleted and not dfcc_deleted:
    return redirect(url_for("home", msg="No MDR config to undo."))

  # Clear revenue from portal tables and recalculate
  conn2 = db.connect()
  try:
    if hnb_deleted:
      # Clear HNB revenue from portal tables
      conn2.execute(
        "UPDATE reconciled_portal SET revenue=NULL WHERE user_id=? AND channel='pos' AND bank='hnb'",
        (user_id,)
      )
      conn2.execute(
        "UPDATE unreconciled_portal SET revenue=NULL WHERE user_id=? AND channel='pos' AND bank='hnb'",
        (user_id,)
      )
    if dfcc_deleted:
      # Clear DFCC revenue from portal tables
      conn2.execute(
        "UPDATE reconciled_portal SET revenue=NULL WHERE user_id=? AND channel='pos' AND bank='dfcc'",
        (user_id,)
      )
      conn2.execute(
        "UPDATE unreconciled_portal SET revenue=NULL WHERE user_id=? AND channel='pos' AND bank='dfcc'",
        (user_id,)
      )
    conn2.commit()
  finally:
    conn2.close()

  # Recalculate revenue with remaining MDR configs (if any)
  if hnb_deleted:
    _recalculate_hnb_pos_revenue(user_id)
    _recalculate_hnb_monthly_pos_revenue(user_id)
  if dfcc_deleted:
    _recalculate_dfcc_pos_revenue(user_id)

  return redirect(url_for("home", msg=f"Undone MDR: {', '.join(msg_parts)}. Revenue cleared and recalculated."))


@app.post("/undo_hnb_mdr_today")
@login_required
def undo_hnb_mdr_today():
  """Delete all MDR uploads made today for this user (HNB and DFCC) and recalculate revenue."""
  user_id = int(session["user_id"])
  today = datetime.now().strftime("%Y-%m-%d")
  conn = db.connect()
  hnb_deleted = 0
  dfcc_deleted = 0

  try:
    # Delete today's HNB MDR config
    result = conn.execute(
      "DELETE FROM mdr_config WHERE user_id=? AND bank='hnb' AND DATE(uploaded_at)=?",
      (user_id, today)
    )
    hnb_deleted = result.rowcount if hasattr(result, "rowcount") else 0

    # Delete today's DFCC MDR config
    result = conn.execute(
      "DELETE FROM mdr_config WHERE user_id=? AND bank='dfcc' AND DATE(uploaded_at)=?",
      (user_id, today)
    )
    dfcc_deleted = result.rowcount if hasattr(result, "rowcount") else 0

    conn.commit()
  finally:
    conn.close()

  if hnb_deleted == 0 and dfcc_deleted == 0:
    return redirect(url_for("home", msg="No MDR uploads today to undo."))

  # Clear revenue from portal tables and recalculate
  conn2 = db.connect()
  try:
    if hnb_deleted > 0:
      # Clear HNB revenue from portal tables
      conn2.execute(
        "UPDATE reconciled_portal SET revenue=NULL WHERE user_id=? AND channel='pos' AND bank='hnb'",
        (user_id,)
      )
      conn2.execute(
        "UPDATE unreconciled_portal SET revenue=NULL WHERE user_id=? AND channel='pos' AND bank='hnb'",
        (user_id,)
      )
    if dfcc_deleted > 0:
      # Clear DFCC revenue from portal tables
      conn2.execute(
        "UPDATE reconciled_portal SET revenue=NULL WHERE user_id=? AND channel='pos' AND bank='dfcc'",
        (user_id,)
      )
      conn2.execute(
        "UPDATE unreconciled_portal SET revenue=NULL WHERE user_id=? AND channel='pos' AND bank='dfcc'",
        (user_id,)
      )
    conn2.commit()
  finally:
    conn2.close()

  # Recalculate revenue with remaining MDR configs (if any)
  if hnb_deleted > 0:
    _recalculate_hnb_pos_revenue(user_id)
    _recalculate_hnb_monthly_pos_revenue(user_id)
  if dfcc_deleted > 0:
    _recalculate_dfcc_pos_revenue(user_id)

  msg_parts = []
  if hnb_deleted > 0:
    msg_parts.append(f"HNB: {hnb_deleted}")
  if dfcc_deleted > 0:
    msg_parts.append(f"DFCC: {dfcc_deleted}")
  return redirect(url_for("home", msg=f"Undone MDR rows today ({', '.join(msg_parts)}). Revenue recalculated."))


def _fmt(n):
  """Format numbers with commas."""
  try:
    if isinstance(n, float):
      return f"{n:,.2f}"
    return f"{int(n):,}"
  except Exception:
    return str(n)


# ---------------------------------------------------------------------------
# ✅ Report page — filter + download reconciled/unreconciled transactions
# ---------------------------------------------------------------------------

REPORT_BANK_LABELS = {
  "dfcc": "DFCC",
  "hnb": "HNB (Daily)",
  "hnb_monthly": "HNB (Monthly)",
  "hnb_ipg_gmv": "HNB",  # Combined mode - gateway type shown in data
  "seylan_test": SEYLAN_UI_NAME,
  "commercial": "Commercial Bank",
  "ntb": "NTB",
  "seylan_justpay": "Seylan • JustPay",
  "sampath": SAMPATH_DISPLAY_NAME,
  "hnb_usd_usd": "HNB USD-USD",
  "seylan_mpgs_revenue": "Seylan",
  "hnb_revenue": "HNB",
}

REPORT_REVENUE_ONLY_BANKS = {"hnb_usd_usd", "seylan_mpgs_revenue", "hnb_revenue"}
REPORT_BOTH_BANKS = {"commercial", "seylan_justpay"}


def _build_report_bank_list():
  banks = []
  for bk in sorted(db.ALLOWED_BANKS):
    in_pos = bk in db.POS_BANKS
    in_ipg = bk in db.IPG_BANKS
    if in_pos and in_ipg:
      ch = "both"
    elif in_pos:
      ch = "pos"
    elif in_ipg:
      ch = "ipg"
    else:
      ch = "both"
    if bk in REPORT_REVENUE_ONLY_BANKS:
      sup_gmv, sup_rev = False, True
    elif bk in REPORT_BOTH_BANKS:
      sup_gmv, sup_rev = True, True
    else:
      sup_gmv, sup_rev = True, False
    banks.append({
      "value": bk,
      "label": REPORT_BANK_LABELS.get(bk, bk.upper().replace("_", " ")),
      "channel": ch,
      "supports_gmv": sup_gmv,
      "supports_revenue": sup_rev,
    })
  return banks


@app.get("/report")
@login_required
def report():
  user_id = int(session["user_id"])

  channel_filter = request.args.get("channel", "").strip().lower()
  type_filter    = request.args.get("type", "").strip().lower()
  bank_filter    = request.args.get("bank", "").strip().lower()
  status_filter  = request.args.get("status", "unreconciled").strip().lower()
  date_from      = request.args.get("date_from", "").strip()
  date_to        = request.args.get("date_to", "").strip()

  # Default to last 30 days
  if not date_from and not date_to:
    date_to   = datetime.now().strftime("%Y-%m-%d")
    date_from = (datetime.now() - timedelta(days=30)).strftime("%Y-%m-%d")
  elif not date_from:
    date_from = (datetime.strptime(date_to, "%Y-%m-%d") - timedelta(days=30)).strftime("%Y-%m-%d")
  elif not date_to:
    date_to = datetime.now().strftime("%Y-%m-%d")

  available_banks = _build_report_bank_list()

  # Build count preview
  portal_count = 0
  bank_count   = 0
  portal_value = 0.0
  bank_value   = 0.0

  if status_filter == "reconciled":
    portal_table = "reconciled_portal"
    bank_table   = "reconciled_bank"
    date_col     = "reconciled_at"
  else:
    portal_table = "unreconciled_portal"
    bank_table   = "unreconciled_bank"
    date_col     = "inserted_at"

  def _where(extra=""):
    parts = [f"user_id={int(user_id)}"]
    if channel_filter:
      parts.append(f"channel='{channel_filter}'")
    if bank_filter:
      if bank_filter in ("hnb_ipg_gmv", "hnb_revenue"):
        parts.append("UPPER(bank) LIKE 'HNB %'")
        if not channel_filter:
          parts.append("channel='ipg'")
        if bank_filter == "hnb_ipg_gmv" and not type_filter:
          parts.append("(`type`='gmv' OR `type` IS NULL OR `type`='')")
        elif bank_filter == "hnb_revenue" and not type_filter:
          parts.append("(`type`='gmv' OR `type` IS NULL OR `type`='')")
          parts.append("revenue IS NOT NULL")
      elif bank_filter == "seylan_test":
        parts.append(_seylan_test_bank_sql())
        if not channel_filter:
          parts.append("channel='ipg'")
      else:
        parts.append(f"bank='{bank_filter}'")
    if type_filter:
      parts.append(f"`type`='{type_filter}'")
    if date_from and date_to:
      parts.append(f"DATE({date_col}) BETWEEN '{date_from}' AND '{date_to}'")
    return " AND ".join(parts)

  conn = db.connect()
  try:
    w = _where()
    r = conn.execute(f"SELECT COUNT(*) as cnt, COALESCE(SUM(amount),0) as tot FROM {portal_table} WHERE {w}").fetchone()
    if r:
      portal_count = r["cnt"]
      portal_value = float(r["tot"])
    r = conn.execute(f"SELECT COUNT(*) as cnt, COALESCE(SUM(amount),0) as tot FROM {bank_table} WHERE {w}").fetchone()
    if r:
      bank_count = r["cnt"]
      bank_value = float(r["tot"])
  finally:
    conn.close()

  filters = {
    "channel": channel_filter,
    "type": type_filter,
    "bank": bank_filter,
    "status": status_filter,
    "date_from": date_from,
    "date_to": date_to,
  }

  return render_template(
    "report.html",
    filters=filters,
    available_banks=available_banks,
    portal_count=portal_count,
    bank_count=bank_count,
    portal_value=portal_value,
    bank_value=bank_value,
  )


@app.get("/report/download")
@login_required
def report_download():
  user_id = int(session["user_id"])

  channel_filter = request.args.get("channel", "").strip().lower()
  type_filter    = request.args.get("type", "").strip().lower()
  bank_filter    = request.args.get("bank", "").strip().lower()
  status_filter  = request.args.get("status", "unreconciled").strip().lower()
  date_from      = request.args.get("date_from", "").strip()
  date_to        = request.args.get("date_to", "").strip()

  out_name = f"report_{status_filter}"
  if channel_filter:
    out_name += f"_{channel_filter}"
  if bank_filter:
    out_name += f"_{bank_filter}"
  if type_filter:
    out_name += f"_{type_filter}"
  if date_from:
    out_name += f"_{date_from}"
  if date_to:
    out_name += f"_to_{date_to}"
  out_name += ".xlsx"

  out_path = UPLOAD_DIR / out_name

  conn = db.connect()
  try:
    export_report(
      conn, str(out_path), user_id,
      channel=channel_filter,
      bank=bank_filter,
      type_filter=type_filter,
      status=status_filter,
      date_from=date_from,
      date_to=date_to,
    )
  finally:
    conn.close()

  if not out_path.exists():
    return redirect(url_for("report"))

  return send_file(str(out_path), as_attachment=True, download_name=out_name)


if __name__ == "__main__":
  app.run(host="0.0.0.0", port=5000, debug=True)
