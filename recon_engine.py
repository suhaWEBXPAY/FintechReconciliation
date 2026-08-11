import re
import json
from datetime import datetime, date
import pandas as pd
import numpy as np
from typing import Tuple, Dict, List, Optional
from rapidfuzz import fuzz

from datetime import timedelta
from typing import Optional



from openpyxl.styles import PatternFill



"""
Reconciliation engine

- DFCC POS (transaction-level) logic remains unchanged.
- Adds HNB POS (summary-level) reconciliation per your requirement:
    Portal: MID + Merchant Name (fuzzy @40%) => sum Amount (ignore void-sale)
    Bank:   Domestic + Foreign combined, MID + Merchant Name (fuzzy @40%) => sum(Domestic+Foreign)

Exports for HNB POS:
  1) HNB_POS_AMOUNT_MISMATCH.xlsx
     MID, Merchant Name, Portal Amount, Bank Amount, Difference
  2) HNB_POS_NOT_IN_BANK.xlsx
     MID, Merchant Name, Portal Amount

Also: Ignore rows where MID or Merchant Name is missing/blank in BOTH bank files and portal file.
"""

# ---- LEGACY DEFAULT COLUMN NAMES (fallback) ----
DEFAULT_PORTAL_COLS = {
  "MID": "MID",
  "TID": "TID",
  "CARD NUMBER": "CARD NUMBER",
  "AMOUNT": "AMOUNT",
}

DEFAULT_BANK_COLS = {
  "MERCHANTID": "MERCHANTID",
  "TID": "TID",
  "CARDNUMBER_MASKED": "CARDNUMBER_MASKED",
  "GROSSSALES": "GROSSSALES",
}

def _canon(s: str) -> str:
  return re.sub(r"[^a-z0-9]+", "", str(s).strip().lower())

def _find_col(df: pd.DataFrame, wanted: str) -> str:
  # exact match first, else canonical match
  if wanted in df.columns:
    return wanted
  cmap = { _canon(c): c for c in df.columns }
  key = _canon(wanted)
  return cmap.get(key, "")

def _find_col_any(df: pd.DataFrame, candidates: List[str]) -> str:
  """
  Try multiple candidate column names and return the first match.

  Enhanced:
  - exact / canonical match
  - ALSO supports 'contains' match by canonical form
    e.g. "Merchant Name (Sub Merchants)" matches "Merchant Name"
  """
  # 1) exact/canonical
  for c in candidates:
    found = _find_col(df, c)
    if found:
      return found

  # 2) contains match (canonical)
  df_canon = { _canon(col): col for col in df.columns }
  df_keys = list(df_canon.keys())

  for c in candidates:
    want = _canon(c)
    if not want:
      continue
    for k in df_keys:
      if want in k or k in want:
        return df_canon[k]

  return ""

def _find_date_col(df: pd.DataFrame) -> str:
  """Find the transaction-date column in a DataFrame using common header names."""
  return _find_col_any(df, [
    "TRXN_DATE", "TRXN DATE", "Transaction_Date", "Transaction Date",
    "Txn Date", "TXN_DATE", "TRNX_DATE", "TRNX DATE",
    "Date Time", "DateTime", "Date", "DATE",
    "Transaction Date Time", "TransactionDate",
    "TranDate", "TRANDATE",
  ])

def _find_and_clean_header(path_or_file, engine="openpyxl") -> pd.DataFrame:
  """
  Automatically detect the header row in an Excel file, ignoring:
  - Empty rows at the beginning
  - Title/description rows (e.g., "Portal report 2025 5th december")
  - Empty rows after the header

  Returns a cleaned DataFrame with proper headers.
  """
  # Common column keywords to identify header row
  HEADER_KEYWORDS = [
    "mid", "tid", "merchant", "terminal",
    "amount", "transaction", "txn", "trxn",
    "date", "time", "datetime",
    "rrn", "arn", "reference", "ref",
    "gateway", "bank", "acquirer",
    "status", "type", "trnx", "card",
    "commission", "mdr", "fee",
    "gross", "net", "settlement",
    "auth", "approval", "batch",
    "discount", "revenue", "payment"
  ]

  # Read enough rows to handle exports with long blank/title sections.
  try:
    df_preview = pd.read_excel(path_or_file, engine=engine, header=None, nrows=100)
  except Exception:
    # If preview fails, fall back to default reading
    return pd.read_excel(path_or_file, engine=engine)

  # Find the header row
  header_row_idx = None
  max_keyword_matches = 0

  for idx in range(min(100, len(df_preview))):
    row = df_preview.iloc[idx]

    # Skip completely empty rows
    if row.isna().all() or (row.astype(str).str.strip() == "").all():
      continue

    # Count how many cells in this row match header keywords
    keyword_matches = 0
    non_empty_cells = 0

    for cell in row:
      if pd.notna(cell) and str(cell).strip():
        non_empty_cells += 1
        cell_canon = _canon(str(cell))

        # Check if cell contains any header keyword
        for keyword in HEADER_KEYWORDS:
          if keyword in cell_canon:
            keyword_matches += 1
            break

    # A good header row should have:
    # - At least 3 keyword matches
    # - At least 4 non-empty cells
    if keyword_matches >= 3 and non_empty_cells >= 4:
      if keyword_matches > max_keyword_matches:
        max_keyword_matches = keyword_matches
        header_row_idx = idx

  # If no header row found, use default (row 0)
  if header_row_idx is None:
    return pd.read_excel(path_or_file, engine=engine)

  # Read the file again with the detected header row
  df = pd.read_excel(path_or_file, engine=engine, header=header_row_idx)

  # Remove empty rows after the header
  # A row is considered empty if all values are NaN or empty strings
  mask = ~(df.isna().all(axis=1) | (df.astype(str).apply(lambda x: x.str.strip() == "").all(axis=1)))
  df = df[mask].reset_index(drop=True)

  return df

def _norm_id(v) -> str:
  if pd.isna(v):
    return ""
  if isinstance(v, (int, np.integer)):
    return str(int(v))
  if isinstance(v, (float, np.floating)) and abs(v - round(v)) < 1e-9:
    return str(int(round(v)))
  s = str(v).strip()
  if re.fullmatch(r"\d+\.0+", s):
    s = s.split(".")[0]
  return s

def _card_first_last(card) -> Tuple[str, str]:
  if pd.isna(card):
    return ("", "")
  digits = re.findall(r"\d", str(card))
  if not digits:
    return ("", "")
  first4 = "".join(digits[:4]) if len(digits) >= 4 else "".join(digits)
  last4 = "".join(digits[-4:]) if len(digits) >= 4 else "".join(digits)
  return (first4, last4)

def _card_first6_last1(card) -> Tuple[str, str]:
  if pd.isna(card):
    return ("", "")
  digits = re.findall(r"\d", str(card))
  if not digits:
    return ("", "")

  first6 = "".join(digits[:6]) if len(digits) >= 6 else "".join(digits)
  last1  = digits[-1] if len(digits) >= 1 else ""
  return (first6, last1)

def _norm_amount(a):
  if pd.isna(a):
    return None
  try:
    return float(round(float(a) + 1e-9, 2))
  except Exception:
    return None
def _norm_date(
  v,
  *,
  dayfirst_override: bool | None = None,
  dayfirst: bool | None = None,   # ✅ alias for backward compatibility
) -> str:
  """
  Normalize date to YYYY-MM-DD (date only).

  - Default behavior unchanged
  - dayfirst_override:
      None  -> keep existing logic (SAFE DEFAULT)
      True  -> force day-first parsing
      False -> force month-first parsing
  - dayfirst:
      Alias for dayfirst_override (does NOT change behavior)
  """

  # ✅ map alias → canonical param
  if dayfirst is not None:
    dayfirst_override = dayfirst

  if v is None or pd.isna(v):
    return ""
  if isinstance(v, (datetime, date)):
    return str(v)[:10]

  s = str(v).strip()
  if not s:
    return ""

  try:
    # ISO / year-first: 2025-12-01
    if re.match(r"^\d{4}-\d{1,2}-\d{1,2}", s):
      d = pd.to_datetime(s, errors="coerce", yearfirst=True, dayfirst=False)

    else:
      if dayfirst_override is True:
        d = pd.to_datetime(s, errors="coerce", dayfirst=True)

      elif dayfirst_override is False:
        d = pd.to_datetime(s, errors="coerce", dayfirst=False)

      else:
        # 🔒 EXISTING BEHAVIOR — UNCHANGED
        d = pd.to_datetime(s, errors="coerce", dayfirst=False)
        if pd.isna(d):
          d = pd.to_datetime(s, errors="coerce", dayfirst=True)

    if pd.isna(d):
      return ""
    return str(d.date())

  except Exception:
    return ""


def _norm_datetime_minute(v) -> str:
  """
  Normalize datetime to 'YYYY-MM-DD HH:MM' (minute precision, no seconds).
  Accepts datetime/date or strings.
  Handles both 24-hour and 12-hour (AM/PM) formats via pandas parser.
  If parsing fails, returns ''.
  """
  if v is None or pd.isna(v):
    return ""

  # If date only, treat as midnight
  if isinstance(v, date) and not isinstance(v, datetime):
    return f"{v.isoformat()} 00:00"

  try:
    d = pd.to_datetime(v, errors="coerce", dayfirst=True)
    if pd.isna(d):
      return ""
    return d.strftime("%Y-%m-%d %H:%M")
  except Exception:
    return ""

def _dt_minute_keys(v) -> list[str]:
  """
  Returns 0..3 match keys for a datetime:
    exact minute, minute-1, minute+1 (all formatted 'YYYY-MM-DD HH:MM').

  If parsing fails => [].
  """
  base = _norm_datetime_minute(v)
  if not base:
    return []

  try:
    d = pd.to_datetime(base, errors="coerce")
    if pd.isna(d):
      return []
  except Exception:
    return []

  keys = []
  for delta in (-1, 0, 1):
    keys.append((d + timedelta(minutes=delta)).strftime("%Y-%m-%d %H:%M"))
  # remove duplicates just in case
  return sorted(set(keys))

def _amt_key(a) -> str:
  """Stable amount string for match_key: ALWAYS 2 decimals."""
  if a is None:
    return ""
  try:
    return f"{float(a):.2f}"
  except Exception:
    return ""

def _drop_empty_rows(df: pd.DataFrame) -> pd.DataFrame:
  """Drop fully empty rows (treat whitespace as empty)."""
  df = df.replace(r"^\s*$", pd.NA, regex=True)
  return df.dropna(how="all").copy()

# ============================================================
# ✅ HNB POS SUMMARY RECON (NEW) — per your requirement
# ============================================================

_HNB_SUFFIX_RE = re.compile(
  r"\b(pvt|pvt ltd|private|ltd|limited|company|co|holdings|holding)\b",
  flags=re.IGNORECASE
)

def _hnb_norm_name(name) -> str:
  """
  Normalize merchant names for fuzzy matching:
  - lowercase
  - replace & with 'and'
  - remove punctuation
  - remove common suffixes (pvt/ltd/etc)
  - collapse whitespace
  """
  if name is None or pd.isna(name):
    return ""
  s = str(name).strip().lower()
  if not s:
    return ""
  s = s.replace("&", " and ")
  s = re.sub(r"[^\w\s]", " ", s)           # remove punctuation
  s = _HNB_SUFFIX_RE.sub(" ", s)           # remove suffix words
  s = re.sub(r"\s+", " ", s).strip()       # collapse spaces
  return s

def _hnb_sim(a_norm: str, b_norm: str) -> int:
  if not a_norm or not b_norm:
    return 0
  return int(fuzz.token_set_ratio(a_norm, b_norm))

def _hnb_cluster_names_within_mid(
  df: pd.DataFrame,
  *,
  mid_col: str,
  name_raw_col: str,
  name_norm_col: str,
  amount_col: str,
  threshold: int = 40,
) -> pd.DataFrame:
  """
  Given rows with MID + name_norm + amount, cluster names within each MID by fuzzy >= threshold.
  Returns one row per (MID, cluster) with summed amount and representative raw name.
  """
  out_rows: List[dict] = []

  # process each MID independently
  for midv, part in df.groupby(mid_col, sort=False):
    # stable order as appears in file
    part = part.reset_index(drop=True)

    clusters: List[dict] = []
    # cluster dict:
    #   rep_norm: str
    #   rep_raw: str
    #   total: float

    for i in range(len(part)):
      raw = part.at[i, name_raw_col]
      nn  = part.at[i, name_norm_col]
      amt = part.at[i, amount_col]

      if not nn:
        continue
      if amt is None or pd.isna(amt):
        continue

      best_idx = None
      best_score = -1

      for ci, c in enumerate(clusters):
        sc = _hnb_sim(nn, c["rep_norm"])
        if sc > best_score:
          best_score = sc
          best_idx = ci

      if best_idx is not None and best_score >= threshold:
        clusters[best_idx]["total"] = float(round(float(clusters[best_idx]["total"]) + float(amt) + 1e-9, 2))
        # keep first rep_raw (stable) – do not overwrite
      else:
        clusters.append({
          "rep_norm": nn,
          "rep_raw": ("" if raw is None or pd.isna(raw) else str(raw).strip()),
          "total": float(round(float(amt) + 1e-9, 2)),
        })

    for c in clusters:
      out_rows.append({
        "MID": str(midv),
        "MERCHANT_NAME": c["rep_raw"] if c["rep_raw"] else c["rep_norm"],
        "NAME_NORM": c["rep_norm"],
        "AMOUNT": float(round(float(c["total"]) + 1e-9, 2)),
      })

  return pd.DataFrame(out_rows)

def _norm_card_type(v) -> str:
  """
  Normalize card type for matching (Visa/MASTERCARD/Amex etc).
  Keeps it strict-ish but tolerant to case/spacing.
  """
  if v is None or pd.isna(v):
    return ""
  s = str(v).strip().lower()
  s = re.sub(r"\s+", " ", s)
  return s

def recheck_not_in_bank_by_mid_amount(
    not_in_bank_df: pd.DataFrame,
    bank_sum: pd.DataFrame,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    Second-pass recheck (NO AI):
    - Match using MID exact + Amount exact (2dp)
    - Ignores merchant name differences.
    Returns:
      recovered_df: rows that were found in bank by MID+Amount
      still_not_in_bank_df: remaining rows (preserves TRANSACTION_DATE for month/year export)
    """
    if not_in_bank_df is None or not_in_bank_df.empty:
        recovered = pd.DataFrame(columns=["MID","MERCHANT_NAME","PORTAL_AMOUNT","BANK_MERCHANT_NAME","BANK_AMOUNT"])
        still = pd.DataFrame(columns=["MID","MERCHANT_NAME","PORTAL_AMOUNT","TRANSACTION_DATE"])
        return recovered, still

    bank_sum = bank_sum if bank_sum is not None else pd.DataFrame()
    if bank_sum.empty:
        recovered = pd.DataFrame(columns=["MID","MERCHANT_NAME","PORTAL_AMOUNT","BANK_MERCHANT_NAME","BANK_AMOUNT"])
        still = not_in_bank_df.copy()
        return recovered, still

    # Build lookup: (MID, BANK_AMOUNT) -> list of rows (keep first for now)
    lookup = {}
    for _, r in bank_sum.iterrows():
        mid = str(r.get("MID", "")).strip()
        amt = r.get("BANK_AMOUNT", None)
        if mid == "" or amt is None:
            continue
        key = (mid, float(round(float(amt) + 1e-9, 2)))
        lookup.setdefault(key, []).append(r)

    recovered_rows = []
    still_rows = []

    for _, p in not_in_bank_df.iterrows():
        mid = str(p.get("MID", "")).strip()
        pamt = p.get("PORTAL_AMOUNT", None)
        if mid == "" or pamt is None:
            still_rows.append(p.to_dict())
            continue

        key = (mid, float(round(float(pamt) + 1e-9, 2)))
        cands = lookup.get(key, [])

        if cands:
            b = cands[0]
            recovered_rows.append({
                "MID": mid,
                "MERCHANT_NAME": str(p.get("MERCHANT_NAME","") or ""),
                "PORTAL_AMOUNT": float(round(float(pamt) + 1e-9, 2)),
                "BANK_MERCHANT_NAME": str(b.get("MERCHANT_NAME","") or ""),
                "BANK_AMOUNT": float(round(float(b.get("BANK_AMOUNT")) + 1e-9, 2)),
            })
        else:
            still_rows.append(p.to_dict())

    recovered_df = pd.DataFrame(recovered_rows, columns=["MID","MERCHANT_NAME","PORTAL_AMOUNT","BANK_MERCHANT_NAME","BANK_AMOUNT"])
    # Preserve TRANSACTION_DATE (month/year export) AND CARRIED_FORWARD (de-dup in DB) from the input rows
    if still_rows:
      still_not_in_bank_df = pd.DataFrame(still_rows)
      if "CARRIED_FORWARD" in still_not_in_bank_df.columns:
        still_not_in_bank_df["CARRIED_FORWARD"] = (still_not_in_bank_df["CARRIED_FORWARD"] == True)
    else:
      still_not_in_bank_df = pd.DataFrame(columns=["MID","MERCHANT_NAME","PORTAL_AMOUNT","TRANSACTION_DATE"])

    return recovered_df, still_not_in_bank_df

def _norm_first14(v) -> str:
  """
  Normalize reference/description for matching:
  - string
  - trim
  - canonicalize (remove spaces/punct)
  - take first 14 chars
  """
  if v is None or pd.isna(v):
    return ""
  s = _canon(v)              # uses your existing _canon()
  return (s[:14] if s else "")

def _shift_weekend_to_monday(date_str: str) -> str:
  """
  If date_str is Saturday -> +2 days (Monday)
  If Sunday -> +1 day (Monday)
  Else unchanged.
  date_str must be 'YYYY-MM-DD'. Returns 'YYYY-MM-DD' or ''.
  """
  if not date_str:
    return ""
  try:
    d = datetime.strptime(date_str, "%Y-%m-%d").date()
  except Exception:
    return ""

  wd = d.weekday()  # Mon=0 ... Sun=6
  if wd == 5:        # Saturday
    d = d + timedelta(days=2)
  elif wd == 6:      # Sunday
    d = d + timedelta(days=1)
  return d.isoformat()

def prep_portal_hnb_pos_summary(
  df: pd.DataFrame,
  source_file: str = "",
  *,
  threshold: int = 40,
) -> pd.DataFrame:
  """
  Portal (HNB POS) Summary Prep:
    - ignore empty rows
    - ignore rows with missing MID
    - ignore rows where Trans Type == 'void-sale'
    - ignore header rows (rows where MID column contains column names)
    - sum Amount by MID (Merchant Name is NOT used for grouping/matching)
  Output columns:
    MID, MERCHANT_NAME, NAME_NORM, PORTAL_AMOUNT, SOURCE_FILE
  """
  df = _drop_empty_rows(df)

  mid_col = _find_col_any(df, ["MID", "Merchant ID", "Merchant MID", "Sub-Merchant MID", "Sub Merchant MID"])

  # Skip header rows - rows where MID column contains column name text
  if mid_col:
    header_patterns = ["mid", "merchant id", "merchant mid", "sub-merchant mid", "sub merchant mid"]
    mid_lower = df[mid_col].astype(str).str.strip().str.lower()
    df = df.loc[~mid_lower.isin(header_patterns)].copy()
  name_col = _find_col_any(df, ["Sub Merchant Name", "Sub-Merchant Name", "Merchant Name", "Merchant"])
  ttype_col = _find_col_any(df, ["Trans Type", "Transaction Type", "Txn Type", "TRNX Type"])
  amt_col = _find_col_any(df, ["Amount", "AMOUNT"])
  date_col = _find_col_any(df, ["Date Time", "DateTime", "Date", "Transaction Date", "Txn Date"])

  if not mid_col or not amt_col:
    raise ValueError(
      "HNB POS Portal file missing required columns. Need MID, Amount "
      f"(Trans Type optional). Found columns: {list(df.columns)}"
    )

  # Ignore void-sale rows
  if ttype_col:
    s = df[ttype_col].astype(str).str.strip().str.lower()
    df = df.loc[s.ne("void-sale")].copy()

  # Ignore AMEX rows (Card Label contains 'amex')
  card_label_col = _find_col_any(df, [
    "Card Label", "Card Type", "Card Scheme", "Scheme", "CARD LABEL"
  ])
  if card_label_col:
    cl = df[card_label_col].astype(str).str.strip().str.lower()
    df = df.loc[~cl.str.contains(r"\bamex\b", na=False)].copy()

  cols = [mid_col, amt_col] + ([name_col] if name_col else []) + ([date_col] if date_col else [])
  tmp = df[cols].copy()

  # Set column names based on what we have
  col_names = ["__mid_raw", "__amt_raw"]
  if name_col:
    col_names.append("__name_raw")
  if date_col:
    col_names.append("__date_raw")
  tmp.columns = col_names

  if name_col:
    tmp["MERCHANT_NAME"] = tmp["__name_raw"].apply(lambda x: "" if x is None or pd.isna(x) else str(x).strip())
  else:
    tmp["MERCHANT_NAME"] = ""

  # Extract MONTH and normalize date from Date Time column
  if date_col:
    # ✅ Parse the whole column once (vectorized) instead of calling pd.to_datetime
    # per row — major speedup on large POS files. NaT rows become "" (same as before).
    _dt = pd.to_datetime(tmp["__date_raw"], errors="coerce")
    tmp["REPORT_MONTH"] = _dt.dt.strftime("%b %Y").fillna("")
    tmp["TXN_DATE_NORM"] = _dt.dt.strftime("%Y-%m-%d").fillna("")
  else:
    tmp["REPORT_MONTH"] = ""
    tmp["TXN_DATE_NORM"] = ""

  tmp["MID"] = tmp["__mid_raw"].apply(_norm_id)
  tmp["AMOUNT"] = tmp["__amt_raw"].apply(_norm_amount)

  # ✅ Ignore rows with missing MID (Merchant Name no longer required)
  tmp = tmp.loc[tmp["MID"].astype(str).str.strip().ne("")].copy()
  tmp = tmp.loc[tmp["AMOUNT"].notna()].copy()

  # Group by MID only; keep a representative merchant name, month, and max date for display
  grouped = (
    tmp.groupby("MID", as_index=False)
       .agg(AMOUNT=("AMOUNT", "sum"),
            MERCHANT_NAME=("MERCHANT_NAME", lambda s: next((str(x).strip() for x in s if str(x).strip()), "")),
            REPORT_MONTH=("REPORT_MONTH", lambda s: next((str(x).strip() for x in s if str(x).strip()), "")),
            TRANSACTION_DATE=("TXN_DATE_NORM", "max"))  # Use max date for the MID
  )

  grouped["NAME_NORM"] = grouped["MERCHANT_NAME"].apply(_hnb_norm_name)
  grouped["PORTAL_AMOUNT"] = grouped["AMOUNT"].apply(_norm_amount)
  grouped["SOURCE_FILE"] = source_file

  return grouped[["MID", "MERCHANT_NAME", "NAME_NORM", "PORTAL_AMOUNT", "SOURCE_FILE", "REPORT_MONTH", "TRANSACTION_DATE"]]

def prep_bank_hnb_pos_summary(
  domestic_df: pd.DataFrame,
  foreign_df: pd.DataFrame,
  source_file: str = "",
  *,
  dcc_df: pd.DataFrame = None,
  threshold: int = 40,
) -> pd.DataFrame:
  """
  Bank (HNB POS) Summary Prep:
    - combine Domestic + Foreign + DCC (optional)
    - ignore empty rows
    - ignore rows with missing MID
    - ignore header rows (rows where MID column contains column names)
    - sum Domestic+Foreign+DCC by MID (Merchant Name is NOT used for grouping/matching)
  Output columns:
    MID, MERCHANT_NAME, NAME_NORM, BANK_AMOUNT, SOURCE_FILE
  """
  domestic_df = _drop_empty_rows(domestic_df)
  foreign_df = _drop_empty_rows(foreign_df)

  # Header patterns to skip
  header_patterns = ["mid", "merchant id", "merchant mid", "sub-merchant mid", "sub merchant mid"]

  # Domestic expected:
  d_mid = _find_col_any(domestic_df, ["Sub-Merchant MID", "Sub Merchant MID", "MID"])

  # Skip header rows in domestic
  if d_mid:
    d_mid_lower = domestic_df[d_mid].astype(str).str.strip().str.lower()
    domestic_df = domestic_df.loc[~d_mid_lower.isin(header_patterns)].copy()
  d_name = _find_col_any(domestic_df, ["Sub Merchant Name", "Sub-Merchant Name", "Merchant Name", "Merchant Name (Sub Merchants)"])
  d_amt = _find_col_any(domestic_df, ["Domestic Value", "Domestic Volume", "Domestic Transaction Amount", "Domestic Amount"])

  if not d_mid or not d_amt:
    raise ValueError(
      "HNB POS Domestic bank file missing required columns. Need MID, Domestic Value. "
      f"Found columns: {list(domestic_df.columns)}"
    )

  dom_cols = [d_mid, d_amt] + ([d_name] if d_name else [])
  dom = domestic_df[dom_cols].copy()
  if d_name:
    dom.columns = ["__mid_raw", "__amt_raw", "__name_raw"]
    dom["MERCHANT_NAME"] = dom["__name_raw"].apply(lambda x: "" if x is None or pd.isna(x) else str(x).strip())
  else:
    dom.columns = ["__mid_raw", "__amt_raw"]
    dom["MERCHANT_NAME"] = ""

  dom["MID"] = dom["__mid_raw"].apply(_norm_id)
  dom["AMOUNT"] = dom["__amt_raw"].apply(_norm_amount)

  # Foreign expected:
  f_mid = _find_col_any(foreign_df, ["MID", "Sub-Merchant MID", "Sub Merchant MID"])

  # Skip header rows in foreign
  if f_mid:
    f_mid_lower = foreign_df[f_mid].astype(str).str.strip().str.lower()
    foreign_df = foreign_df.loc[~f_mid_lower.isin(header_patterns)].copy()

  f_name = _find_col_any(foreign_df, ["Merchant Name (Sub Merchants)", "Sub Merchant Name", "Sub-Merchant Name", "Merchant Name"])
  f_amt = _find_col_any(foreign_df, ["International Transaction Amount", "International Amount", "International Volume"])

  if not f_mid or not f_amt:
    raise ValueError(
      "HNB POS Foreign bank file missing required columns. Need MID, International Transaction Amount. "
      f"Found columns: {list(foreign_df.columns)}"
    )

  frn_cols = [f_mid, f_amt] + ([f_name] if f_name else [])
  frn = foreign_df[frn_cols].copy()
  if f_name:
    frn.columns = ["__mid_raw", "__amt_raw", "__name_raw"]
    frn["MERCHANT_NAME"] = frn["__name_raw"].apply(lambda x: "" if x is None or pd.isna(x) else str(x).strip())
  else:
    frn.columns = ["__mid_raw", "__amt_raw"]
    frn["MERCHANT_NAME"] = ""

  frn["MID"] = frn["__mid_raw"].apply(_norm_id)
  frn["AMOUNT"] = frn["__amt_raw"].apply(_norm_amount)

  frames_to_concat = [dom[["MID","MERCHANT_NAME","AMOUNT"]], frn[["MID","MERCHANT_NAME","AMOUNT"]]]

  # DCC expected (optional): MID, Merchant Name (Sub Merchants), DCC Transaction Amount
  if dcc_df is not None and not dcc_df.empty:
    dcc_df = _drop_empty_rows(dcc_df)
    dc_mid = _find_col_any(dcc_df, ["MID", "Sub-Merchant MID", "Sub Merchant MID"])

    # Skip header rows in DCC
    if dc_mid:
      dc_mid_lower = dcc_df[dc_mid].astype(str).str.strip().str.lower()
      dcc_df = dcc_df.loc[~dc_mid_lower.isin(header_patterns)].copy()

    dc_name = _find_col_any(dcc_df, ["Merchant Name (Sub Merchants)", "Sub Merchant Name", "Sub-Merchant Name", "Merchant Name"])
    dc_amt = _find_col_any(dcc_df, ["DCC Transaction Amount", "DCC Amount", "DCC Txn Amount"])

    if not dc_mid or not dc_amt:
      raise ValueError(
        "HNB POS DCC bank file missing required columns. Need MID, DCC Transaction Amount. "
        f"Found columns: {list(dcc_df.columns)}"
      )

    dcc_cols = [dc_mid, dc_amt] + ([dc_name] if dc_name else [])
    dcc = dcc_df[dcc_cols].copy()
    if dc_name:
      dcc.columns = ["__mid_raw", "__amt_raw", "__name_raw"]
      dcc["MERCHANT_NAME"] = dcc["__name_raw"].apply(lambda x: "" if x is None or pd.isna(x) else str(x).strip())
    else:
      dcc.columns = ["__mid_raw", "__amt_raw"]
      dcc["MERCHANT_NAME"] = ""

    dcc["MID"] = dcc["__mid_raw"].apply(_norm_id)
    dcc["AMOUNT"] = dcc["__amt_raw"].apply(_norm_amount)
    frames_to_concat.append(dcc[["MID","MERCHANT_NAME","AMOUNT"]])

  bank_all = pd.concat(frames_to_concat, ignore_index=True)

  # ✅ Ignore rows with missing MID (Merchant Name no longer required)
  bank_all = bank_all.loc[bank_all["MID"].astype(str).str.strip().ne("")].copy()
  bank_all = bank_all.loc[bank_all["AMOUNT"].notna()].copy()

  grouped = (
    bank_all.groupby("MID", as_index=False)
            .agg(AMOUNT=("AMOUNT", "sum"),
                 MERCHANT_NAME=("MERCHANT_NAME", lambda s: next((str(x).strip() for x in s if str(x).strip()), "")))
  )

  grouped["NAME_NORM"] = grouped["MERCHANT_NAME"].apply(_hnb_norm_name)
  grouped["BANK_AMOUNT"] = grouped["AMOUNT"].apply(_norm_amount)
  grouped["SOURCE_FILE"] = source_file
  return grouped[["MID", "MERCHANT_NAME", "NAME_NORM", "BANK_AMOUNT", "SOURCE_FILE"]]

def prep_bank_hnb_pos_dcc(
  dcc_df: pd.DataFrame,
  source_file: str = "",
) -> pd.DataFrame:
  """
  DCC (Dynamic Currency Conversion) bank file for HNB POS.
  Required columns: MID, Merchant Name (Sub Merchants), DCC Transaction Amount
  Returns: MID, DCC_AMOUNT (grouped/summed by MID)
  """
  dcc_df = _drop_empty_rows(dcc_df)

  mid_col = _find_col_any(dcc_df, ["MID", "Sub-Merchant MID", "Sub Merchant MID"])
  amt_col = _find_col_any(dcc_df, ["DCC Transaction Amount", "DCC Amount", "DCC Txn Amount"])

  if not mid_col or not amt_col:
    raise ValueError(
      "HNB POS DCC file missing required columns. Need MID, DCC Transaction Amount. "
      f"Found columns: {list(dcc_df.columns)}"
    )

  out = dcc_df[[mid_col, amt_col]].copy()
  out.columns = ["MID", "DCC_AMOUNT"]
  out["MID"] = out["MID"].apply(_norm_id)
  out["DCC_AMOUNT"] = pd.to_numeric(out["DCC_AMOUNT"], errors="coerce").fillna(0.0)

  result = (
    out[out["MID"].astype(str).str.strip().ne("")]
    .groupby("MID", as_index=False)["DCC_AMOUNT"]
    .sum()
  )
  result["SOURCE_FILE"] = source_file
  return result


# ---------------------------------------------------------------------------
# HNB POS Daily — transaction-level reconciliation (Merchant No + Auth Code + Amount)
# ---------------------------------------------------------------------------

_DAILY_PORTAL_COLS = ["match_key", "mid_norm", "tid_norm", "card_raw", "card_first4", "card_last4",
                      "amount_norm", "source_file", "raw_cols", "raw_json", "txn_date_norm"]
_DAILY_BANK_COLS   = ["match_key", "mid_norm", "tid_norm", "card_masked", "card_first4", "card_last4",
                      "amount_norm", "source_file", "raw_cols", "raw_json", "txn_date_norm"]


def prep_portal_hnb_pos_daily(
  df: pd.DataFrame,
  source_file: str = "",
) -> pd.DataFrame:
  """
  Portal prep for HNB POS Daily.
  - Ignores empty rows
  - Filters rows where Card Label == 'Amex' (case-insensitive)
  - Match key: Merchant No + Auth Code + Amount
  Returns standard portal match columns.
  """
  df = _drop_empty_rows(df)

  merchant_col   = _find_col_any(df, ["Merchant No", "Merchant No.", "MERCHANT_NO", "MerchantNo", "Merchant Number"])
  auth_col       = _find_col_any(df, ["Auth Code", "Auth. Code", "AUTH_CODE", "AuthCode", "Authorization Code"])
  amount_col     = _find_col_any(df, ["Amount", "AMOUNT", "Trans Amount", "Transaction Amount"])
  card_label_col = _find_col_any(df, ["Card Label", "Card Type", "CardLabel", "CARD_LABEL", "Card Brand"])
  ttype_col      = _find_col_any(df, ["Trans Type", "Transaction Type", "Txn Type", "TRNX Type"])
  date_col       = _find_col_any(df, ["Date Time", "DateTime", "DATE_TIME", "Date", "DATE", "Transaction Date", "Trans Date"])

  if not merchant_col or not auth_col or not amount_col:
    raise ValueError(
      "HNB POS Daily portal file missing required columns. "
      "Need Merchant No, Auth Code, Amount. "
      f"Found columns: {list(df.columns)}"
    )

  # Filter out void-sale rows
  if ttype_col:
    s = df[ttype_col].astype(str).str.strip().str.lower()
    df = df.loc[s.ne("void-sale")].copy()

  # Filter out Amex rows
  if card_label_col:
    df = df[df[card_label_col].apply(
      lambda x: str(x).strip().lower() if x is not None and not pd.isna(x) else ""
    ) != "amex"].copy()

  def _parse_date_str(val) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
      return ""
    try:
      return pd.to_datetime(str(val), dayfirst=False, errors="coerce").strftime("%Y-%m-%d")
    except Exception:
      return ""

  out = []
  _rc = json.dumps(list(df.columns))
  for _, row in df.iterrows():
    mid  = str(row[merchant_col]).strip() if row[merchant_col] is not None and not pd.isna(row[merchant_col]) else ""
    auth = str(row[auth_col]).strip()     if row[auth_col]     is not None and not pd.isna(row[auth_col])     else ""
    if not mid or not auth:
      continue
    amt    = _norm_amount(row[amount_col])
    mid_n  = mid.lower()
    auth_n = auth.lower()
    amt_n  = f"{float(amt or 0):.4f}"
    mk     = f"{mid_n}_{auth_n}_{amt_n}"
    txn_dt = _parse_date_str(row[date_col]) if date_col else ""
    out.append({
      "match_key":    mk,
      "mid_norm":     mid_n,
      "tid_norm":     auth_n,
      "card_raw":     "",
      "card_first4":  "",
      "card_last4":   "",
      "amount_norm":  float(amt or 0),
      "source_file":  source_file,
      "raw_cols":     _rc,
      "raw_json":     json.dumps(
        {k: (None if pd.isna(v) else (v.item() if hasattr(v, "item") else v))
         for k, v in row.to_dict().items()}, default=str),
      "txn_date_norm": txn_dt or None,
    })

  return pd.DataFrame(out) if out else pd.DataFrame(columns=_DAILY_PORTAL_COLS)


def prep_bank_hnb_pos_daily(
  df: pd.DataFrame,
  source_file: str = "",
) -> pd.DataFrame:
  """
  Bank prep for HNB POS Daily.
  - Ignores empty rows
  - Match key: MERCH_ID + AUTH_ID + AMT_TRXN
  Returns standard bank match columns.
  """
  df = _drop_empty_rows(df)

  merch_col = _find_col_any(df, ["MERCH_ID", "MERCHANT_ID", "Merch ID", "MerchID", "Merchant ID"])
  auth_col  = _find_col_any(df, ["AUTH_ID", "AUTH_CODE", "Auth ID", "AuthID", "Authorization ID"])
  amt_col   = _find_col_any(df, ["AMT_TRXN", "AMT_TXN", "Amt Trxn", "AMOUNT", "Transaction Amount"])
  date_col  = _find_col_any(df, ["TRNX_DATE", "TXN_DATE", "TRANS_DATE", "TRXN_DATE", "Transaction Date", "Trans Date", "DATE"])

  if not merch_col or not auth_col or not amt_col:
    raise ValueError(
      "HNB POS Daily bank file missing required columns. "
      "Need MERCH_ID, AUTH_ID, AMT_TRXN. "
      f"Found columns: {list(df.columns)}"
    )

  def _parse_date_str(val) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
      return ""
    try:
      return pd.to_datetime(str(val), dayfirst=False, errors="coerce").strftime("%Y-%m-%d")
    except Exception:
      return ""

  out = []
  _rc = json.dumps(list(df.columns))
  for _, row in df.iterrows():
    mid  = str(row[merch_col]).strip() if row[merch_col] is not None and not pd.isna(row[merch_col]) else ""
    auth = str(row[auth_col]).strip()  if row[auth_col]  is not None and not pd.isna(row[auth_col])  else ""
    if not mid or not auth:
      continue
    amt    = _norm_amount(row[amt_col])
    mid_n  = mid.lower()
    auth_n = auth.lower()
    amt_n  = f"{float(amt or 0):.4f}"
    mk     = f"{mid_n}_{auth_n}_{amt_n}"
    txn_dt = _parse_date_str(row[date_col]) if date_col else ""
    out.append({
      "match_key":    mk,
      "mid_norm":     mid_n,
      "tid_norm":     auth_n,
      "card_masked":  "",
      "card_first4":  "",
      "card_last4":   "",
      "amount_norm":  float(amt or 0),
      "source_file":  source_file,
      "raw_cols":     _rc,
      "raw_json":     json.dumps(
        {k: (None if pd.isna(v) else (v.item() if hasattr(v, "item") else v))
         for k, v in row.to_dict().items()}, default=str),
      "txn_date_norm": txn_dt or None,
    })

  return pd.DataFrame(out) if out else pd.DataFrame(columns=_DAILY_BANK_COLS)


def reconcile_hnb_pos_summary(
  portal_sum: pd.DataFrame,
  bank_sum: pd.DataFrame,
  *,
  threshold: int = 40,
) -> Tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
  """
  Returns:
    matched_df:       MID, MERCHANT_NAME, PORTAL_AMOUNT, BANK_AMOUNT        (exact matches, diff == 0)
    mismatch_df:      MID, MERCHANT_NAME, PORTAL_AMOUNT, BANK_AMOUNT, DIFFERENCE
    not_in_bank_df:   MID, MERCHANT_NAME, PORTAL_AMOUNT                     (portal-only)
    not_in_portal_df: MID, MERCHANT_NAME, BANK_AMOUNT                       (bank-only)
  Matching rule:
    - MID exact ONLY (Merchant Name is NOT used for matching)
  """
  _empty_matched      = pd.DataFrame(columns=["MID", "MERCHANT_NAME", "PORTAL_AMOUNT", "BANK_AMOUNT", "TRANSACTION_DATE"])
  _empty_mismatch     = pd.DataFrame(columns=["MID", "MERCHANT_NAME", "PORTAL_AMOUNT", "BANK_AMOUNT", "DIFFERENCE", "TRANSACTION_DATE"])
  _empty_not_in_bank  = pd.DataFrame(columns=["MID", "MERCHANT_NAME", "PORTAL_AMOUNT", "TRANSACTION_DATE"])
  _empty_not_in_portal= pd.DataFrame(columns=["MID", "MERCHANT_NAME", "BANK_AMOUNT"])

  bank_sum = bank_sum if bank_sum is not None else pd.DataFrame()

  if portal_sum is None or portal_sum.empty:
    # every bank row is not-in-portal
    nip: List[dict] = []
    if not bank_sum.empty:
      for _, r in bank_sum.iterrows():
        nip.append({
          "MID": str(r.get("MID","")),
          "MERCHANT_NAME": str(r.get("MERCHANT_NAME", "") or ""),
          "BANK_AMOUNT": _norm_amount(r.get("BANK_AMOUNT"))
        })
    return _empty_matched, _empty_mismatch, _empty_not_in_bank, pd.DataFrame(nip, columns=["MID", "MERCHANT_NAME", "BANK_AMOUNT"]) if nip else _empty_not_in_portal

  # Index bank by MID
  bank_by_mid: Dict[str, dict] = {}
  if not bank_sum.empty:
    for _, r in bank_sum.iterrows():
      midv = str(r.get("MID",""))
      if midv == "":
        continue
      bank_by_mid[midv] = {
        "MERCHANT_NAME": str(r.get("MERCHANT_NAME", "") or ""),
        "BANK_AMOUNT": _norm_amount(r.get("BANK_AMOUNT")),
      }

  matched: List[dict]    = []
  mismatches: List[dict] = []
  not_in_bank: List[dict]= []
  used_bank_mids: set    = set()

  # ✅ FIX: Sort portal rows so NON-carried-forward items are processed FIRST
  # This ensures new transactions match before carried forward ones
  portal_sorted = portal_sum.copy()
  if "CARRIED_FORWARD" in portal_sorted.columns:
    # False (new) comes before True (carried forward) when sorted ascending
    portal_sorted = portal_sorted.sort_values(by="CARRIED_FORWARD", ascending=True, na_position="first")

  for _, p in portal_sorted.iterrows():
    midv = str(p.get("MID",""))
    pname = str(p.get("MERCHANT_NAME", "") or "")
    pamt = _norm_amount(p.get("PORTAL_AMOUNT"))
    # Preserve carried forward info
    is_carried = p.get("CARRIED_FORWARD", False)
    carried_from = p.get("CARRIED_FROM", None)
    report_month = p.get("REPORT_MONTH", "")  # Month from Date Time in report
    txn_date = p.get("TRANSACTION_DATE", "")  # User-selected month/year

    if midv == "" or pamt is None:
      continue

    b = bank_by_mid.get(midv)
    # ✅ FIX: Check if this bank MID was already used
    if not b or midv in used_bank_mids:
      row_data = {
        "MID": midv,
        "MERCHANT_NAME": pname,
        "PORTAL_AMOUNT": pamt,
        "REPORT_MONTH": report_month,
        "TRANSACTION_DATE": txn_date,
      }
      # Preserve carried forward info for not_in_bank
      if is_carried:
        row_data["CARRIED_FORWARD"] = True
        row_data["CARRIED_FROM"] = carried_from
      not_in_bank.append(row_data)
      continue

    bamt = _norm_amount(b.get("BANK_AMOUNT"))
    if bamt is None:
      row_data = {
        "MID": midv,
        "MERCHANT_NAME": pname,
        "PORTAL_AMOUNT": pamt,
        "REPORT_MONTH": report_month,
        "TRANSACTION_DATE": txn_date,
      }
      if is_carried:
        row_data["CARRIED_FORWARD"] = True
        row_data["CARRIED_FROM"] = carried_from
      not_in_bank.append(row_data)
      continue

    # ✅ Mark this bank MID as used BEFORE adding to matched/mismatch
    used_bank_mids.add(midv)

    diff = float(round(float(pamt) - float(bamt) + 1e-9, 2))
    if abs(diff) > 0.0001:
      mismatches.append({
        "MID": midv,
        "MERCHANT_NAME": pname,
        "PORTAL_AMOUNT": pamt,
        "BANK_AMOUNT": bamt,
        "DIFFERENCE": diff,
        "TRANSACTION_DATE": txn_date,
      })
    else:
      matched.append({
        "MID": midv,
        "MERCHANT_NAME": pname,
        "PORTAL_AMOUNT": pamt,
        "BANK_AMOUNT": bamt,
        "TRANSACTION_DATE": txn_date,
      })

  # bank rows whose MID was never paired to any portal row
  not_in_portal: List[dict] = []
  if not bank_sum.empty:
    for _, r in bank_sum.iterrows():
      midv = str(r.get("MID",""))
      if midv == "" or midv in used_bank_mids:
        continue
      not_in_portal.append({
        "MID": midv,
        "MERCHANT_NAME": str(r.get("MERCHANT_NAME", "") or ""),
        "BANK_AMOUNT": _norm_amount(r.get("BANK_AMOUNT")),
      })

  matched_df        = pd.DataFrame(matched,        columns=["MID", "MERCHANT_NAME", "PORTAL_AMOUNT", "BANK_AMOUNT", "TRANSACTION_DATE"])       if matched        else _empty_matched
  mismatch_df       = pd.DataFrame(mismatches,     columns=["MID", "MERCHANT_NAME", "PORTAL_AMOUNT", "BANK_AMOUNT", "DIFFERENCE", "TRANSACTION_DATE"]) if mismatches else _empty_mismatch
  # ✅ Keep CARRIED_FORWARD/CARRIED_FROM on not_in_bank rows so the caller can tell
  # already-carried items apart from new ones (prevents duplicate inserts each month).
  if not_in_bank:
    not_in_bank_df = pd.DataFrame(not_in_bank)
    for _col in ["MID", "MERCHANT_NAME", "PORTAL_AMOUNT", "TRANSACTION_DATE"]:
      if _col not in not_in_bank_df.columns:
        not_in_bank_df[_col] = None
    # NaN is truthy in the caller's r.get(...) check, so coerce missing → False
    if "CARRIED_FORWARD" in not_in_bank_df.columns:
      not_in_bank_df["CARRIED_FORWARD"] = (not_in_bank_df["CARRIED_FORWARD"] == True)
    else:
      not_in_bank_df["CARRIED_FORWARD"] = False
      not_in_bank_df["CARRIED_FROM"] = None
  else:
    not_in_bank_df = _empty_not_in_bank
  not_in_portal_df  = pd.DataFrame(not_in_portal,  columns=["MID", "MERCHANT_NAME", "BANK_AMOUNT"])                       if not_in_portal  else _empty_not_in_portal

  return matched_df, mismatch_df, not_in_bank_df, not_in_portal_df

def export_hnb_pos_reports(
  mismatch_df: pd.DataFrame,
  not_in_bank_df: pd.DataFrame,
  *,
  out_mismatch_path: str,
  out_not_in_bank_path: str,
  upload_month: str = None,
):
  """
  Writes exactly the two excel sheets you requested (simple columns only).
  Includes MONTH and YEAR columns from the Date Time column in the portal report.
  """
  mismatch_df = mismatch_df if mismatch_df is not None else pd.DataFrame(columns=["MID","MERCHANT_NAME","PORTAL_AMOUNT","BANK_AMOUNT","DIFFERENCE"])
  not_in_bank_df = not_in_bank_df if not_in_bank_df is not None else pd.DataFrame(columns=["MID","MERCHANT_NAME","PORTAL_AMOUNT"])

  # Helper to extract month name and year from REPORT_MONTH or TRANSACTION_DATE
  def get_month_year(row):
    # First try REPORT_MONTH (from Date Time in portal file)
    if pd.notna(row.get("REPORT_MONTH")) and str(row.get("REPORT_MONTH", "")).strip():
      rm = str(row["REPORT_MONTH"]).strip()
      # Try to parse it
      try:
        dt = pd.to_datetime(rm)
        return dt.strftime("%B"), str(dt.year)
      except:
        return rm, ""
    # Try TRANSACTION_DATE
    if pd.notna(row.get("TRANSACTION_DATE")) and str(row.get("TRANSACTION_DATE", "")).strip():
      try:
        dt = pd.to_datetime(row["TRANSACTION_DATE"])
        return dt.strftime("%B"), str(dt.year)
      except:
        pass
    return "", ""

  # Prepare mismatch export with MONTH and YEAR columns
  export_mm = mismatch_df.copy()
  if not export_mm.empty:
    month_year = export_mm.apply(get_month_year, axis=1)
    export_mm["MONTH"] = month_year.apply(lambda x: x[0])
    export_mm["YEAR"] = month_year.apply(lambda x: x[1])
    # Select columns for export
    mm_export_cols = ["MID", "MERCHANT_NAME", "PORTAL_AMOUNT", "BANK_AMOUNT", "DIFFERENCE", "MONTH", "YEAR"]
    mm_export_cols = [c for c in mm_export_cols if c in export_mm.columns]
    export_mm = export_mm[mm_export_cols]

  with pd.ExcelWriter(out_mismatch_path, engine="openpyxl") as w:
    export_mm.to_excel(w, index=False, sheet_name="Amount_Mismatch")

  # Prepare not_in_bank export with MONTH and YEAR columns (no CARRIED_FORWARD)
  export_nib = not_in_bank_df.copy()

  if not export_nib.empty:
    month_year = export_nib.apply(get_month_year, axis=1)
    export_nib["MONTH"] = month_year.apply(lambda x: x[0])
    export_nib["YEAR"] = month_year.apply(lambda x: x[1])

  # Select columns for export - MONTH and YEAR included, no CARRIED_FORWARD
  export_cols = ["MID", "MERCHANT_NAME", "PORTAL_AMOUNT", "MONTH", "YEAR"]
  export_cols = [c for c in export_cols if c in export_nib.columns]
  export_nib = export_nib[export_cols]

  with pd.ExcelWriter(out_not_in_bank_path, engine="openpyxl") as w:
    export_nib.to_excel(w, index=False, sheet_name="Portal_Not_In_Bank")

# ============================================================
# ✅ HNB IPG (CyberSource SLT) — transaction-level (NEW)
# Match on: DATE + MID + CARD(first4,last4) + AMOUNT
# ============================================================

def _find_header_row_hnb_cs_slt(df: pd.DataFrame, keywords: list) -> pd.DataFrame:
  """
  Find the row containing column headers and reset DataFrame to use it.
  Looks for rows containing known header keywords and skips rows before it.
  """
  df = df.copy()
  header_row_idx = None
  max_keyword_matches = 0

  for idx in range(min(20, len(df))):
    row = df.iloc[idx]
    # Skip completely empty rows
    if row.isna().all() or (row.astype(str).str.strip() == "").all():
      continue

    # Count how many cells match header keywords
    keyword_matches = 0
    for cell in row:
      cell_str = str(cell).strip().lower()
      for kw in keywords:
        if kw.lower() in cell_str:
          keyword_matches += 1
          break

    if keyword_matches > max_keyword_matches:
      max_keyword_matches = keyword_matches
      header_row_idx = idx

  # If header row found and it's not row 0, reprocess the DataFrame
  if header_row_idx is not None and header_row_idx > 0:
    # Use the detected row as column names
    df.columns = df.iloc[header_row_idx].astype(str).str.strip()
    # Drop all rows before and including the header row
    df = df.iloc[header_row_idx + 1:].reset_index(drop=True)

  return df


def prep_portal_hnb_ipg_cybersource_slt(
  df: pd.DataFrame,
  source_file: str = "",
) -> pd.DataFrame:
  df = df.copy()

  # ✅ Find header row and skip rows before it
  portal_keywords = ["Transaction Date", "Card Number", "Card Type", "Amount", "Processing Amount", "Scheme"]
  df = _find_header_row_hnb_cs_slt(df, portal_keywords)

  df = _drop_empty_rows(df)

  date_col = _find_col_any(df, ["Transaction Date", "Txn Date", "Transaction_Date"])
  card_col = _find_col_any(df, ["Card Number", "Card No", "Card", "CARD NUMBER"])
  cardtype_col = _find_col_any(df, ["Card Type", "CARD TYPE", "CardType", "Scheme", "Card Label"])
  amt_col  = _find_col_any(df, ["Transaction in Processing Amount", "Processing Amount", "Amount", "AMOUNT"])

  if not date_col or not card_col or not amt_col or not cardtype_col:
    raise ValueError(
      "HNB IPG CyberSource SLT portal file missing required columns. Need "
      "Transaction Date, Card Number, Card Type, Transaction in Processing Amount. "
      f"Found columns: {list(df.columns)}"
    )

  out = pd.DataFrame({
    "txn_date_raw": df[date_col],
    "card_raw": df[card_col],
    "card_type_raw": df[cardtype_col],
    "amount": df[amt_col],
  })

  raw_cols = list(df.columns)
  out["raw_cols"] = json.dumps(raw_cols)
  out["raw_json"] = df.apply(
    lambda r: json.dumps(
      {k: (None if pd.isna(v) else (v.item() if hasattr(v, "item") else v)) for k, v in r.to_dict().items()},
      default=str
    ),
    axis=1
  )

  # ✅ DATE ONLY (ignore time)
  out["txn_date_norm"] = out["txn_date_raw"].apply(_norm_date)

  # ✅ card first6 + last1
  fl = out["card_raw"].apply(_card_first6_last1)
  out["card_first6"] = fl.apply(lambda x: x[0])
  out["card_last1"]  = fl.apply(lambda x: x[1])

  # ✅ card type
  out["card_type_norm"] = out["card_type_raw"].apply(_norm_card_type)

  out["amount_norm"] = out["amount"].apply(_norm_amount)

  # drop unusable rows
  out = out.loc[out["txn_date_norm"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["amount_norm"].notna()].copy()
  out = out.loc[out["card_type_norm"].astype(str).str.strip().ne("")].copy()

  # ✅ MATCH KEY (DATE + CARD + AMOUNT + CARD TYPE)
  out["match_key"] = out.apply(
    lambda r: f'{r["txn_date_norm"]}|{r["card_type_norm"]}|{r["card_first6"]}|{r["card_last1"]}|{_amt_key(r["amount_norm"])}',
    axis=1
  )

  out["source_file"] = source_file

  return out[[
    "match_key",
    "txn_date_norm",
    "card_raw",
    "card_first6",
    "card_last1",
    "card_type_norm",
    "amount_norm",
    "source_file",
    "raw_cols",
    "raw_json",
  ]]

def prep_bank_hnb_ipg_cybersource_slt(
  df: pd.DataFrame,
  source_file: str = "",
) -> pd.DataFrame:
  df = df.copy()

  # ✅ Find header row and skip rows before it
  bank_keywords = ["TRNX_DATE", "CARD_NUM", "PROD_TYPE", "AMT_TRXN", "AMOUNT", "DATE", "CARD NUMBER"]
  df = _find_header_row_hnb_cs_slt(df, bank_keywords)

  df = _drop_empty_rows(df)

  date_col = _find_col_any(df, ["TRNX_DATE", "TRNX DATE", "TRANSACTION_DATE", "DATE"])
  card_col = _find_col_any(df, ["CARD_NUM", "CARD NUM", "CARDNUMBER", "CARD NUMBER"])
  cardtype_col = _find_col_any(df, ["PROD_TYPE", "PROD TYPE", "PRODUCT TYPE", "CARD TYPE", "Card Type"])
  amt_col  = _find_col_any(df, ["AMT_TRXN", "AMT TRXN", "AMOUNT", "AMT", "Amount"])

  if not date_col or not card_col or not amt_col or not cardtype_col:
    raise ValueError(
      "HNB IPG CyberSource SLT bank file missing required columns. Need "
      "TRNX_DATE, CARD_NUM, PROD_TYPE, AMT_TRXN. "
      f"Found columns: {list(df.columns)}"
    )

  out = pd.DataFrame({
    "txn_date_raw": df[date_col],
    "card_raw": df[card_col],
    "card_type_raw": df[cardtype_col],
    "amount": df[amt_col],
  })

  raw_cols = list(df.columns)
  out["raw_cols"] = json.dumps(raw_cols)
  out["raw_json"] = df.apply(
    lambda r: json.dumps(
      {k: (None if pd.isna(v) else (v.item() if hasattr(v, "item") else v)) for k, v in r.to_dict().items()},
      default=str
    ),
    axis=1
  )

  # ✅ DATE ONLY (ignore time)
  out["txn_date_norm"] = out["txn_date_raw"].apply(_norm_date)

  # ✅ card first6 + last1
  fl = out["card_raw"].apply(_card_first6_last1)
  out["card_first6"] = fl.apply(lambda x: x[0])
  out["card_last1"]  = fl.apply(lambda x: x[1])

  # ✅ card type
  out["card_type_norm"] = out["card_type_raw"].apply(_norm_card_type)

  out["amount_norm"] = out["amount"].apply(_norm_amount)

  # drop unusable rows
  out = out.loc[out["txn_date_norm"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["amount_norm"].notna()].copy()
  out = out.loc[out["card_type_norm"].astype(str).str.strip().ne("")].copy()

  # ✅ MATCH KEY (DATE + CARD + AMOUNT + CARD TYPE)
  out["match_key"] = out.apply(
    lambda r: f'{r["txn_date_norm"]}|{r["card_type_norm"]}|{r["card_first6"]}|{r["card_last1"]}|{_amt_key(r["amount_norm"])}',
    axis=1
  )

  out["source_file"] = source_file

  return out[[
    "match_key",
    "txn_date_norm",
    "card_raw",
    "card_first6",
    "card_last1",
    "card_type_norm",
    "amount_norm",
    "source_file",
    "raw_cols",
    "raw_json",
  ]]

# ============================================================
# ✅ HNB IPG (CyberSource LKR) — transaction-level (NEW)
# SAME matching logic as SLT:
# Match on: DATE + CARD(first6,last1) + AMOUNT + CARD TYPE
# ============================================================

def prep_portal_hnb_ipg_cybersource_lkr(
  df: pd.DataFrame,
  source_file: str = "",
) -> pd.DataFrame:
  df = df.copy()

  # ✅ Find header row and skip rows before it
  portal_keywords = ["Transaction Date", "Card Number", "Card Type", "Amount", "Processing Amount", "Scheme"]
  df = _find_header_row_hnb_cs_slt(df, portal_keywords)

  df = _drop_empty_rows(df)

  # These are intentionally broad candidate lists (you can add your exact headers)
  date_col = _find_col_any(df, [
    "Transaction Date", "Txn Date", "Transaction_Date", "Date", "TRNX_DATE"
  ])
  card_col = _find_col_any(df, [
    "Card Number", "Card No", "Card", "CARD NUMBER", "CARD_NUM"
  ])
  cardtype_col = _find_col_any(df, [
    "Card Type", "CARD TYPE", "CardType", "Scheme", "Card Label", "PROD_TYPE"
  ])
  amt_col  = _find_col_any(df, [
    "Transaction in Processing Amount", "Processing Amount", "Amount", "AMOUNT",
    "Transaction Amount", "TRXN AMOUNT", "AMT_TRXN", "AMT"
  ])

  if not date_col or not card_col or not amt_col or not cardtype_col:
    raise ValueError(
      "HNB IPG CyberSource LKR portal file missing required columns. Need "
      "Transaction Date, Card Number, Card Type, Amount. "
      f"Found columns: {list(df.columns)}"
    )

  out = pd.DataFrame({
    "txn_date_raw": df[date_col],
    "card_raw": df[card_col],
    "card_type_raw": df[cardtype_col],
    "amount": df[amt_col],
  })

  raw_cols = list(df.columns)
  out["raw_cols"] = json.dumps(raw_cols)
  out["raw_json"] = df.apply(
    lambda r: json.dumps(
      {k: (None if pd.isna(v) else (v.item() if hasattr(v, "item") else v)) for k, v in r.to_dict().items()},
      default=str
    ),
    axis=1
  )

  # ✅ DATE ONLY (ignore time)
  out["txn_date_norm"] = out["txn_date_raw"].apply(_norm_date)

  # ✅ card first6 + last1
  fl = out["card_raw"].apply(_card_first6_last1)
  out["card_first6"] = fl.apply(lambda x: x[0])
  out["card_last1"]  = fl.apply(lambda x: x[1])

  # ✅ card type
  out["card_type_norm"] = out["card_type_raw"].apply(_norm_card_type)

  out["amount_norm"] = out["amount"].apply(_norm_amount)

  # drop unusable rows
  out = out.loc[out["txn_date_norm"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["amount_norm"].notna()].copy()
  out = out.loc[out["card_type_norm"].astype(str).str.strip().ne("")].copy()

  # ✅ MATCH KEY (DATE + CARD + AMOUNT + CARD TYPE)
  out["match_key"] = out.apply(
    lambda r: f'{r["txn_date_norm"]}|{r["card_type_norm"]}|{r["card_first6"]}|{r["card_last1"]}|{_amt_key(r["amount_norm"])}',
    axis=1
  )

  out["source_file"] = source_file

  return out[[
    "match_key",
    "txn_date_norm",
    "card_raw",
    "card_first6",
    "card_last1",
    "card_type_norm",
    "amount_norm",
    "source_file",
    "raw_cols",
    "raw_json",
  ]]

def prep_bank_hnb_ipg_cybersource_lkr(
  df: pd.DataFrame,
  source_file: str = "",
) -> pd.DataFrame:
  df = df.copy()

  # ✅ Find header row and skip rows before it
  bank_keywords = ["TRNX_DATE", "CARD_NUM", "PROD_TYPE", "AMT_TRXN", "AMOUNT", "DATE", "CARD NUMBER"]
  df = _find_header_row_hnb_cs_slt(df, bank_keywords)

  df = _drop_empty_rows(df)

  # Broad candidates — extend with exact LKR bank statement headers
  date_col = _find_col_any(df, ["TRNX_DATE", "TRNX DATE", "TRANSACTION_DATE", "DATE", "Transaction Date"])
  card_col = _find_col_any(df, ["CARD_NUM", "CARD NUM", "CARDNUMBER", "CARD NUMBER", "Card Number"])
  cardtype_col = _find_col_any(df, ["PROD_TYPE", "PROD TYPE", "PRODUCT TYPE", "CARD TYPE", "Card Type", "Scheme"])
  amt_col  = _find_col_any(df, ["AMT_TRXN", "AMT TRXN", "AMOUNT", "AMT", "Amount", "Transaction Amount"])

  if not date_col or not card_col or not amt_col or not cardtype_col:
    raise ValueError(
      "HNB IPG CyberSource LKR bank file missing required columns. Need "
      "TRNX_DATE, CARD_NUM, PROD_TYPE, AMT_TRXN. "
      f"Found columns: {list(df.columns)}"
    )

  out = pd.DataFrame({
    "txn_date_raw": df[date_col],
    "card_raw": df[card_col],
    "card_type_raw": df[cardtype_col],
    "amount": df[amt_col],
  })

  raw_cols = list(df.columns)
  out["raw_cols"] = json.dumps(raw_cols)
  out["raw_json"] = df.apply(
    lambda r: json.dumps(
      {k: (None if pd.isna(v) else (v.item() if hasattr(v, "item") else v)) for k, v in r.to_dict().items()},
      default=str
    ),
    axis=1
  )

  out["txn_date_norm"] = out["txn_date_raw"].apply(_norm_date)

  fl = out["card_raw"].apply(_card_first6_last1)
  out["card_first6"] = fl.apply(lambda x: x[0])
  out["card_last1"]  = fl.apply(lambda x: x[1])

  out["card_type_norm"] = out["card_type_raw"].apply(_norm_card_type)
  out["amount_norm"] = out["amount"].apply(_norm_amount)

  out = out.loc[out["txn_date_norm"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["amount_norm"].notna()].copy()
  out = out.loc[out["card_type_norm"].astype(str).str.strip().ne("")].copy()

  out["match_key"] = out.apply(
    lambda r: f'{r["txn_date_norm"]}|{r["card_type_norm"]}|{r["card_first6"]}|{r["card_last1"]}|{_amt_key(r["amount_norm"])}',
    axis=1
  )

  out["source_file"] = source_file

  return out[[
    "match_key",
    "txn_date_norm",
    "card_raw",
    "card_first6",
    "card_last1",
    "card_type_norm",
    "amount_norm",
    "source_file",
    "raw_cols",
    "raw_json",
  ]]

# ============================================================
# ✅ HNB IPG (CyberSource USD) — transaction-level (NEW)
# SAME matching logic as SLT/LKR:
# Match on: DATE + CARD(first6,last1) + AMOUNT + CARD TYPE
# ============================================================

def prep_portal_hnb_ipg_cybersource_usd(
  df: pd.DataFrame,
  source_file: str = "",
) -> pd.DataFrame:
  df = df.copy()

  # ✅ Find header row and skip rows before it
  portal_keywords = ["Transaction Date", "Card Number", "Card Type", "Amount", "Processing Amount", "Scheme"]
  df = _find_header_row_hnb_cs_slt(df, portal_keywords)

  df = _drop_empty_rows(df)

  # Broad candidates — extend with your exact USD portal headers if different
  date_col = _find_col_any(df, [
    "Transaction Date", "Txn Date", "Transaction_Date", "Date", "TRNX_DATE"
  ])
  card_col = _find_col_any(df, [
    "Card Number", "Card No", "Card", "CARD NUMBER", "CARD_NUM"
  ])
  cardtype_col = _find_col_any(df, [
    "Card Type", "CARD TYPE", "CardType", "Scheme", "Card Label", "PROD_TYPE"
  ])
  amt_col  = _find_col_any(df, [
    "Transaction in Processing Amount", "Processing Amount", "Amount", "AMOUNT",
    "Transaction Amount", "TRXN AMOUNT", "AMT_TRXN", "AMT"
  ])

  if not date_col or not card_col or not amt_col or not cardtype_col:
    raise ValueError(
      "HNB IPG CyberSource USD portal file missing required columns. Need "
      "Transaction Date, Card Number, Card Type, Amount. "
      f"Found columns: {list(df.columns)}"
    )

  out = pd.DataFrame({
    "txn_date_raw": df[date_col],
    "card_raw": df[card_col],
    "card_type_raw": df[cardtype_col],
    "amount": df[amt_col],
  })

  raw_cols = list(df.columns)
  out["raw_cols"] = json.dumps(raw_cols)
  out["raw_json"] = df.apply(
    lambda r: json.dumps(
      {k: (None if pd.isna(v) else (v.item() if hasattr(v, "item") else v)) for k, v in r.to_dict().items()},
      default=str
    ),
    axis=1
  )

  # ✅ DATE ONLY
  out["txn_date_norm"] = out["txn_date_raw"].apply(_norm_date)

  # ✅ card first6 + last1
  fl = out["card_raw"].apply(_card_first6_last1)
  out["card_first6"] = fl.apply(lambda x: x[0])
  out["card_last1"]  = fl.apply(lambda x: x[1])

  # ✅ card type
  out["card_type_norm"] = out["card_type_raw"].apply(_norm_card_type)

  out["amount_norm"] = out["amount"].apply(_norm_amount)

  # drop unusable rows
  out = out.loc[out["txn_date_norm"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["amount_norm"].notna()].copy()
  out = out.loc[out["card_type_norm"].astype(str).str.strip().ne("")].copy()

  # ✅ MATCH KEY (DATE + CARD + AMOUNT + CARD TYPE)
  out["match_key"] = out.apply(
    lambda r: f'{r["txn_date_norm"]}|{r["card_type_norm"]}|{r["card_first6"]}|{r["card_last1"]}|{_amt_key(r["amount_norm"])}',
    axis=1
  )

  out["source_file"] = source_file

  return out[[
    "match_key",
    "txn_date_norm",
    "card_raw",
    "card_first6",
    "card_last1",
    "card_type_norm",
    "amount_norm",
    "source_file",
    "raw_cols",
    "raw_json",
  ]]

def prep_bank_hnb_ipg_cybersource_usd(
  df: pd.DataFrame,
  source_file: str = "",
) -> pd.DataFrame:
  df = df.copy()

  # ✅ Find header row and skip rows before it
  bank_keywords = ["TRNX_DATE", "CARD_NUM", "PROD_TYPE", "AMT_TRXN", "AMOUNT", "DATE", "CARD NUMBER"]
  df = _find_header_row_hnb_cs_slt(df, bank_keywords)

  df = _drop_empty_rows(df)

  # Broad candidates — extend with exact USD bank statement headers if different
  date_col = _find_col_any(df, ["TRNX_DATE", "TRNX DATE", "TRANSACTION_DATE", "DATE", "Transaction Date"])
  card_col = _find_col_any(df, ["CARD_NUM", "CARD NUM", "CARDNUMBER", "CARD NUMBER", "Card Number"])
  cardtype_col = _find_col_any(df, ["PROD_TYPE", "PROD TYPE", "PRODUCT TYPE", "CARD TYPE", "Card Type", "Scheme"])
  amt_col  = _find_col_any(df, ["AMT_TRXN", "AMT TRXN", "AMOUNT", "AMT", "Amount", "Transaction Amount"])

  if not date_col or not card_col or not amt_col or not cardtype_col:
    raise ValueError(
      "HNB IPG CyberSource USD bank file missing required columns. Need "
      "TRNX_DATE, CARD_NUM, PROD_TYPE, AMT_TRXN. "
      f"Found columns: {list(df.columns)}"
    )

  out = pd.DataFrame({
    "txn_date_raw": df[date_col],
    "card_raw": df[card_col],
    "card_type_raw": df[cardtype_col],
    "amount": df[amt_col],
  })

  raw_cols = list(df.columns)
  out["raw_cols"] = json.dumps(raw_cols)
  out["raw_json"] = df.apply(
    lambda r: json.dumps(
      {k: (None if pd.isna(v) else (v.item() if hasattr(v, "item") else v)) for k, v in r.to_dict().items()},
      default=str
    ),
    axis=1
  )

  out["txn_date_norm"] = out["txn_date_raw"].apply(_norm_date)

  fl = out["card_raw"].apply(_card_first6_last1)
  out["card_first6"] = fl.apply(lambda x: x[0])
  out["card_last1"]  = fl.apply(lambda x: x[1])

  out["card_type_norm"] = out["card_type_raw"].apply(_norm_card_type)
  out["amount_norm"] = out["amount"].apply(_norm_amount)

  out = out.loc[out["txn_date_norm"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["amount_norm"].notna()].copy()
  out = out.loc[out["card_type_norm"].astype(str).str.strip().ne("")].copy()

  out["match_key"] = out.apply(
    lambda r: f'{r["txn_date_norm"]}|{r["card_type_norm"]}|{r["card_first6"]}|{r["card_last1"]}|{_amt_key(r["amount_norm"])}',
    axis=1
  )

  out["source_file"] = source_file

  return out[[
    "match_key",
    "txn_date_norm",
    "card_raw",
    "card_first6",
    "card_last1",
    "card_type_norm",
    "amount_norm",
    "source_file",
    "raw_cols",
    "raw_json",
  ]]

# ============================================================
# ✅ SEYLAN IPG (JustPay) — transaction-level (UPDATED for GMV)
# Match on:
#   ref14 + amount (tolerance <= 2)
#
#   Portal amount = Transaction Payment Amount - Bank Commission Rate % (DIRECT SUBTRACTION)
#   (do NOT multiply, treat commission column as an amount/value)
#
# ✅ ADDITIONAL FIX:
#   Create a NEW portal column (CALC_PORTAL_AMOUNT) and use ONLY that
#   for matching with bank side amount (tolerance <= 2).
#
#   ✅ Match ONLY by REF14 + AMOUNT tolerance
# ============================================================
def prep_portal_seylan_justpay(df: pd.DataFrame, source_file: str = "") -> pd.DataFrame:
  df = df.copy()
  df = _drop_empty_rows(df)

  # ✅ filter gateway first
  gateway_col = _find_col_any(df, ["Gateway", "GATEWAY", "Payment Gateway", "Channel", "Product"])
  if not gateway_col:
    raise ValueError(
      "Seylan JustPay portal file missing Gateway column (needed to filter JustPay rows). "
      f"Found columns: {list(df.columns)}"
    )

  df = df.loc[
    df[gateway_col].astype(str).str.contains(r"just\s*pay|justpay", case=False, na=False)
  ].copy()

  # ✅ NEW: filter out merchant id 592877465181 (exclude these rows entirely)
  mid_col = _find_col_any(df, ["Merchant ID", "MerchantId", "MID", "MERCHANT ID", "MERCHANT_ID"])
  if mid_col:
    df = df.loc[df[mid_col].astype(str).str.strip().ne("592877465181")].copy()

  if df.empty:
    return pd.DataFrame(columns=[
      "ref_raw","ref14",
      "PAYMENT_AMOUNT","COMMISSION_VALUE","CALC_PORTAL_AMOUNT","calc_amount_norm",
      "source_file","raw_cols","raw_json"
    ])

  ref_col  = _find_col_any(df, ["Unique Order Reference", "Order Reference", "Unique Reference", "Reference"])
  pay_col  = _find_col_any(df, ["Transaction Payment Amount","Payment Amount","Transaction Payment","Payment"])
  comm_col = _find_col_any(df, ["Bank Commission Rate %","Bank Commission Rate","Bank Commission","Commission Amount","Commission"])

  if not ref_col or not pay_col or not comm_col:
    raise ValueError(
      "Seylan JustPay portal file missing required columns. Need "
      "Unique Order Reference, Transaction Payment Amount, Bank Commission Rate % (treated as value). "
      f"Found columns: {list(df.columns)}"
    )

  out = pd.DataFrame({
    "ref_raw": df[ref_col],
    "pay_raw": df[pay_col],
    "comm_raw": df[comm_col],
  })

  raw_cols = list(df.columns)
  out["raw_cols"] = json.dumps(raw_cols)
  out["raw_json"] = df.apply(
    lambda r: json.dumps(
      {k: (None if pd.isna(v) else (v.item() if hasattr(v, "item") else v)) for k, v in r.to_dict().items()},
      default=str
    ),
    axis=1
  )

  # ✅ transaction date (best-effort)
  _dc = _find_date_col(df)
  if _dc:
    out["txn_date_norm"] = df[_dc].apply(_norm_date)
  else:
    out["txn_date_norm"] = ""

  out["ref14"] = out["ref_raw"].apply(_norm_first14)

  pay  = pd.to_numeric(out["pay_raw"], errors="coerce")
  comm = pd.to_numeric(out["comm_raw"], errors="coerce")

  out["PAYMENT_AMOUNT"] = pay.round(2)
  out["COMMISSION_VALUE"] = comm.round(2)

  # ✅ DIRECT SUBTRACTION
  out["CALC_PORTAL_AMOUNT"] = (pay - comm).round(2)
  out["calc_amount_norm"] = out["CALC_PORTAL_AMOUNT"].apply(_norm_amount)

  # ✅ Ignore rows where required fields are empty
  out = out.loc[out["ref14"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["calc_amount_norm"].notna()].copy()


  out["source_file"] = source_file

  return out[[
    "ref_raw","ref14",
    "PAYMENT_AMOUNT","COMMISSION_VALUE","CALC_PORTAL_AMOUNT","calc_amount_norm",
    "source_file","raw_cols","raw_json","txn_date_norm",
  ]]


def prep_bank_seylan_justpay(df: pd.DataFrame, source_file: str = "") -> pd.DataFrame:
  df = df.copy()
  df = _drop_empty_rows(df)

  desc_col = _find_col_any(df, ["Transaction Description", "Description", "Narration", "TRANSACTION DESCRIPTION"])
  amt_col  = _find_col_any(df, ["Transaction Amount", "Amount", "AMOUNT", "TRXN AMOUNT"])

  if not desc_col or not amt_col:
    raise ValueError(
      "Seylan JustPay bank file missing required columns. Need "
      "Transaction Description, Transaction Amount. "
      f"Found columns: {list(df.columns)}"
    )

  out = pd.DataFrame({
    "desc_raw": df[desc_col],
    "amount": df[amt_col],
  })

  raw_cols = list(df.columns)
  out["raw_cols"] = json.dumps(raw_cols)
  out["raw_json"] = df.apply(
    lambda r: json.dumps(
      {k: (None if pd.isna(v) else (v.item() if hasattr(v, "item") else v)) for k, v in r.to_dict().items()},
      default=str
    ),
    axis=1
  )

  # ✅ transaction date (best-effort)
  _dc = _find_date_col(df)
  if _dc:
    out["txn_date_norm"] = df[_dc].apply(_norm_date)
  else:
    out["txn_date_norm"] = ""

  out["ref14"] = out["desc_raw"].apply(_norm_first14)
  out["amount_norm"] = out["amount"].apply(_norm_amount)

  # ✅ Ignore rows where required fields are empty
  out = out.loc[out["ref14"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["amount_norm"].notna()].copy()

  out["source_file"] = source_file

  return out[[
    "desc_raw",
    "ref14",
    "amount_norm",
    "source_file",
    "raw_cols",
    "raw_json",
    "txn_date_norm",
  ]]


def reconcile_seylan_justpay_gmv_tol2(
  portal_df: pd.DataFrame,
  bank_df: pd.DataFrame,
  *,
  tol_amount: float = 2.0
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:

  out_cols = ["REF14","PORTAL_AMOUNT","BANK_AMOUNT","DIFFERENCE","MATCH_TYPE"]

  p = portal_df.copy() if portal_df is not None else pd.DataFrame()
  b = bank_df.copy() if bank_df is not None else pd.DataFrame()

  if p.empty:
    return (pd.DataFrame(columns=out_cols), pd.DataFrame(), b if b is not None else pd.DataFrame())
  if b.empty:
    return (pd.DataFrame(columns=out_cols), p, pd.DataFrame())

  # Normalize keys
  p["REF14"] = p.get("ref14", "").astype(str).str.strip()
  b["REF14"] = b.get("ref14", "").astype(str).str.strip()

  # Amounts
  p["P_CALC"] = pd.to_numeric(p.get("calc_amount_norm"), errors="coerce")
  p["P_PAY"]  = pd.to_numeric(p.get("PAYMENT_AMOUNT"), errors="coerce")
  b["B_AMT"]  = pd.to_numeric(b.get("amount_norm"), errors="coerce")

  # Keep usable rows
  p = p.loc[p["REF14"].ne("") & (p["P_CALC"].notna() | p["P_PAY"].notna())].copy()
  b = b.loc[b["REF14"].ne("") & b["B_AMT"].notna()].copy()

  if p.empty or b.empty:
    return (pd.DataFrame(columns=out_cols), p, b)

  b = b.reset_index(drop=True)

  # Bank pool by REF14
  bank_pool: dict[str, list[int]] = {}
  for i, r in b.iterrows():
    bank_pool.setdefault(r["REF14"], []).append(i)

  used_bank = set()
  reconciled_rows = []
  portal_unrec_rows = []

  for _, pr in p.iterrows():
    k = pr["REF14"]
    cand_idxs = [i for i in bank_pool.get(k, []) if i not in used_bank]

    if not cand_idxs:
      portal_unrec_rows.append(pr.to_dict())
      continue

    p_calc = pr["P_CALC"]
    p_pay  = pr["P_PAY"]

    best_i = None
    best_abs = None
    match_type = None

    # 1) Preferred: CALC within tolerance (pick closest)
    if pd.notna(p_calc):
      for i in cand_idxs:
        bank_amt = float(b.loc[i, "B_AMT"])
        d = abs(float(p_calc) - bank_amt)
        if d <= float(tol_amount) and (best_abs is None or d < best_abs):
          best_abs = d
          best_i = i
          match_type = "Aligned "

    # 2) Fallback: PAYMENT exact (2dp)
    if best_i is None and pd.notna(p_pay):
      p_pay_2 = round(float(p_pay), 2)
      for i in cand_idxs:
        bank_amt = float(b.loc[i, "B_AMT"])
        if round(bank_amt, 2) == p_pay_2:
          best_i = i
          match_type = "Exception"
          break

    if best_i is None:
      portal_unrec_rows.append(pr.to_dict())
      continue

    used_bank.add(best_i)
    bank_amt = float(b.loc[best_i, "B_AMT"])

    # PORTAL_AMOUNT always shown as the usual calc if available
    portal_amt = float(p_calc) if pd.notna(p_calc) else float(p_pay)

    # DIFFERENCE always shown as usual CALC - BANK if calc exists
    diff_val = (float(p_calc) - bank_amt) if pd.notna(p_calc) else (float(p_pay) - bank_amt)

    reconciled_rows.append({
      "REF14": pr["REF14"],
      "PORTAL_AMOUNT": float(round(portal_amt + 1e-9, 2)),
      "BANK_AMOUNT": float(round(bank_amt + 1e-9, 2)),
      "DIFFERENCE": float(round(diff_val + 1e-9, 2)),
      "MATCH_TYPE": match_type,
    })

  reconciled_df = pd.DataFrame(reconciled_rows)
  if not reconciled_df.empty:
    reconciled_df = reconciled_df[out_cols]

  unreconciled_portal_df = pd.DataFrame(portal_unrec_rows)

  unreconciled_bank_df = b.loc[[i for i in range(len(b)) if i not in used_bank]].copy()
  # optional: drop helper columns from the returned bank df
  unreconciled_bank_df = unreconciled_bank_df.drop(columns=["B_AMT","REF14"], errors="ignore")

  # optional: drop helper columns from portal unreconciled too
  unreconciled_portal_df = unreconciled_portal_df.drop(columns=["P_CALC","P_PAY","REF14"], errors="ignore")

  return reconciled_df, unreconciled_portal_df, unreconciled_bank_df

def prep_portal_seylan_ipg_generic(df: pd.DataFrame, source_file: str = "") -> pd.DataFrame:
  df = df.copy()
  df = _drop_empty_rows(df)

  date_col = _find_col_any(df, ["Transaction Date", "Txn Date", "Date", "Transaction_Date"])
  card_col = _find_col_any(df, ["Card Number", "Card No", "Card", "CARD NUMBER"])
  amt_col  = _find_col_any(df, ["Transaction in Processing Amount", "Processing Amount", "Amount", "AMOUNT"])

  # ✅ NEW: optional "Doing Business Name" (only used for filtering GovPay)
  biz_col = _find_col_any(df, ["Doing Business Name", "DOING BUSINESS NAME", "Doing Business", "DBA", "Business Name"])

  if not date_col or not card_col or not amt_col:
    raise ValueError(
      "Seylan IPG portal missing required columns. Need Transaction Date, Card Number, Transaction in Processing Amount. "
      f"Found columns: {list(df.columns)}"
    )

  # ✅ NEW: if biz_col exists, ignore rows where it contains GovPay
  if biz_col:
    s_biz = df[biz_col].astype(str)
    df = df.loc[~s_biz.str.contains(r"gov\s*pay|govpay", case=False, na=False)].copy()

  out = pd.DataFrame({
    "txn_date_raw": df[date_col],
    "card_raw": df[card_col],
    "amount": df[amt_col],
  })

  raw_cols = list(df.columns)
  out["raw_cols"] = json.dumps(raw_cols)
  out["raw_json"] = df.apply(
    lambda r: json.dumps({k: (None if pd.isna(v) else (v.item() if hasattr(v, "item") else v)) for k, v in r.to_dict().items()}, default=str),
    axis=1
  )

  out["txn_date_norm"] = out["txn_date_raw"].apply(_norm_date)
  fl = out["card_raw"].apply(_card_first6_last1)
  out["card_first6"] = fl.apply(lambda x: x[0])
  out["card_last1"]  = fl.apply(lambda x: x[1])
  out["amount_norm"] = out["amount"].apply(_norm_amount)

  # ✅ Ignore rows with missing date
  out = out.loc[out["txn_date_norm"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["amount_norm"].notna()].copy()

  out["match_key"] = out.apply(
    lambda r: f'{r["txn_date_norm"]}|{r["card_first6"]}|{r["card_last1"]}|{_amt_key(r["amount_norm"])}',
    axis=1
  )

  out["source_file"] = source_file

  return out[[
    "match_key",
    "txn_date_norm",
    "card_raw",
    "card_first6",
    "card_last1",
    "amount_norm",
    "source_file",
    "raw_cols",
    "raw_json",
  ]]

def prep_bank_seylan_ipg_generic(df: pd.DataFrame, source_file: str = "") -> pd.DataFrame:
  df = df.copy()
  df = _drop_empty_rows(df)

  date_col = _find_col_any(df, ["TranDate", "TRANDATE", "Transaction Date", "Txn Date", "Date", "TRANSACTION_DATE"])
  card_col = _find_col_any(df, ["CardNumber", "CARDNUMBER", "CARD NUMBER", "Card Number", "CARD_NUM"])
  amt_col  = _find_col_any(df, ["TransactionAmt", "TRANSACTIONAMT", "Transaction Amount", "Amount", "AMOUNT", "TRXN AMOUNT"])

  if not date_col or not card_col or not amt_col:
    raise ValueError(
      "Seylan IPG bank missing required columns. Need TranDate, CardNumber, TransactionAmt. "
      f"Found columns: {list(df.columns)}"
    )

  out = pd.DataFrame({
    "txn_date_raw": df[date_col],
    "card_raw": df[card_col],
    "amount": df[amt_col],
  })

  raw_cols = list(df.columns)
  out["raw_cols"] = json.dumps(raw_cols)
  out["raw_json"] = df.apply(
    lambda r: json.dumps({k: (None if pd.isna(v) else (v.item() if hasattr(v, "item") else v)) for k, v in r.to_dict().items()}, default=str),
    axis=1
  )

 # ✅ JustPay GMV ONLY: bank dates are dd/mm/yyyy (5/12/2025 = 5 Dec 2025)
  out["txn_date_norm"] = out["txn_date_raw"].apply(lambda v: _norm_date(v, dayfirst=True))


  # ✅ Ignore rows with missing date
  out = out.loc[out["txn_date_norm"].astype(str).str.strip().ne("")].copy()

  fl = out["card_raw"].apply(_card_first6_last1)
  out["card_first6"] = fl.apply(lambda x: x[0])
  out["card_last1"]  = fl.apply(lambda x: x[1])

  out["amount_norm"] = out["amount"].apply(_norm_amount)
  out = out.loc[out["amount_norm"].notna()].copy()

  out["match_key"] = out.apply(
    lambda r: f'{r["txn_date_norm"]}|{r["card_first6"]}|{r["card_last1"]}|{_amt_key(r["amount_norm"])}',
    axis=1
  )

  out["source_file"] = source_file

  return out[[
    "match_key",
    "txn_date_norm",
    "card_raw",
    "card_first6",
    "card_last1",
    "amount_norm",
    "source_file",
    "raw_cols",
    "raw_json",
  ]]

# ============================================================
# ✅ SEYLAN / GOOGLE USD IPG (GMV) — transaction-level
# Portal: Gateway = "Seylan Bank - USD" OR "Google Pay - USD (MPGS)"
# Match on: same-day DATE + CARD_FIRST6_LAST3 + AMOUNT (primary)
#           next-day DATE fallback for transactions with time >= 23:00
# Bank: auto-detect header row (may have title rows above headers)
# ============================================================

def _reset_header_from_df(df: pd.DataFrame, key_cols: list) -> pd.DataFrame:
  """
  If the DataFrame doesn't have the expected column headers (e.g. because the
  file has title rows above the actual header row), scan the first 15 rows to
  find a row that contains >= 2 of the key_cols keywords, then promote that row
  as the new header.
  """
  canon_keys = [_canon(c) for c in key_cols]

  # Check if current headers already match
  current_canons = [_canon(c) for c in df.columns]
  matches = sum(1 for ck in canon_keys if any(ck in cc or cc in ck for cc in current_canons))
  if matches >= 2:
    return df  # Already proper header

  # Scan first 15 rows for a header row
  for i in range(min(15, len(df))):
    row_vals = [str(v).strip() if pd.notna(v) else "" for v in df.iloc[i].values]
    row_canons = [_canon(v) for v in row_vals if v]
    row_matches = sum(1 for ck in canon_keys if any(ck in rc or rc in ck for rc in row_canons))
    if row_matches >= 2:
      new_cols = [
        str(v).strip() if pd.notna(v) else f"Unnamed_{j}"
        for j, v in enumerate(df.iloc[i].values)
      ]
      new_df = df.iloc[i + 1:].copy()
      new_df.columns = new_cols
      return new_df.reset_index(drop=True)

  return df


def _card_first6_last1(card) -> tuple:
  """Return (first6, last3) digit strings from a card number (handles masked formats)."""
  if pd.isna(card):
    return ("", "")
  digits = re.findall(r"\d", str(card))
  if not digits:
    return ("", "")
  first6 = "".join(digits[:6]) if len(digits) >= 6 else "".join(digits)
  last3  = "".join(digits[-3:]) if len(digits) >= 3 else "".join(digits)
  return (first6, last3)


def _card_first6_last1(card) -> tuple:
  """Return (first6, last1) digit strings from a card number (handles masked formats)."""
  if pd.isna(card):
    return ("", "")
  digits = re.findall(r"\d", str(card))
  if not digits:
    return ("", "")
  first6 = "".join(digits[:6]) if len(digits) >= 6 else "".join(digits)
  last1  = digits[-1] if len(digits) >= 1 else ""
  return (first6, last1)


def prep_portal_seylan_mpgs_288(df: pd.DataFrame, source_file: str = "") -> pd.DataFrame:
  """
  Seylan / Google USD IPG — portal side.
  - Auto-detect header row (file may have title rows above column names).
  - Filter Gateway = 'Seylan Bank - USD' OR 'Google Pay - USD (MPGS)'.
  - Primary match key:  same_date | card_first6 | card_last1 | amount
  - Alt match key (late-night only, time >= 23:00): next_date | card_first6 | card_last1 | amount
  - Reconciliation tries same-day first; if no match, falls back to next-day via alt_match_key.
  - Stores actual txn_date_norm in DB (not shifted).
  """
  df = df.copy()

  # ✅ Auto-detect header if title rows are above the actual headers
  df = _reset_header_from_df(df, [
    "Gateway", "Transaction Date", "Card Number", "Transaction in Processing Amount"
  ])
  df = _drop_empty_rows(df)

  # ✅ Find and filter by Gateway
  gateway_col = _find_col_any(df, ["Gateway", "GATEWAY", "Payment Gateway"])
  if not gateway_col:
    raise ValueError(
      "Seylan Google USD portal missing Gateway column. "
      f"Found columns: {list(df.columns)}"
    )

  df = df.loc[
    df[gateway_col].astype(str).str.contains(
      r"seylan\s*bank\s*-\s*usd|google\s*pay\s*-\s*usd",
      case=False, na=False
    )
  ].copy()

  if df.empty:
    return pd.DataFrame(columns=[
      "match_key", "alt_match_key", "txn_date_norm", "card_raw",
      "card_first6", "card_last1", "amount_norm", "source_file", "raw_cols", "raw_json",
    ])

  date_col = _find_col_any(df, [
    "Transaction Date", "Txn Date", "Transaction_Date", "Date", "TRNX_DATE"
  ])
  card_col = _find_col_any(df, [
    "Card Number", "Card No", "Card", "CARD NUMBER", "CARD_NUM"
  ])
  amt_col = _find_col_any(df, [
    "Transaction in Processing Amount", "Processing Amount",
    "Amount", "AMOUNT", "Transaction Amount"
  ])

  if not date_col or not card_col or not amt_col:
    raise ValueError(
      "Seylan Google USD portal missing required columns. Need "
      "Transaction Date, Card Number, Transaction in Processing Amount. "
      f"Found columns: {list(df.columns)}"
    )

  out = pd.DataFrame({
    "txn_date_raw": df[date_col],
    "card_raw":     df[card_col],
    "amount":       df[amt_col],
  })

  raw_cols = list(df.columns)
  out["raw_cols"] = json.dumps(raw_cols)
  out["raw_json"] = df.apply(
    lambda r: json.dumps(
      {k: (None if pd.isna(v) else (v.item() if hasattr(v, "item") else v))
       for k, v in r.to_dict().items()},
      default=str
    ),
    axis=1
  )

  # ✅ Actual date for DB storage
  out["txn_date_norm"] = out["txn_date_raw"].apply(_norm_date)

  # ✅ Parse datetime: return (same_day_str, next_day_str, is_late_night)
  def _parse_dt_info(v):
    try:
      dt = pd.to_datetime(v, errors="coerce", dayfirst=False)
      if pd.isna(dt):
        dt = pd.to_datetime(v, errors="coerce", dayfirst=True)
      if pd.isna(dt):
        return ("", "", False)
      same = dt.strftime("%Y-%m-%d")
      nxt  = (dt + timedelta(days=1)).strftime("%Y-%m-%d")
      return (same, nxt, dt.hour >= 23)
    except Exception:
      return ("", "", False)

  dt_info = out["txn_date_raw"].apply(_parse_dt_info)
  out["same_date"]     = dt_info.apply(lambda x: x[0])
  out["next_date"]     = dt_info.apply(lambda x: x[1])
  out["is_late_night"] = dt_info.apply(lambda x: x[2])

  fl = out["card_raw"].apply(_card_first6_last1)
  out["card_first6"] = fl.apply(lambda x: x[0])
  out["card_last1"]  = fl.apply(lambda x: x[1])
  out["amount_norm"] = out["amount"].apply(_norm_amount)

  # Drop unusable rows
  out = out.loc[out["same_date"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["amount_norm"].notna()].copy()
  out = out.loc[out["card_first6"].astype(str).str.strip().ne("")].copy()

  # ✅ PRIMARY match key: same-day | first6 | last1 | amount
  out["match_key"] = out.apply(
    lambda r: f'{r["same_date"]}|{r["card_first6"]}|{r["card_last1"]}|{_amt_key(r["amount_norm"])}',
    axis=1
  )

  # ✅ ALT match key: next-day only for late-night rows (>= 23:00); else same as match_key
  out["alt_match_key"] = out.apply(
    lambda r: (
      f'{r["next_date"]}|{r["card_first6"]}|{r["card_last1"]}|{_amt_key(r["amount_norm"])}'
      if r["is_late_night"] else r["match_key"]
    ),
    axis=1
  )

  out["source_file"] = source_file

  return out[[
    "match_key",
    "alt_match_key",
    "txn_date_norm",
    "card_raw",
    "card_first6",
    "card_last1",
    "amount_norm",
    "source_file",
    "raw_cols",
    "raw_json",
  ]]


def prep_bank_seylan_mpgs_288(df: pd.DataFrame, source_file: str = "") -> pd.DataFrame:
  """
  Seylan / Google USD IPG — bank side.
  - Auto-detect header row (file may have title rows above TranDate/CardNumber/TransactionAmt).
  - Match key: date | card_first6 | card_last1 | amount
  """
  df = df.copy()

  # ✅ Auto-detect header if title rows are above the actual headers
  df = _reset_header_from_df(df, ["TranDate", "CardNumber", "TransactionAmt"])
  df = _drop_empty_rows(df)

  date_col = _find_col_any(df, [
    "TranDate", "TRANDATE", "Transaction Date", "Txn Date", "Date"
  ])
  card_col = _find_col_any(df, [
    "CardNumber", "CARDNUMBER", "Card Number", "Card No", "CARD_NUM"
  ])
  amt_col = _find_col_any(df, [
    "TransactionAmt", "TRANSACTIONAMT", "Transaction Amount", "Amount", "AMOUNT"
  ])

  if not date_col or not card_col or not amt_col:
    raise ValueError(
      "Seylan Google USD bank file missing required columns. "
      "Need TranDate, CardNumber, TransactionAmt. "
      f"Found columns: {list(df.columns)}"
    )

  out = pd.DataFrame({
    "txn_date_raw": df[date_col],
    "card_raw":     df[card_col],
    "amount":       df[amt_col],
  })

  raw_cols = list(df.columns)
  out["raw_cols"] = json.dumps(raw_cols)
  out["raw_json"] = df.apply(
    lambda r: json.dumps(
      {k: (None if pd.isna(v) else (v.item() if hasattr(v, "item") else v))
       for k, v in r.to_dict().items()},
      default=str
    ),
    axis=1
  )

  # ✅ Bank TranDate is day-first (DD/MM/YY, e.g. 01/06/26 = 1 June 2026).
  # Force day-first parsing so it matches the portal's ISO date.
  out["txn_date_norm"] = out["txn_date_raw"].apply(lambda v: _norm_date(v, dayfirst=True))

  fl = out["card_raw"].apply(_card_first6_last1)
  out["card_first6"] = fl.apply(lambda x: x[0])
  out["card_last1"]  = fl.apply(lambda x: x[1])
  out["amount_norm"] = out["amount"].apply(_norm_amount)

  # Drop unusable rows
  out = out.loc[out["txn_date_norm"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["amount_norm"].notna()].copy()
  out = out.loc[out["card_first6"].astype(str).str.strip().ne("")].copy()

  # ✅ MATCH KEY: date | first6 | last1 | amount
  out["match_key"] = out.apply(
    lambda r: f'{r["txn_date_norm"]}|{r["card_first6"]}|{r["card_last1"]}|{_amt_key(r["amount_norm"])}',
    axis=1
  )

  out["source_file"] = source_file

  return out[[
    "match_key",
    "txn_date_norm",
    "card_raw",
    "card_first6",
    "card_last1",
    "amount_norm",
    "source_file",
    "raw_cols",
    "raw_json",
  ]]


# ============================================================
# ✅ Sampath — GMV IPG
# Portal: Transaction Date | Transaction in Processing Amount
# Bank:   ADDED DATE | TRXN AMOUNT   (NET AMOUNT + COMMISSION stored for display)
# Match key: date (time ignored) | amount
#   Portal date e.g. "2026-06-15 00:00:00"; Bank date e.g. "6/15/26 9:27 PM"
#   -> both normalize to "2026-06-15".
# ============================================================

def _sampath_amount(v):
  """Parse an amount tolerant of thousands separators, then normalize to 2dp."""
  if v is None or pd.isna(v):
    return None
  return _norm_amount(str(v).replace(",", "").strip())


def prep_portal_sampath(df: pd.DataFrame, source_file: str = "") -> pd.DataFrame:
  """
  Sampath IPG GMV — portal side.
  - Auto-detect header row (file may have title rows above column names).
  - Match key: txn_date (date only, time ignored) | amount
  """
  df = df.copy()
  df = _reset_header_from_df(df, ["Gateway", "Transaction Date", "Transaction in Processing Amount"])
  df = _drop_empty_rows(df)

  # ✅ Filter Gateway = "Sampath Paycorp - Lanka QR" before reconciling
  gateway_col = _find_col_any(df, ["Gateway", "GATEWAY", "Payment Gateway"])
  if not gateway_col:
    raise ValueError(
      "Sampath portal missing Gateway column. "
      f"Found columns: {list(df.columns)}"
    )

  df = df.loc[
    df[gateway_col].astype(str).str.contains(
      r"sampath\s*paycorp\s*-\s*lanka\s*qr",
      case=False, na=False
    )
  ].copy()

  if df.empty:
    return pd.DataFrame(columns=[
      "match_key", "alt_match_key", "txn_date_norm", "card_raw",
      "amount_norm", "source_file", "raw_cols", "raw_json",
    ])

  date_col = _find_col_any(df, [
    "Transaction Date", "Txn Date", "Transaction_Date", "Date", "TRNX_DATE"
  ])
  amt_col = _find_col_any(df, [
    "Transaction in Processing Amount", "Processing Amount",
    "Amount", "AMOUNT", "Transaction Amount"
  ])

  if not date_col or not amt_col:
    raise ValueError(
      "Sampath portal file missing required columns. Need "
      "Transaction Date, Transaction in Processing Amount. "
      f"Found columns: {list(df.columns)}"
    )

  out = pd.DataFrame({
    "txn_date_raw": df[date_col],
    "amount":       df[amt_col],
  })

  out["raw_cols"] = json.dumps(list(df.columns))
  out["raw_json"] = df.apply(
    lambda r: json.dumps(
      {k: (None if pd.isna(v) else (v.item() if hasattr(v, "item") else v))
       for k, v in r.to_dict().items()},
      default=str
    ),
    axis=1
  )

  out["txn_date_norm"] = out["txn_date_raw"].apply(_norm_date)   # date only, time dropped
  out["amount_norm"]   = out["amount"].apply(_sampath_amount)
  out["card_raw"]      = ""

  # Drop unusable rows
  out = out.loc[out["txn_date_norm"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["amount_norm"].notna()].copy()

  # ✅ MATCH KEY: date | amount
  out["match_key"] = out.apply(
    lambda r: f'{r["txn_date_norm"]}|{_amt_key(r["amount_norm"])}',
    axis=1
  )
  out["alt_match_key"] = out["match_key"]
  out["source_file"]   = source_file

  return out[[
    "match_key",
    "alt_match_key",
    "txn_date_norm",
    "card_raw",
    "amount_norm",
    "source_file",
    "raw_cols",
    "raw_json",
  ]]


def prep_bank_sampath(df: pd.DataFrame, source_file: str = "") -> pd.DataFrame:
  """
  Sampath IPG GMV — bank side.
  - Auto-detect header row (file may have title rows above column names).
  - Match key: ADDED DATE (date only, time ignored) | TRXN AMOUNT
  - NET AMOUNT and COMMISSION are preserved in raw_json for display/export.
  - Bank date is month-first (e.g. "6/15/26 9:27 PM").
  """
  df = df.copy()
  df = _reset_header_from_df(df, ["ADDED DATE", "TRXN AMOUNT"])
  df = _drop_empty_rows(df)

  date_col = _find_col_any(df, [
    "ADDED DATE", "ADDED_DATE", "Added Date", "ADDEDDATE", "Transaction Date", "Date"
  ])
  amt_col = _find_col_any(df, [
    "TRXN AMOUNT", "TRXN_AMOUNT", "TRXNAMOUNT", "Trxn Amount",
    "Transaction Amount", "Amount", "AMOUNT"
  ])

  if not date_col or not amt_col:
    raise ValueError(
      "Sampath bank file missing required columns. Need "
      "ADDED DATE, TRXN AMOUNT. "
      f"Found columns: {list(df.columns)}"
    )

  out = pd.DataFrame({
    "txn_date_raw": df[date_col],
    "amount":       df[amt_col],
  })

  out["raw_cols"] = json.dumps(list(df.columns))
  out["raw_json"] = df.apply(
    lambda r: json.dumps(
      {k: (None if pd.isna(v) else (v.item() if hasattr(v, "item") else v))
       for k, v in r.to_dict().items()},
      default=str
    ),
    axis=1
  )

  # Bank date is month-first ("6/15/26 9:27 PM"); _norm_date tries month-first first.
  out["txn_date_norm"] = out["txn_date_raw"].apply(_norm_date)
  out["amount_norm"]   = out["amount"].apply(_sampath_amount)
  out["card_raw"]      = ""

  # Drop unusable rows
  out = out.loc[out["txn_date_norm"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["amount_norm"].notna()].copy()

  # ✅ MATCH KEY: date | amount
  out["match_key"] = out.apply(
    lambda r: f'{r["txn_date_norm"]}|{_amt_key(r["amount_norm"])}',
    axis=1
  )
  out["source_file"] = source_file

  return out[[
    "match_key",
    "txn_date_norm",
    "card_raw",
    "amount_norm",
    "source_file",
    "raw_cols",
    "raw_json",
  ]]


# ============================================================
# ✅ Seylan MPGS 250 — GMV IPG
# Portal: Gateway = "Seylan Bank - LKR"
#         Registered Name in {"Lanka Electricity Company (Pvt) Limited",
#                              "WEBXPAY (PRIVATE) LIMITED"}
# Match: Transaction Date | card_first6 | card_last1 | amount
# Bank:  TranDate | CardNumber | TransactionAmt
# Date tolerance: same-day primary; next-day alt for late-night (>= 23:00)
# ============================================================

def prep_portal_seylan_mpgs_250(df: pd.DataFrame, source_file: str = "") -> pd.DataFrame:
    """
    Seylan MPGS 250 IPG — portal side.
    - Auto-detect header row (file may have title rows above column names).
    - Filter Gateway = 'Seylan Bank - LKR'.
    - Filter Registered Name in {'Lanka Electricity Company (Pvt) Limited',
                                  'WEBXPAY (PRIVATE) LIMITED'}.
    - Primary match key:  same_date | card_first6 | card_last1 | amount
    - Alt match key (late-night only, time >= 23:00): next_date | ... (same-day tried first)
    """
    df = df.copy()

    # ✅ Auto-detect header if title rows are above the actual headers
    df = _reset_header_from_df(df, [
      "Gateway", "Registered Name", "Transaction Date", "Card Number",
      "Transaction in Processing Amount"
    ])
    df = _drop_empty_rows(df)

    # ✅ Find and filter by Gateway = "Seylan Bank - LKR"
    gateway_col = _find_col_any(df, ["Gateway", "GATEWAY", "Payment Gateway"])
    if not gateway_col:
        raise ValueError(
            "Seylan MPGS 250 portal missing Gateway column. "
            f"Found columns: {list(df.columns)}"
        )

    df = df.loc[
        df[gateway_col].astype(str).str.contains(
            r"seylan\s*bank\s*-\s*lkr",
            case=False, na=False
        )
    ].copy()

    if df.empty:
        return pd.DataFrame(columns=[
            "match_key", "alt_match_key", "txn_date_norm", "card_raw",
            "card_first6", "card_last1", "amount_norm", "source_file", "raw_cols", "raw_json",
        ])

    # ✅ Filter by Registered Name
    reg_col = _find_col_any(df, [
        "Registered Name", "REGISTERED NAME", "Merchant Name", "Name"
    ])
    if reg_col:
        _allowed_names = {
            "lanka electricity company (pvt) limited",
            "webxpay (private) limited",
        }
        df = df.loc[
            df[reg_col].astype(str).str.strip().str.lower().isin(_allowed_names)
        ].copy()

    if df.empty:
        return pd.DataFrame(columns=[
            "match_key", "alt_match_key", "txn_date_norm", "card_raw",
            "card_first6", "card_last1", "amount_norm", "source_file", "raw_cols", "raw_json",
        ])

    date_col = _find_col_any(df, [
        "Transaction Date", "Txn Date", "Transaction_Date", "Date", "TRNX_DATE"
    ])
    card_col = _find_col_any(df, [
        "Card Number", "Card No", "Card", "CARD NUMBER", "CARD_NUM"
    ])
    amt_col = _find_col_any(df, [
        "Transaction in Processing Amount", "Processing Amount",
        "Amount", "AMOUNT", "Transaction Amount"
    ])

    if not date_col or not card_col or not amt_col:
        raise ValueError(
            "Seylan MPGS 250 portal missing required columns. Need "
            "Transaction Date, Card Number, Transaction in Processing Amount. "
            f"Found columns: {list(df.columns)}"
        )

    out = pd.DataFrame({
        "txn_date_raw": df[date_col].values,
        "card_raw":     df[card_col].values,
        "amount":       df[amt_col].values,
    })

    raw_cols = list(df.columns)
    out["raw_cols"] = json.dumps(raw_cols)
    out["raw_json"] = df.apply(
        lambda r: json.dumps(
            {k: (None if pd.isna(v) else (v.item() if hasattr(v, "item") else v))
             for k, v in r.to_dict().items()},
            default=str
        ),
        axis=1
    ).values

    # ✅ Actual date for DB storage
    out["txn_date_norm"] = out["txn_date_raw"].apply(_norm_date)

    # ✅ Parse datetime: return (same_day_str, next_day_str, is_late_night)
    def _parse_dt_info(v):
        try:
            dt = pd.to_datetime(v, errors="coerce", dayfirst=False)
            if pd.isna(dt):
                dt = pd.to_datetime(v, errors="coerce", dayfirst=True)
            if pd.isna(dt):
                return ("", "", False)
            same = dt.strftime("%Y-%m-%d")
            nxt  = (dt + timedelta(days=1)).strftime("%Y-%m-%d")
            return (same, nxt, dt.hour >= 23)
        except Exception:
            return ("", "", False)

    dt_info = out["txn_date_raw"].apply(_parse_dt_info)
    out["same_date"]     = dt_info.apply(lambda x: x[0])
    out["next_date"]     = dt_info.apply(lambda x: x[1])
    out["is_late_night"] = dt_info.apply(lambda x: x[2])

    fl = out["card_raw"].apply(_card_first6_last1)
    out["card_first6"] = fl.apply(lambda x: x[0])
    out["card_last1"]  = fl.apply(lambda x: x[1])
    out["amount_norm"] = out["amount"].apply(_norm_amount)

    # Drop unusable rows
    out = out.loc[out["same_date"].astype(str).str.strip().ne("")].copy()
    out = out.loc[out["amount_norm"].notna()].copy()
    out = out.loc[out["card_first6"].astype(str).str.strip().ne("")].copy()

    # ✅ PRIMARY match key: same-day | first6 | last3 | amount
    out["match_key"] = out.apply(
        lambda r: f'{r["same_date"]}|{r["card_first6"]}|{r["card_last1"]}|{_amt_key(r["amount_norm"])}',
        axis=1
    )

    # ✅ ALT match key: next-day only for late-night rows (>= 23:00); else same as match_key
    out["alt_match_key"] = out.apply(
        lambda r: (
            f'{r["next_date"]}|{r["card_first6"]}|{r["card_last1"]}|{_amt_key(r["amount_norm"])}'
            if r["is_late_night"] else r["match_key"]
        ),
        axis=1
    )

    out["source_file"] = source_file

    return out[[
        "match_key",
        "alt_match_key",
        "txn_date_norm",
        "card_raw",
        "card_first6",
        "card_last1",
        "amount_norm",
        "source_file",
        "raw_cols",
        "raw_json",
    ]]


def prep_bank_seylan_mpgs_250(df: pd.DataFrame, source_file: str = "") -> pd.DataFrame:
    """
    Seylan MPGS 250 IPG — bank side.
    - Auto-detect header row (file may have title rows above TranDate/CardNumber/TransactionAmt).
    - Match key: date | card_first6 | card_last1 | amount
    """
    df = df.copy()

    # ✅ Auto-detect header if title rows are above the actual headers
    df = _reset_header_from_df(df, ["TranDate", "CardNumber", "TransactionAmt"])
    df = _drop_empty_rows(df)

    date_col = _find_col_any(df, [
        "TranDate", "TRANDATE", "Transaction Date", "Txn Date", "Date"
    ])
    card_col = _find_col_any(df, [
        "CardNumber", "CARDNUMBER", "Card Number", "Card No", "CARD_NUM"
    ])
    amt_col = _find_col_any(df, [
        "TransactionAmt", "TRANSACTIONAMT", "Transaction Amount", "Amount", "AMOUNT"
    ])

    if not date_col or not card_col or not amt_col:
        raise ValueError(
            "Seylan MPGS 250 bank file missing required columns. "
            "Need TranDate, CardNumber, TransactionAmt. "
            f"Found columns: {list(df.columns)}"
        )

    out = pd.DataFrame({
        "txn_date_raw": df[date_col].values,
        "card_raw":     df[card_col].values,
        "amount":       df[amt_col].values,
    })

    raw_cols = list(df.columns)
    out["raw_cols"] = json.dumps(raw_cols)
    out["raw_json"] = df.apply(
        lambda r: json.dumps(
            {k: (None if pd.isna(v) else (v.item() if hasattr(v, "item") else v))
             for k, v in r.to_dict().items()},
            default=str
        ),
        axis=1
    ).values

    # ✅ Bank TranDate is day-first (DD/MM/YY, e.g. 01/06/26 = 1 June 2026).
    # Force day-first parsing so it matches the portal's ISO date.
    out["txn_date_norm"] = out["txn_date_raw"].apply(lambda v: _norm_date(v, dayfirst=True))

    fl = out["card_raw"].apply(_card_first6_last1)
    out["card_first6"] = fl.apply(lambda x: x[0])
    out["card_last1"]  = fl.apply(lambda x: x[1])
    out["amount_norm"] = out["amount"].apply(_norm_amount)

    # Drop unusable rows
    out = out.loc[out["txn_date_norm"].astype(str).str.strip().ne("")].copy()
    out = out.loc[out["amount_norm"].notna()].copy()
    out = out.loc[out["card_first6"].astype(str).str.strip().ne("")].copy()

    # ✅ MATCH KEY: date | first6 | last3 | amount
    out["match_key"] = out.apply(
        lambda r: f'{r["txn_date_norm"]}|{r["card_first6"]}|{r["card_last1"]}|{_amt_key(r["amount_norm"])}',
        axis=1
    )

    out["source_file"] = source_file

    return out[[
        "match_key",
        "txn_date_norm",
        "card_raw",
        "card_first6",
        "card_last1",
        "amount_norm",
        "source_file",
        "raw_cols",
        "raw_json",
    ]]


# ============================================================
# ✅ Seylan MPGS 251 — GMV IPG
# Portal: Gateway contains "Seylan" AND "LKR"
#         EXCEPT "Seylan Bank SLT - LKR"
#         AND for "Seylan Bank - LKR": exclude rows where
#           Registered Name in {"Lanka Electricity Company (Pvt) Limited",
#                                "WEBXPAY (PRIVATE) LIMITED"}
#           (those rows belong to MPGS 250)
# Match: Transaction Date | card_first6 | card_last1 | amount
# Bank:  TranDate | CardNumber | TransactionAmt
# Date tolerance: same-day primary; next-day alt for late-night (>= 23:00)
# ============================================================

def prep_portal_seylan_mpgs_251(df: pd.DataFrame, source_file: str = "") -> pd.DataFrame:
    """
    Seylan MPGS 251 IPG — portal side.
    - Auto-detect header row.
    - Filter Gateway: contains 'Seylan' AND 'LKR', EXCEPT 'Seylan Bank SLT - LKR'.
    - For 'Seylan Bank - LKR' rows: exclude Registered Name in
        {'Lanka Electricity Company (Pvt) Limited', 'WEBXPAY (PRIVATE) LIMITED'}
        (those are handled by MPGS 250).
    - Primary match key:  same_date | card_first6 | card_last1 | amount
    - Alt match key (late-night only, time >= 23:00): next_date | ...
    """
    df = df.copy()

    # ✅ Auto-detect header if title rows are above the actual headers
    df = _reset_header_from_df(df, [
        "Gateway", "Registered Name", "Transaction Date", "Card Number",
        "Transaction in Processing Amount"
    ])
    df = _drop_empty_rows(df)

    # ✅ Find Gateway column
    gateway_col = _find_col_any(df, ["Gateway", "GATEWAY", "Payment Gateway"])
    if not gateway_col:
        raise ValueError(
            "Seylan MPGS 251 portal missing Gateway column. "
            f"Found columns: {list(df.columns)}"
        )

    gw = df[gateway_col].astype(str)

    # Step 1: keep rows where Gateway contains "Seylan" AND "LKR" (case-insensitive)
    mask_seylan_lkr = (
        gw.str.contains(r"seylan", case=False, na=False) &
        gw.str.contains(r"lkr", case=False, na=False)
    )
    # Step 2: exclude "Seylan Bank SLT - LKR" rows
    mask_exclude_slt = gw.str.contains(r"seylan\s*bank\s*slt\s*-\s*lkr", case=False, na=False)

    df = df.loc[mask_seylan_lkr & ~mask_exclude_slt].copy()

    if df.empty:
        return pd.DataFrame(columns=[
            "match_key", "alt_match_key", "txn_date_norm", "card_raw",
            "card_first6", "card_last1", "amount_norm", "source_file", "raw_cols", "raw_json",
        ])

    # Step 3: for rows where Gateway = "Seylan Bank - LKR", exclude the two MPGS 250 names
    reg_col = _find_col_any(df, [
        "Registered Name", "REGISTERED NAME", "Merchant Name", "Name"
    ])
    if reg_col:
        _mpgs250_names = {
            "lanka electricity company (pvt) limited",
            "webxpay (private) limited",
        }
        gw2 = df[gateway_col].astype(str)
        is_seylan_bank_lkr = gw2.str.contains(r"seylan\s*bank\s*-\s*lkr", case=False, na=False)
        reg_norm = df[reg_col].astype(str).str.strip().str.lower()
        is_mpgs250_name = reg_norm.isin(_mpgs250_names)
        # Exclude rows that are both "Seylan Bank - LKR" AND one of the MPGS 250 names
        df = df.loc[~(is_seylan_bank_lkr & is_mpgs250_name)].copy()

    if df.empty:
        return pd.DataFrame(columns=[
            "match_key", "alt_match_key", "txn_date_norm", "card_raw",
            "card_first6", "card_last1", "amount_norm", "source_file", "raw_cols", "raw_json",
        ])

    date_col = _find_col_any(df, [
        "Transaction Date", "Txn Date", "Transaction_Date", "Date", "TRNX_DATE"
    ])
    card_col = _find_col_any(df, [
        "Card Number", "Card No", "Card", "CARD NUMBER", "CARD_NUM"
    ])
    amt_col = _find_col_any(df, [
        "Transaction in Processing Amount", "Processing Amount",
        "Amount", "AMOUNT", "Transaction Amount"
    ])

    if not date_col or not card_col or not amt_col:
        raise ValueError(
            "Seylan MPGS 251 portal missing required columns. Need "
            "Transaction Date, Card Number, Transaction in Processing Amount. "
            f"Found columns: {list(df.columns)}"
        )

    out = pd.DataFrame({
        "txn_date_raw": df[date_col].values,
        "card_raw":     df[card_col].values,
        "amount":       df[amt_col].values,
    })

    raw_cols = list(df.columns)
    out["raw_cols"] = json.dumps(raw_cols)
    out["raw_json"] = df.apply(
        lambda r: json.dumps(
            {k: (None if pd.isna(v) else (v.item() if hasattr(v, "item") else v))
             for k, v in r.to_dict().items()},
            default=str
        ),
        axis=1
    ).values

    out["txn_date_norm"] = out["txn_date_raw"].apply(_norm_date)

    def _parse_dt_info(v):
        try:
            dt = pd.to_datetime(v, errors="coerce", dayfirst=False)
            if pd.isna(dt):
                dt = pd.to_datetime(v, errors="coerce", dayfirst=True)
            if pd.isna(dt):
                return ("", "", False)
            same = dt.strftime("%Y-%m-%d")
            nxt  = (dt + timedelta(days=1)).strftime("%Y-%m-%d")
            return (same, nxt, dt.hour >= 23)
        except Exception:
            return ("", "", False)

    dt_info = out["txn_date_raw"].apply(_parse_dt_info)
    out["same_date"]     = dt_info.apply(lambda x: x[0])
    out["next_date"]     = dt_info.apply(lambda x: x[1])
    out["is_late_night"] = dt_info.apply(lambda x: x[2])

    fl = out["card_raw"].apply(_card_first6_last1)
    out["card_first6"] = fl.apply(lambda x: x[0])
    out["card_last1"]  = fl.apply(lambda x: x[1])
    out["amount_norm"] = out["amount"].apply(_norm_amount)

    # Drop unusable rows
    out = out.loc[out["same_date"].astype(str).str.strip().ne("")].copy()
    out = out.loc[out["amount_norm"].notna()].copy()
    out = out.loc[out["card_first6"].astype(str).str.strip().ne("")].copy()

    # ✅ PRIMARY match key: same-day | first6 | last3 | amount
    out["match_key"] = out.apply(
        lambda r: f'{r["same_date"]}|{r["card_first6"]}|{r["card_last1"]}|{_amt_key(r["amount_norm"])}',
        axis=1
    )

    # ✅ ALT match key: next-day only for late-night rows (>= 23:00); else same as match_key
    out["alt_match_key"] = out.apply(
        lambda r: (
            f'{r["next_date"]}|{r["card_first6"]}|{r["card_last1"]}|{_amt_key(r["amount_norm"])}'
            if r["is_late_night"] else r["match_key"]
        ),
        axis=1
    )

    out["source_file"] = source_file

    return out[[
        "match_key",
        "alt_match_key",
        "txn_date_norm",
        "card_raw",
        "card_first6",
        "card_last1",
        "amount_norm",
        "source_file",
        "raw_cols",
        "raw_json",
    ]]


def prep_bank_seylan_mpgs_251(df: pd.DataFrame, source_file: str = "") -> pd.DataFrame:
    """
    Seylan MPGS 251 IPG — bank side.
    Identical format to MPGS 250 bank: TranDate | CardNumber | TransactionAmt.
    """
    df = df.copy()

    df = _reset_header_from_df(df, ["TranDate", "CardNumber", "TransactionAmt"])
    df = _drop_empty_rows(df)

    date_col = _find_col_any(df, [
        "TranDate", "TRANDATE", "Transaction Date", "Txn Date", "Date"
    ])
    card_col = _find_col_any(df, [
        "CardNumber", "CARDNUMBER", "Card Number", "Card No", "CARD_NUM"
    ])
    amt_col = _find_col_any(df, [
        "TransactionAmt", "TRANSACTIONAMT", "Transaction Amount", "Amount", "AMOUNT"
    ])

    if not date_col or not card_col or not amt_col:
        raise ValueError(
            "Seylan MPGS 251 bank file missing required columns. "
            "Need TranDate, CardNumber, TransactionAmt. "
            f"Found columns: {list(df.columns)}"
        )

    out = pd.DataFrame({
        "txn_date_raw": df[date_col].values,
        "card_raw":     df[card_col].values,
        "amount":       df[amt_col].values,
    })

    raw_cols = list(df.columns)
    out["raw_cols"] = json.dumps(raw_cols)
    out["raw_json"] = df.apply(
        lambda r: json.dumps(
            {k: (None if pd.isna(v) else (v.item() if hasattr(v, "item") else v))
             for k, v in r.to_dict().items()},
            default=str
        ),
        axis=1
    ).values

    # ✅ Bank TranDate is day-first (DD/MM/YY, e.g. 01/06/26 = 1 June 2026).
    # Force day-first parsing so it matches the portal's ISO date.
    out["txn_date_norm"] = out["txn_date_raw"].apply(lambda v: _norm_date(v, dayfirst=True))

    fl = out["card_raw"].apply(_card_first6_last1)
    out["card_first6"] = fl.apply(lambda x: x[0])
    out["card_last1"]  = fl.apply(lambda x: x[1])
    out["amount_norm"] = out["amount"].apply(_norm_amount)

    out = out.loc[out["txn_date_norm"].astype(str).str.strip().ne("")].copy()
    out = out.loc[out["amount_norm"].notna()].copy()
    out = out.loc[out["card_first6"].astype(str).str.strip().ne("")].copy()

    out["match_key"] = out.apply(
        lambda r: f'{r["txn_date_norm"]}|{r["card_first6"]}|{r["card_last1"]}|{_amt_key(r["amount_norm"])}',
        axis=1
    )

    out["source_file"] = source_file

    return out[[
        "match_key",
        "txn_date_norm",
        "card_raw",
        "card_first6",
        "card_last1",
        "amount_norm",
        "source_file",
        "raw_cols",
        "raw_json",
    ]]


# ============================================================
# ✅ Seylan MPGS 313 IPG (GMV)
# Portal: Gateway = "Google Pay - LKR (MPGS)"
# Match: Transaction Date | card_first6 | card_last1 | amount
# Bank:  TranDate | CardNumber | TransactionAmt
# Date tolerance: same-day primary; next-day alt for late-night (>= 23:00)
# ============================================================

def prep_portal_seylan_mpgs_313(df: pd.DataFrame, source_file: str = "") -> pd.DataFrame:
    """
    Seylan MPGS 313 IPG — portal side.
    - Auto-detect header row (file may have title rows above column names).
    - Filter Gateway = 'Google Pay - LKR (MPGS)'.
    - Primary match key:  same_date | card_first6 | card_last1 | amount
    - Alt match key (late-night only, time >= 23:00): next_date | ... (same-day tried first)
    """
    df = df.copy()

    # ✅ Auto-detect header if title rows are above the actual headers
    df = _reset_header_from_df(df, [
      "Gateway", "Transaction Date", "Card Number",
      "Transaction in Processing Amount"
    ])
    df = _drop_empty_rows(df)

    # ✅ Find and filter by Gateway = "Google Pay - LKR (MPGS)"
    gateway_col = _find_col_any(df, ["Gateway", "GATEWAY", "Payment Gateway"])
    if not gateway_col:
        raise ValueError(
            "Seylan MPGS 313 portal missing Gateway column. "
            f"Found columns: {list(df.columns)}"
        )

    df = df.loc[
        df[gateway_col].astype(str).str.contains(
            r"google\s*pay\s*-\s*lkr\s*\(mpgs\)",
            case=False, na=False
        )
    ].copy()

    if df.empty:
        return pd.DataFrame(columns=[
            "match_key", "alt_match_key", "txn_date_norm", "card_raw",
            "card_first6", "card_last1", "amount_norm", "source_file", "raw_cols", "raw_json",
        ])

    date_col = _find_col_any(df, [
        "Transaction Date", "Txn Date", "Transaction_Date", "Date", "TRNX_DATE"
    ])
    card_col = _find_col_any(df, [
        "Card Number", "Card No", "Card", "CARD NUMBER", "CARD_NUM"
    ])
    amt_col = _find_col_any(df, [
        "Transaction in Processing Amount", "Processing Amount",
        "Amount", "AMOUNT", "Transaction Amount"
    ])

    if not date_col or not card_col or not amt_col:
        raise ValueError(
            "Seylan MPGS 313 portal missing required columns. Need "
            "Transaction Date, Card Number, Transaction in Processing Amount. "
            f"Found columns: {list(df.columns)}"
        )

    out = pd.DataFrame({
        "txn_date_raw": df[date_col].values,
        "card_raw":     df[card_col].values,
        "amount":       df[amt_col].values,
    })

    raw_cols = list(df.columns)
    out["raw_cols"] = json.dumps(raw_cols)
    out["raw_json"] = df.apply(
        lambda r: json.dumps(
            {k: (None if pd.isna(v) else (v.item() if hasattr(v, "item") else v))
             for k, v in r.to_dict().items()},
            default=str
        ),
        axis=1
    ).values

    # ✅ Actual date for DB storage
    out["txn_date_norm"] = out["txn_date_raw"].apply(_norm_date)

    # ✅ Parse datetime: return (same_day_str, next_day_str, is_late_night)
    def _parse_dt_info_313(v):
        try:
            dt = pd.to_datetime(v, errors="coerce", dayfirst=False)
            if pd.isna(dt):
                dt = pd.to_datetime(v, errors="coerce", dayfirst=True)
            if pd.isna(dt):
                return ("", "", False)
            same = dt.strftime("%Y-%m-%d")
            nxt  = (dt + timedelta(days=1)).strftime("%Y-%m-%d")
            return (same, nxt, dt.hour >= 23)
        except Exception:
            return ("", "", False)

    dt_info = out["txn_date_raw"].apply(_parse_dt_info_313)
    out["same_date"]     = dt_info.apply(lambda x: x[0])
    out["next_date"]     = dt_info.apply(lambda x: x[1])
    out["is_late_night"] = dt_info.apply(lambda x: x[2])

    fl = out["card_raw"].apply(_card_first6_last1)
    out["card_first6"] = fl.apply(lambda x: x[0])
    out["card_last1"]  = fl.apply(lambda x: x[1])
    out["amount_norm"] = out["amount"].apply(_norm_amount)

    # Drop unusable rows
    out = out.loc[out["same_date"].astype(str).str.strip().ne("")].copy()
    out = out.loc[out["amount_norm"].notna()].copy()
    out = out.loc[out["card_first6"].astype(str).str.strip().ne("")].copy()

    # ✅ PRIMARY match key: same-day | first6 | last3 | amount
    out["match_key"] = out.apply(
        lambda r: f'{r["same_date"]}|{r["card_first6"]}|{r["card_last1"]}|{_amt_key(r["amount_norm"])}',
        axis=1
    )

    # ✅ ALT match key: next-day only for late-night rows (>= 23:00); else same as match_key
    out["alt_match_key"] = out.apply(
        lambda r: (
            f'{r["next_date"]}|{r["card_first6"]}|{r["card_last1"]}|{_amt_key(r["amount_norm"])}'
            if r["is_late_night"] else r["match_key"]
        ),
        axis=1
    )

    out["source_file"] = source_file

    return out[[
        "match_key",
        "alt_match_key",
        "txn_date_norm",
        "card_raw",
        "card_first6",
        "card_last1",
        "amount_norm",
        "source_file",
        "raw_cols",
        "raw_json",
    ]]


def prep_bank_seylan_mpgs_313(df: pd.DataFrame, source_file: str = "") -> pd.DataFrame:
    """
    Seylan MPGS 313 IPG — bank side.
    - Auto-detect header row (file may have title rows above TranDate/CardNumber/TransactionAmt).
    - Match key: date | card_first6 | card_last1 | amount
    """
    df = df.copy()

    df = _reset_header_from_df(df, ["TranDate", "CardNumber", "TransactionAmt"])
    df = _drop_empty_rows(df)

    date_col = _find_col_any(df, [
        "TranDate", "TRANDATE", "Transaction Date", "Txn Date", "Date"
    ])
    card_col = _find_col_any(df, [
        "CardNumber", "CARDNUMBER", "Card Number", "Card No", "CARD_NUM"
    ])
    amt_col = _find_col_any(df, [
        "TransactionAmt", "TRANSACTIONAMT", "Transaction Amount", "Amount", "AMOUNT"
    ])

    if not date_col or not card_col or not amt_col:
        raise ValueError(
            "Seylan MPGS 313 bank file missing required columns. "
            "Need TranDate, CardNumber, TransactionAmt. "
            f"Found columns: {list(df.columns)}"
        )

    out = pd.DataFrame({
        "txn_date_raw": df[date_col].values,
        "card_raw":     df[card_col].values,
        "amount":       df[amt_col].values,
    })

    raw_cols = list(df.columns)
    out["raw_cols"] = json.dumps(raw_cols)
    out["raw_json"] = df.apply(
        lambda r: json.dumps(
            {k: (None if pd.isna(v) else (v.item() if hasattr(v, "item") else v))
             for k, v in r.to_dict().items()},
            default=str
        ),
        axis=1
    ).values

    # ✅ Bank TranDate is day-first (DD/MM/YY, e.g. 01/06/26 = 1 June 2026).
    # Force day-first parsing so it matches the portal's ISO date.
    out["txn_date_norm"] = out["txn_date_raw"].apply(lambda v: _norm_date(v, dayfirst=True))

    fl = out["card_raw"].apply(_card_first6_last1)
    out["card_first6"] = fl.apply(lambda x: x[0])
    out["card_last1"]  = fl.apply(lambda x: x[1])
    out["amount_norm"] = out["amount"].apply(_norm_amount)

    out = out.loc[out["txn_date_norm"].astype(str).str.strip().ne("")].copy()
    out = out.loc[out["amount_norm"].notna()].copy()
    out = out.loc[out["card_first6"].astype(str).str.strip().ne("")].copy()

    out["match_key"] = out.apply(
        lambda r: f'{r["txn_date_norm"]}|{r["card_first6"]}|{r["card_last1"]}|{_amt_key(r["amount_norm"])}',
        axis=1
    )

    out["source_file"] = source_file

    return out[[
        "match_key",
        "txn_date_norm",
        "card_raw",
        "card_first6",
        "card_last1",
        "amount_norm",
        "source_file",
        "raw_cols",
        "raw_json",
    ]]


# ============================================================
# ✅ Seylan MPGS 326 IPG (GMV)
# Portal: Gateway in {"Seylan Bank SLT - LKR", "Google Pay SLT - LKR"}
# Match: Transaction Date | card_first6 | card_last1 | amount
# Bank:  TranDate | CardNumber | TransactionAmt
# Date tolerance: same-day primary; next-day alt for late-night (>= 23:00)
# ============================================================

def prep_portal_seylan_mpgs_326(df: pd.DataFrame, source_file: str = "") -> pd.DataFrame:
    """
    Seylan MPGS 326 IPG — portal side.
    - Auto-detect header row (file may have title rows above column names).
    - Filter Gateway in {'Seylan Bank SLT - LKR', 'Google Pay SLT - LKR'}.
    - Primary match key:  same_date | card_first6 | card_last1 | amount
    - Alt match key (late-night only, time >= 23:00): next_date | ... (same-day tried first)
    """
    df = df.copy()

    # ✅ Auto-detect header if title rows are above the actual headers
    df = _reset_header_from_df(df, [
      "Gateway", "Transaction Date", "Card Number",
      "Transaction in Processing Amount"
    ])
    df = _drop_empty_rows(df)

    # ✅ Find and filter by Gateway in {"Seylan Bank SLT - LKR", "Google Pay SLT - LKR"}
    gateway_col = _find_col_any(df, ["Gateway", "GATEWAY", "Payment Gateway"])
    if not gateway_col:
        raise ValueError(
            "Seylan MPGS 326 portal missing Gateway column. "
            f"Found columns: {list(df.columns)}"
        )

    gw = df[gateway_col].astype(str)
    mask = (
        gw.str.contains(r"seylan\s*bank\s*slt\s*-\s*lkr", case=False, na=False) |
        gw.str.contains(r"google\s*pay\s*slt\s*-\s*lkr", case=False, na=False)
    )
    df = df.loc[mask].copy()

    if df.empty:
        return pd.DataFrame(columns=[
            "match_key", "alt_match_key", "txn_date_norm", "card_raw",
            "card_first6", "card_last1", "amount_norm", "source_file", "raw_cols", "raw_json",
        ])

    date_col = _find_col_any(df, [
        "Transaction Date", "Txn Date", "Transaction_Date", "Date", "TRNX_DATE"
    ])
    card_col = _find_col_any(df, [
        "Card Number", "Card No", "Card", "CARD NUMBER", "CARD_NUM"
    ])
    amt_col = _find_col_any(df, [
        "Transaction in Processing Amount", "Processing Amount",
        "Amount", "AMOUNT", "Transaction Amount"
    ])

    if not date_col or not card_col or not amt_col:
        raise ValueError(
            "Seylan MPGS 326 portal missing required columns. Need "
            "Transaction Date, Card Number, Transaction in Processing Amount. "
            f"Found columns: {list(df.columns)}"
        )

    out = pd.DataFrame({
        "txn_date_raw": df[date_col].values,
        "card_raw":     df[card_col].values,
        "amount":       df[amt_col].values,
    })

    raw_cols = list(df.columns)
    out["raw_cols"] = json.dumps(raw_cols)
    out["raw_json"] = df.apply(
        lambda r: json.dumps(
            {k: (None if pd.isna(v) else (v.item() if hasattr(v, "item") else v))
             for k, v in r.to_dict().items()},
            default=str
        ),
        axis=1
    ).values

    # ✅ Actual date for DB storage
    out["txn_date_norm"] = out["txn_date_raw"].apply(_norm_date)

    # ✅ Parse datetime: return (same_day_str, next_day_str, is_late_night)
    def _parse_dt_info_326(v):
        try:
            dt = pd.to_datetime(v, errors="coerce", dayfirst=False)
            if pd.isna(dt):
                dt = pd.to_datetime(v, errors="coerce", dayfirst=True)
            if pd.isna(dt):
                return ("", "", False)
            same = dt.strftime("%Y-%m-%d")
            nxt  = (dt + timedelta(days=1)).strftime("%Y-%m-%d")
            return (same, nxt, dt.hour >= 23)
        except Exception:
            return ("", "", False)

    dt_info = out["txn_date_raw"].apply(_parse_dt_info_326)
    out["same_date"]     = dt_info.apply(lambda x: x[0])
    out["next_date"]     = dt_info.apply(lambda x: x[1])
    out["is_late_night"] = dt_info.apply(lambda x: x[2])

    fl = out["card_raw"].apply(_card_first6_last1)
    out["card_first6"] = fl.apply(lambda x: x[0])
    out["card_last1"]  = fl.apply(lambda x: x[1])
    out["amount_norm"] = out["amount"].apply(_norm_amount)

    # Drop unusable rows
    out = out.loc[out["same_date"].astype(str).str.strip().ne("")].copy()
    out = out.loc[out["amount_norm"].notna()].copy()
    out = out.loc[out["card_first6"].astype(str).str.strip().ne("")].copy()

    # ✅ PRIMARY match key: same-day | first6 | last3 | amount
    out["match_key"] = out.apply(
        lambda r: f'{r["same_date"]}|{r["card_first6"]}|{r["card_last1"]}|{_amt_key(r["amount_norm"])}',
        axis=1
    )

    # ✅ ALT match key: next-day only for late-night rows (>= 23:00); else same as match_key
    out["alt_match_key"] = out.apply(
        lambda r: (
            f'{r["next_date"]}|{r["card_first6"]}|{r["card_last1"]}|{_amt_key(r["amount_norm"])}'
            if r["is_late_night"] else r["match_key"]
        ),
        axis=1
    )

    out["source_file"] = source_file

    return out[[
        "match_key",
        "alt_match_key",
        "txn_date_norm",
        "card_raw",
        "card_first6",
        "card_last1",
        "amount_norm",
        "source_file",
        "raw_cols",
        "raw_json",
    ]]


def prep_bank_seylan_mpgs_326(df: pd.DataFrame, source_file: str = "") -> pd.DataFrame:
    """
    Seylan MPGS 326 IPG — bank side.
    - Auto-detect header row (file may have title rows above TranDate/CardNumber/TransactionAmt).
    - Match key: date | card_first6 | card_last1 | amount
    """
    df = df.copy()

    df = _reset_header_from_df(df, ["TranDate", "CardNumber", "TransactionAmt"])
    df = _drop_empty_rows(df)

    date_col = _find_col_any(df, [
        "TranDate", "TRANDATE", "Transaction Date", "Txn Date", "Date"
    ])
    card_col = _find_col_any(df, [
        "CardNumber", "CARDNUMBER", "Card Number", "Card No", "CARD_NUM"
    ])
    amt_col = _find_col_any(df, [
        "TransactionAmt", "TRANSACTIONAMT", "Transaction Amount", "Amount", "AMOUNT"
    ])

    if not date_col or not card_col or not amt_col:
        raise ValueError(
            "Seylan MPGS 326 bank file missing required columns. "
            "Need TranDate, CardNumber, TransactionAmt. "
            f"Found columns: {list(df.columns)}"
        )

    out = pd.DataFrame({
        "txn_date_raw": df[date_col].values,
        "card_raw":     df[card_col].values,
        "amount":       df[amt_col].values,
    })

    raw_cols = list(df.columns)
    out["raw_cols"] = json.dumps(raw_cols)
    out["raw_json"] = df.apply(
        lambda r: json.dumps(
            {k: (None if pd.isna(v) else (v.item() if hasattr(v, "item") else v))
             for k, v in r.to_dict().items()},
            default=str
        ),
        axis=1
    ).values

    # ✅ Bank TranDate is day-first (DD/MM/YY, e.g. 01/06/26 = 1 June 2026).
    # Force day-first parsing so it matches the portal's ISO date.
    out["txn_date_norm"] = out["txn_date_raw"].apply(lambda v: _norm_date(v, dayfirst=True))

    fl = out["card_raw"].apply(_card_first6_last1)
    out["card_first6"] = fl.apply(lambda x: x[0])
    out["card_last1"]  = fl.apply(lambda x: x[1])
    out["amount_norm"] = out["amount"].apply(_norm_amount)

    out = out.loc[out["txn_date_norm"].astype(str).str.strip().ne("")].copy()
    out = out.loc[out["amount_norm"].notna()].copy()
    out = out.loc[out["card_first6"].astype(str).str.strip().ne("")].copy()

    out["match_key"] = out.apply(
        lambda r: f'{r["txn_date_norm"]}|{r["card_first6"]}|{r["card_last1"]}|{_amt_key(r["amount_norm"])}',
        axis=1
    )

    out["source_file"] = source_file

    return out[[
        "match_key",
        "txn_date_norm",
        "card_raw",
        "card_first6",
        "card_last1",
        "amount_norm",
        "source_file",
        "raw_cols",
        "raw_json",
    ]]


# ============================================================
# ✅ Seylan MPGS Revenue (ALL 5 banks from one commission report)
# ============================================================

def prep_bank_seylan_mpgs_revenue_commission_report(
  df: pd.DataFrame,
  *,
  source_file: str = ""
) -> pd.DataFrame:
  """
  Seylan MPGS commission report - processes revenue for all 5 MPGS banks at once.

  Uses EXACT SAME gateway filtering as GMV portal prep functions:
    - MPGS 250: Gateway = "Seylan Bank - LKR" + Merchant Name in {LECO, WEBXPAY}
    - MPGS 288: Gateway = "Seylan Bank - USD" OR "Google Pay - USD"
    - MPGS 251: Gateway contains "Seylan" AND "LKR", except SLT and MPGS 250 merchants
    - MPGS 326: Gateway = "Seylan Bank SLT - LKR" OR "Google Pay SLT - LKR"
    - MPGS 313: Gateway = "Google Pay - LKR (MPGS)"

  Required columns:
    - Gateway
    - Transaction Date
    - Card Number
    - Transaction Amount
    - MDR Rate
    - Cost Rate

  Revenue calculation (4 decimal precision internally):
    - MDR Amount = Transaction Amount * MDR Rate / 100
    - Bank Cost = Transaction Amount * Cost Rate / 100
    - Revenue = MDR Amount - Bank Cost

  Match key: date | card_first6 | card_last1 | amount

  Returns DataFrame with MPGS_BANK column indicating which bank each row belongs to.
  """
  df = df.copy()
  df = _drop_empty_rows(df)

  # Normalize column names to handle extra whitespace
  df.columns = [' '.join(col.split()) for col in df.columns]

  # Find Gateway column
  c_gateway = _find_col_any(df, ["Gateway", "GATEWAY", "Payment Gateway", "PAYMENT GATEWAY"])
  if not c_gateway:
    raise ValueError(
      "Seylan MPGS commission report missing Gateway column. "
      f"Found columns: {list(df.columns)}"
    )

  # Find required columns
  c_date = _find_col_any(df, ["Transaction Date", "Txn Date", "Date", "TRANSACTION_DATE"])
  c_card = _find_col_any(df, ["Card Number", "Card No", "Card", "CARD NUMBER", "CARD_NUM"])
  c_order_ref = _find_col_any(df, ["Unique Order Reference Number", "Order Reference", "Reference Number", "Order Ref", "ORDER_REF"])
  c_amt = _find_col_any(df, ["Transaction Amount", "Txn Amount", "Amount", "TRANSACTION_AMOUNT", "Transaction  Amount"])
  c_mdr = _find_col_any(df, ["MDR Rate", "MDR", "MDR %", "MDR Rate %", "Merchant Discount Rate"])
  c_cost = _find_col_any(df, ["Cost Rate", "Cost", "Cost %", "Cost Rate %", "Bank Cost Rate"])

  # Optional columns for merchant filtering (maps to "Registered Name" in GMV portal)
  c_merchant = _find_col_any(df, ["Merchant Name", "Merchant Registered Name", "Registered Name", "Merchant", "MERCHANT NAME", "MERCHANT_NAME"])
  c_doing_business = _find_col_any(df, ["Doing Business Name", "Doing Business", "DOING BUSINESS NAME"])

  if not c_date or (not c_card and not c_order_ref) or not c_amt or not c_mdr or not c_cost:
    raise ValueError(
      "Seylan MPGS commission report missing required columns. Need: "
      "Gateway, Transaction Date, (Card Number OR Order Reference), Transaction Amount, MDR Rate, Cost Rate. "
      f"Found columns: {list(df.columns)}"
    )

  # ========================================
  # STEP 1: Classify each row by MPGS bank using EXACT GMV portal filtering logic
  # Process in order: 250, 288, 251, 326, 313 (as user specified)
  # ========================================

  gw = df[c_gateway].astype(str).str.strip()
  merchant_col = df[c_merchant].astype(str).str.strip().str.lower() if c_merchant else pd.Series([""] * len(df), index=df.index)

  # Initialize MPGS_BANK column
  df["MPGS_BANK"] = ""

  # Track which rows have been assigned
  assigned = pd.Series([False] * len(df), index=df.index)

  # --- MPGS 250: Gateway = "Seylan Bank - LKR" + Merchant Name in LECO/WEBXPAY ---
  # Exact pattern from prep_portal_seylan_mpgs_250: r"seylan\s*bank\s*-\s*lkr"
  # Merchant filtering: {"lanka electricity company (pvt) limited", "webxpay (private) limited"}
  mask_250_gw = gw.str.contains(r"seylan\s*bank\s*-\s*lkr", case=False, na=False)
  _mpgs250_names = {"lanka electricity company (pvt) limited", "webxpay (private) limited"}
  mask_250_merchant = merchant_col.isin(_mpgs250_names)
  mask_250 = mask_250_gw & mask_250_merchant & ~assigned
  df.loc[mask_250, "MPGS_BANK"] = "seylan_mpgs_250"
  assigned = assigned | mask_250

  # --- MPGS 288: Gateway = "Seylan Bank - USD" OR "Google Pay - USD" ---
  # Exact pattern from prep_portal_seylan_mpgs_288: r"seylan\s*bank\s*-\s*usd|google\s*pay\s*-\s*usd"
  mask_288 = gw.str.contains(r"seylan\s*bank\s*-\s*usd|google\s*pay\s*-\s*usd", case=False, na=False) & ~assigned
  df.loc[mask_288, "MPGS_BANK"] = "seylan_mpgs_288"
  assigned = assigned | mask_288

  # --- MPGS 251: Gateway contains "Seylan" AND "LKR", EXCEPT SLT, and exclude 250 merchants for "Seylan Bank - LKR" ---
  # Exact pattern from prep_portal_seylan_mpgs_251:
  # - gw contains "seylan" AND "lkr"
  # - EXCEPT "seylan\s*bank\s*slt\s*-\s*lkr"
  # - For "seylan\s*bank\s*-\s*lkr": exclude MPGS 250 merchants
  mask_251_seylan_lkr = (
    gw.str.contains(r"seylan", case=False, na=False) &
    gw.str.contains(r"lkr", case=False, na=False)
  )
  mask_251_exclude_slt = gw.str.contains(r"seylan\s*bank\s*slt\s*-\s*lkr", case=False, na=False)
  mask_251_base = mask_251_seylan_lkr & ~mask_251_exclude_slt & ~assigned

  # For "Seylan Bank - LKR" rows, exclude MPGS 250 merchants
  is_seylan_bank_lkr = gw.str.contains(r"seylan\s*bank\s*-\s*lkr", case=False, na=False)
  is_mpgs250_merchant = merchant_col.isin(_mpgs250_names)
  mask_251_exclude_250 = is_seylan_bank_lkr & is_mpgs250_merchant

  mask_251 = mask_251_base & ~mask_251_exclude_250
  df.loc[mask_251, "MPGS_BANK"] = "seylan_mpgs_251"
  assigned = assigned | mask_251

  # --- MPGS 326: Gateway = "Seylan Bank SLT - LKR" OR "Google Pay SLT - LKR" ---
  # Exact pattern from prep_portal_seylan_mpgs_326:
  # r"seylan\s*bank\s*slt\s*-\s*lkr" OR r"google\s*pay\s*slt\s*-\s*lkr"
  mask_326 = (
    gw.str.contains(r"seylan\s*bank\s*slt\s*-\s*lkr", case=False, na=False) |
    gw.str.contains(r"google\s*pay\s*slt\s*-\s*lkr", case=False, na=False)
  ) & ~assigned
  df.loc[mask_326, "MPGS_BANK"] = "seylan_mpgs_326"
  assigned = assigned | mask_326

  # --- MPGS 313: Gateway = "Google Pay - LKR (MPGS)" ---
  # Exact pattern from prep_portal_seylan_mpgs_313: r"google\s*pay\s*-\s*lkr\s*\(mpgs\)"
  mask_313 = gw.str.contains(r"google\s*pay\s*-\s*lkr\s*\(mpgs\)", case=False, na=False) & ~assigned
  df.loc[mask_313, "MPGS_BANK"] = "seylan_mpgs_313"
  assigned = assigned | mask_313

  # Only keep rows that were assigned to an MPGS bank
  df = df.loc[df["MPGS_BANK"] != ""].copy()

  if df.empty:
    return pd.DataFrame(columns=[
      "match_key", "TXN_DATE", "CARD_FIRST6", "CARD_LAST1", "AMOUNT",
      "MDR_AMOUNT", "BANK_COST", "GATEWAY", "MERCHANT", "MPGS_BANK", "SOURCE_FILE"
    ])

  # ========================================
  # STEP 2: Build output DataFrame with normalized fields
  # ========================================

  out = pd.DataFrame({
    "txn_date_raw": df[c_date],
    "amt_raw": df[c_amt],
    "mdr_raw": df[c_mdr],
    "cost_raw": df[c_cost],
    "gateway_raw": df[c_gateway],
    "MPGS_BANK": df["MPGS_BANK"],
  })

  # Add card or order reference
  if c_card:
    out["card_raw"] = df[c_card]
  elif c_order_ref:
    out["card_raw"] = df[c_order_ref]
  else:
    out["card_raw"] = ""

  # Add merchant columns
  if c_merchant:
    out["merchant_raw"] = df[c_merchant]
  else:
    out["merchant_raw"] = ""

  if c_doing_business:
    out["doing_business_raw"] = df[c_doing_business]
  else:
    out["doing_business_raw"] = ""

  # Normalize fields
  out["TXN_DATE"] = out["txn_date_raw"].apply(_norm_date)
  out["AMOUNT"] = out["amt_raw"].apply(_norm_amount)
  out["MDR_RATE"] = pd.to_numeric(out["mdr_raw"], errors="coerce")
  out["COST_RATE"] = pd.to_numeric(out["cost_raw"], errors="coerce")
  out["GATEWAY"] = out["gateway_raw"].astype(str).str.strip()

  # Extract card first6 and last1
  if c_card:
    fl = out["card_raw"].apply(_card_first6_last1)
    out["CARD_FIRST6"] = fl.apply(lambda x: x[0])
    out["CARD_LAST1"] = fl.apply(lambda x: x[1])
  else:
    out["CARD_FIRST6"] = out["card_raw"].astype(str).str.strip()
    out["CARD_LAST1"] = ""

  # Calculate revenue components (4 decimal precision)
  out["MDR_AMOUNT"] = (out["AMOUNT"] * out["MDR_RATE"] / 100).round(4)
  out["BANK_COST"] = (out["AMOUNT"] * out["COST_RATE"] / 100).round(4)

  # Filter valid rows
  out = out.loc[
    out["TXN_DATE"].astype(str).str.strip().ne("") &
    out["CARD_FIRST6"].astype(str).str.strip().ne("") &
    out["AMOUNT"].notna() &
    out["MDR_AMOUNT"].notna() &
    out["BANK_COST"].notna()
  ].copy()

  # Special handling: Skip WEBXPAY + GovPay revenue (for any bank)
  if c_merchant and c_doing_business:
    merchant_str = out["merchant_raw"].astype(str).str.strip().str.upper()
    doing_business_str = out["doing_business_raw"].astype(str).str.strip().str.upper()
    govpay_mask = merchant_str.str.contains("WEBXPAY", na=False) & doing_business_str.str.contains("GOVPAY", na=False)
    out = out.loc[~govpay_mask].copy()

  # Build match key: date | card_first6 | card_last1 | amount
  if c_card:
    out["match_key"] = out.apply(
      lambda r: f'{r["TXN_DATE"]}|{r["CARD_FIRST6"]}|{r["CARD_LAST1"]}|{_amt_key(r["AMOUNT"])}',
      axis=1
    )
  else:
    out["match_key"] = out.apply(
      lambda r: f'{r["TXN_DATE"]}|{r["CARD_FIRST6"]}|{_amt_key(r["AMOUNT"])}',
      axis=1
    )

  out["SOURCE_FILE"] = source_file
  out["MERCHANT"] = out["merchant_raw"].astype(str).str.strip()

  return out[[
    "match_key", "TXN_DATE", "CARD_FIRST6", "CARD_LAST1", "AMOUNT",
    "MDR_AMOUNT", "BANK_COST", "GATEWAY", "MERCHANT", "MPGS_BANK", "SOURCE_FILE"
  ]]


def load_unreconciled_portal_seylan_mpgs_all_from_db(conn, user_id: int) -> pd.DataFrame:
  """
  Load GMV unreconciled rows from ALL 5 Seylan MPGS banks to build exclusion keys.
  Returns DataFrame with raw_json for each row.
  """
  import db

  all_banks = ["seylan_mpgs_288", "seylan_mpgs_250", "seylan_mpgs_251", "seylan_mpgs_313", "seylan_mpgs_326"]
  all_rows = []

  for bank in all_banks:
    try:
      pt = db.open_portal_table("ipg", bank)
      rows = conn.execute(
        f"SELECT raw_json FROM {pt} WHERE user_id=? ORDER BY inserted_at ASC, id ASC",
        (int(user_id),)
      ).fetchall()

      for r in rows:
        if r["raw_json"]:
          try:
            all_rows.append(json.loads(r["raw_json"]))
          except Exception:
            pass
    except Exception:
      # Table might not exist yet for this bank, skip it
      pass

  return pd.DataFrame(all_rows) if all_rows else pd.DataFrame()


def calc_seylan_mpgs_revenue_dashboard_from_db(
  conn,
  *,
  user_id: int,
  commission_df: pd.DataFrame
) -> tuple[pd.DataFrame, float, dict]:
  """
  Seylan MPGS Revenue Dashboard (DB-backed) - handles all 5 MPGS banks at once.

  Process:
    1. Load GMV unreconciled rows from all 5 Seylan MPGS banks
    2. Build exclusion match keys: date | card_first6 | card_last1 | amount
    3. Load commission report (already filtered by 5 gateways)
    4. Exclude commission rows that are still unreconciled in GMV
    5. Calculate revenue: MDR Amount - Bank Cost (4 decimal precision)
    6. Aggregate daily by transaction date

  Also calculates revenue from RECONCILED transactions (not just unreconciled).

  Returns:
    daily_df: columns [DATE, REVENUE]
    total_rev: float
    info: dict with debugging info
  """

  # Safety: commission_df
  b = commission_df.copy() if commission_df is not None else pd.DataFrame()
  if b.empty:
    return pd.DataFrame(columns=["DATE", "REVENUE"]), 0.0, {"note": "commission_df empty"}

  # Prep commission report if not already prepped
  if "match_key" not in b.columns:
    b = prep_bank_seylan_mpgs_revenue_commission_report(b, source_file="")

  if b.empty:
    return pd.DataFrame(columns=["DATE", "REVENUE"]), 0.0, {"note": "no commission rows after filtering"}

  # ========================================
  # Build GMV unreconciled exclusion keys from all 5 MPGS banks
  # ========================================
  try:
    gmv_unreconciled_raw = load_unreconciled_portal_seylan_mpgs_all_from_db(conn, int(user_id))
  except Exception as e:
    gmv_unreconciled_raw = pd.DataFrame()

  gmv_unreconciled_keys = set()

  if gmv_unreconciled_raw is not None and not gmv_unreconciled_raw.empty:
    # Extract match keys from raw_json rows
    for _, row in gmv_unreconciled_raw.iterrows():
      # Each row has all the original columns from the portal upload
      # Extract: Transaction Date, Card Number, Transaction in Processing Amount

      # Find date column
      date_val = None
      for col_name in ["Transaction Date", "Txn Date", "Date", "TRANSACTION_DATE"]:
        if col_name in row and pd.notna(row[col_name]):
          date_val = row[col_name]
          break

      # Find card column
      card_val = None
      for col_name in ["Card Number", "Card No", "Card", "CARD NUMBER", "CARD_NUM"]:
        if col_name in row and pd.notna(row[col_name]):
          card_val = row[col_name]
          break

      # Find amount column (Transaction in Processing Amount)
      amt_val = None
      for col_name in ["Transaction in Processing Amount", "Processing Amount", "Amount", "AMOUNT"]:
        if col_name in row and pd.notna(row[col_name]):
          amt_val = row[col_name]
          break

      if date_val is None or card_val is None or amt_val is None:
        continue

      # Normalize
      txn_date = _norm_date(date_val)
      amount = _norm_amount(amt_val)
      first6, last1 = _card_first6_last1(card_val)

      if not txn_date or not first6 or amount is None:
        continue

      match_key = f"{txn_date}|{first6}|{last1}|{_amt_key(amount)}"
      gmv_unreconciled_keys.add(match_key)

  # ========================================
  # Load RECONCILED transactions to ALSO calculate revenue
  # ========================================
  reconciled_keys = set()

  try:
    # Load from reconciled_portal table for all 5 banks
    all_banks = ["seylan_mpgs_288", "seylan_mpgs_250", "seylan_mpgs_251", "seylan_mpgs_313", "seylan_mpgs_326"]
    for bank in all_banks:
      rows = conn.execute(
        """SELECT raw_json FROM reconciled_portal
           WHERE user_id=? AND channel='ipg' AND bank=? AND `type`='gmv'
           ORDER BY reconciled_at ASC, id ASC""",
        (int(user_id), bank)
      ).fetchall()

      for r in rows:
        if not r["raw_json"]:
          continue
        try:
          row_data = json.loads(r["raw_json"])
        except Exception:
          continue

        # Extract same columns as unreconciled
        date_val = None
        for col_name in ["Transaction Date", "Txn Date", "Date", "TRANSACTION_DATE"]:
          if col_name in row_data and pd.notna(row_data[col_name]):
            date_val = row_data[col_name]
            break

        card_val = None
        for col_name in ["Card Number", "Card No", "Card", "CARD NUMBER", "CARD_NUM"]:
          if col_name in row_data and pd.notna(row_data[col_name]):
            card_val = row_data[col_name]
            break

        amt_val = None
        for col_name in ["Transaction in Processing Amount", "Processing Amount", "Amount", "AMOUNT"]:
          if col_name in row_data and pd.notna(row_data[col_name]):
            amt_val = row_data[col_name]
            break

        if date_val is None or card_val is None or amt_val is None:
          continue

        txn_date = _norm_date(date_val)
        amount = _norm_amount(amt_val)
        first6, last1 = _card_first6_last1(card_val)

        if not txn_date or not first6 or amount is None:
          continue

        match_key = f"{txn_date}|{first6}|{last1}|{_amt_key(amount)}"
        reconciled_keys.add(match_key)
  except Exception as e:
    # reconciled_portal table might not exist or have issues
    pass

  # ========================================
  # Calculate revenue for commission rows NOT in GMV unreconciled
  # BUT include reconciled transactions
  # ========================================

  # Normalize commission df
  b["TXN_DATE"] = b["TXN_DATE"].apply(_norm_date)
  b["MDR_AMOUNT"] = pd.to_numeric(b["MDR_AMOUNT"], errors="coerce")
  b["BANK_COST"] = pd.to_numeric(b["BANK_COST"], errors="coerce")

  b = b.loc[
    b["TXN_DATE"].astype(str).str.strip().ne("") &
    b["match_key"].astype(str).str.strip().ne("") &
    b["MDR_AMOUNT"].notna() &
    b["BANK_COST"].notna()
  ].copy()

  if b.empty:
    return pd.DataFrame(columns=["DATE", "REVENUE"]), 0.0, {"note": "no valid commission rows"}

  # Exclude only unreconciled (but INCLUDE reconciled)
  # This means: revenue = commission rows that are EITHER reconciled OR not in GMV at all
  b2 = b.copy()
  if gmv_unreconciled_keys:
    b2 = b2.loc[~b2["match_key"].astype(str).isin(gmv_unreconciled_keys)].copy()

  if b2.empty:
    return pd.DataFrame(columns=["DATE", "REVENUE"]), 0.0, {
      "note": "all commission rows excluded (still unreconciled in GMV)",
      "gmv_unreconciled_keys": int(len(gmv_unreconciled_keys)),
      "gmv_reconciled_keys": int(len(reconciled_keys)),
      "commission_rows_in": int(len(b)),
      "commission_rows_after_exclusion": 0,
    }

  # Revenue = MDR Amount - Bank Cost (already calculated with 4 decimals)
  b2["REVENUE"] = (b2["MDR_AMOUNT"] - b2["BANK_COST"]).round(4)

  # Convert to datetime for grouping
  b2["TXN_DATE"] = pd.to_datetime(b2["TXN_DATE"], errors="coerce").dt.date
  b2 = b2.loc[b2["TXN_DATE"].notna()].copy()

  if b2.empty:
    return pd.DataFrame(columns=["DATE", "REVENUE"]), 0.0, {"note": "no valid dates after parsing"}

  # Aggregate daily by date only (no gateway) for DB storage - gateway breakdown shown in dashboard only
  daily = (
    b2.groupby(["TXN_DATE"], as_index=False)["REVENUE"]
      .sum()
      .rename(columns={"TXN_DATE": "DATE"})
  )
  daily["REVENUE"] = pd.to_numeric(daily["REVENUE"], errors="coerce").fillna(0.0).round(4)

  total_rev = float(round(daily["REVENUE"].sum(), 4))

  info = {
    "gmv_unreconciled_keys": int(len(gmv_unreconciled_keys)),
    "gmv_reconciled_keys": int(len(reconciled_keys)),
    "commission_rows_in": int(len(b)),
    "commission_rows_after_exclusion": int(len(b2)),
    "revenue_formula": "REVENUE = (Transaction Amount * MDR Rate / 100) - (Transaction Amount * Cost Rate / 100)",
    "match_key_format": "date|card_first6|card_last1|amount",
    "exclusion_rule": "excluded if match_key exists in GMV unreconciled (any of 5 Seylan MPGS banks)",
  }

  # Return matched and excluded rows for saving to database
  matched_rows = b2.copy() if not b2.empty else pd.DataFrame()
  excluded_keys = set(b["match_key"]) - set(b2["match_key"]) if not b.empty and not b2.empty else set()
  excluded_rows = b[b["match_key"].isin(excluded_keys)].copy() if excluded_keys and not b.empty else pd.DataFrame()

  return daily, total_rev, info, matched_rows, excluded_rows


# ============================================================
# ✅ NTB IPG — transaction-level (NEW)
# Match on: DATE + CARD(first6,last1) + AMOUNT
# Bank "Description" contains the card number
# Ignore rows with missing required fields
# ============================================================

def prep_portal_ntb_ipg(df: pd.DataFrame, source_file: str = "") -> pd.DataFrame:
  df = df.copy()
  df = _drop_empty_rows(df)

  date_col = _find_col_any(df, ["Transaction Date", "Txn Date", "Date", "Transaction_Date"])
  card_col = _find_col_any(df, ["Card Number", "Card No", "Card", "CARD NUMBER"])
  amt_col  = _find_col_any(df, ["Transaction in Processing Amount", "Processing Amount", "Amount", "AMOUNT"])

  if not date_col or not card_col or not amt_col:
    raise ValueError(
      "NTB IPG portal missing required columns. Need Transaction Date, Card Number, Transaction in Processing Amount. "
      f"Found columns: {list(df.columns)}"
    )

  out = pd.DataFrame({
    "txn_date_raw": df[date_col],
    "card_raw": df[card_col],
    "amount": df[amt_col],
  })

  raw_cols = list(df.columns)
  out["raw_cols"] = json.dumps(raw_cols)
  out["raw_json"] = df.apply(
    lambda r: json.dumps(
      {k: (None if pd.isna(v) else (v.item() if hasattr(v, "item") else v)) for k, v in r.to_dict().items()},
      default=str
    ),
    axis=1
  )

  out["txn_date_norm"] = out["txn_date_raw"].apply(_norm_date)

  fl = out["card_raw"].apply(_card_first6_last1)
  out["card_first6"] = fl.apply(lambda x: x[0])
  out["card_last1"]  = fl.apply(lambda x: x[1])

  out["amount_norm"] = out["amount"].apply(_norm_amount)

  # ✅ Ignore rows with missing required fields
  out = out.loc[out["txn_date_norm"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["card_first6"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["card_last1"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["amount_norm"].notna()].copy()

  out["match_key"] = out.apply(
    lambda r: f'{r["txn_date_norm"]}|{r["card_first6"]}|{r["card_last1"]}|{_amt_key(r["amount_norm"])}',
    axis=1
  )

  out["source_file"] = source_file

  return out[[
    "match_key",
    "txn_date_norm",
    "card_raw",
    "card_first6",
    "card_last1",
    "amount_norm",
    "source_file",
    "raw_cols",
    "raw_json",
  ]]

def prep_bank_ntb_ipg(df: pd.DataFrame, source_file: str = "") -> pd.DataFrame:
  df = df.copy()
  df = _drop_empty_rows(df)

  date_col = _find_col_any(df, ["Transaction Date", "Txn Date", "Date", "TRANSACTION_DATE", "TranDate"])
  desc_col = _find_col_any(df, ["Description", "Transaction Description", "Narration", "Details"])
  amt_col  = _find_col_any(df, ["Trans.Amount", "Transaction Amount", "Amount", "AMOUNT", "TransactionAmt"])

  if not date_col or not desc_col or not amt_col:
    raise ValueError(
      "NTB IPG bank missing required columns. Need Transaction Date, Description (card no), Trans Amount. "
      f"Found columns: {list(df.columns)}"
    )

  out = pd.DataFrame({
    "txn_date_raw": df[date_col],
    "card_raw": df[desc_col],   # ✅ description contains card no
    "amount": df[amt_col],
  })

  raw_cols = list(df.columns)
  out["raw_cols"] = json.dumps(raw_cols)
  out["raw_json"] = df.apply(
    lambda r: json.dumps(
      {k: (None if pd.isna(v) else (v.item() if hasattr(v, "item") else v)) for k, v in r.to_dict().items()},
      default=str
    ),
    axis=1
  )

  out["txn_date_norm"] = out["txn_date_raw"].apply(_norm_date)

  fl = out["card_raw"].apply(_card_first6_last1)
  out["card_first6"] = fl.apply(lambda x: x[0])
  out["card_last1"]  = fl.apply(lambda x: x[1])

  out["amount_norm"] = out["amount"].apply(_norm_amount)

  # ✅ Ignore rows with missing required fields
  out = out.loc[out["txn_date_norm"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["card_first6"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["card_last1"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["amount_norm"].notna()].copy()

  out["match_key"] = out.apply(
    lambda r: f'{r["txn_date_norm"]}|{r["card_first6"]}|{r["card_last1"]}|{_amt_key(r["amount_norm"])}',
    axis=1
  )

  out["source_file"] = source_file

  return out[[
    "match_key",
    "txn_date_norm",
    "card_raw",
    "card_first6",
    "card_last1",
    "amount_norm",
    "source_file",
    "raw_cols",
    "raw_json",
  ]]

# ============================================================
# ✅ COMMERCIAL IPG — transaction-level (NEW)
# Match on: DATE + CARD(first6,last1) + AMOUNT
# Portal: Transaction Date, Card Number, Transaction in Processing Amount
# Bank:   Transaction Date, Card Number, Gross Amount
# Ignore empty rows + rows missing required fields
# ============================================================

def prep_portal_commercial_ipg(df: pd.DataFrame, source_file: str = "") -> pd.DataFrame:
  df = df.copy()

  # ✅ Find header row and skip rows before it
  portal_keywords = ["Transaction Date", "Card Number", "Amount", "Processing Amount"]
  df = _find_header_row_hnb_cs_slt(df, portal_keywords)

  df = _drop_empty_rows(df)

  date_col = _find_col_any(df, ["Transaction Date", "Txn Date", "Date", "Transaction_Date"])
  card_col = _find_col_any(df, ["Card Number", "Card No", "Card", "CARD NUMBER"])
  amt_col  = _find_col_any(df, ["Transaction in Processing Amount", "Processing Amount", "Amount", "AMOUNT"])

  if not date_col or not card_col or not amt_col:
    raise ValueError(
      "Commercial IPG portal missing required columns. Need Transaction Date, Card Number, Transaction in Processing Amount. "
      f"Found columns: {list(df.columns)}"
    )

  out = pd.DataFrame({
    "txn_date_raw": df[date_col],
    "card_raw": df[card_col],
    "amount": df[amt_col],
  })

  raw_cols = list(df.columns)
  out["raw_cols"] = json.dumps(raw_cols)
  out["raw_json"] = df.apply(
    lambda r: json.dumps({k: (None if pd.isna(v) else (v.item() if hasattr(v,"item") else v)) for k,v in r.to_dict().items()}, default=str),
    axis=1
  )

  out["txn_date_norm"] = out["txn_date_raw"].apply(_norm_date)

  fl = out["card_raw"].apply(_card_first6_last1)
  out["card_first6"] = fl.apply(lambda x: x[0])
  out["card_last1"]  = fl.apply(lambda x: x[1])

  out["amount_norm"] = out["amount"].apply(_norm_amount)

  # ✅ Ignore rows missing required fields
  out = out.loc[out["txn_date_norm"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["card_first6"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["card_last1"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["amount_norm"].notna()].copy()

  out["match_key"] = out.apply(
    lambda r: f'{r["txn_date_norm"]}|{r["card_first6"]}|{r["card_last1"]}|{_amt_key(r["amount_norm"])}',
    axis=1
  )

  out["source_file"] = source_file

  return out[[
    "match_key","txn_date_norm","card_raw","card_first6","card_last1",
    "amount_norm","source_file","raw_cols","raw_json"
  ]]

def prep_bank_commercial_ipg(df: pd.DataFrame, source_file: str = "") -> pd.DataFrame:
  df = df.copy()

  # ✅ Find header row and skip rows before it
  bank_keywords = ["Transaction Date", "Card Number", "Gross Amount", "Amount", "CARD_NUM", "TranDate"]
  df = _find_header_row_hnb_cs_slt(df, bank_keywords)

  df = _drop_empty_rows(df)

  date_col = _find_col_any(df, ["Transaction Date", "Txn Date", "Date", "TRANSACTION_DATE", "TranDate"])
  card_col = _find_col_any(df, ["Card Number", "Card No", "Card", "CARD NUMBER", "CARD_NUM", "CardNumber"])
  amt_col  = _find_col_any(df, ["Gross Amount", "GROSS AMOUNT", "GrossAmount", "Amount", "AMOUNT"])

  if not date_col or not card_col or not amt_col:
    raise ValueError(
      "Commercial IPG bank missing required columns. Need Transaction Date, Card Number, Gross Amount. "
      f"Found columns: {list(df.columns)}"
    )

  out = pd.DataFrame({
    "txn_date_raw": df[date_col],
    "card_raw": df[card_col],
    "amount": df[amt_col],
  })

  raw_cols = list(df.columns)
  out["raw_cols"] = json.dumps(raw_cols)
  out["raw_json"] = df.apply(
    lambda r: json.dumps({k: (None if pd.isna(v) else (v.item() if hasattr(v,"item") else v)) for k,v in r.to_dict().items()}, default=str),
    axis=1
  )

  out["txn_date_norm"] = out["txn_date_raw"].apply(_norm_date)

  fl = out["card_raw"].apply(_card_first6_last1)
  out["card_first6"] = fl.apply(lambda x: x[0])
  out["card_last1"]  = fl.apply(lambda x: x[1])

  out["amount_norm"] = out["amount"].apply(_norm_amount)

  # ✅ Ignore rows missing required fields
  out = out.loc[out["txn_date_norm"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["card_first6"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["card_last1"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["amount_norm"].notna()].copy()

  out["match_key"] = out.apply(
    lambda r: f'{r["txn_date_norm"]}|{r["card_first6"]}|{r["card_last1"]}|{_amt_key(r["amount_norm"])}',
    axis=1
  )

  out["source_file"] = source_file

  return out[[
    "match_key","txn_date_norm","card_raw","card_first6","card_last1",
    "amount_norm","source_file","raw_cols","raw_json"
  ]]

# ============================================================
# ✅IPG- REVENUE commercial
# ============================================================
def prep_portal_commercial_ipg_unreconciled_for_revenue(
  unreconciled_portal_export_df: pd.DataFrame,
) -> pd.DataFrame:
  df = _drop_empty_rows(unreconciled_portal_export_df.copy())

  c_date = _find_col_any(df, ["Transaction date", "Transaction Date", "Txn Date", "Date"])
  c_uor  = _find_col_any(df, ["Unique Order Reference Number", "Unique Order Reference", "UOR", "Order Reference"])
  c_amt  = _find_col_any(df, ["Transaction in Processing Amount", "Processing Amount", "Transaction Amount", "Amount"])

  if not c_date or not c_uor or not c_amt:
    raise ValueError(
      "Unreconciled portal file missing required columns for revenue. Need "
      "Transaction date, Unique Order Reference Number, Transaction in Processing Amount. "
      f"Found columns: {list(df.columns)}"
    )

  out = pd.DataFrame({
    "TXN_DATE": df[c_date].apply(_norm_date),
    "UOR": df[c_uor].apply(_norm_id),
    "AMOUNT": df[c_amt].apply(_norm_amount),
  })

  out = out.loc[out["TXN_DATE"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["UOR"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["AMOUNT"].notna()].copy()

  out["match_key"] = out.apply(
    lambda r: f'{r["TXN_DATE"]}|{r["UOR"]}|{_amt_key(r["AMOUNT"])}',
    axis=1
  )
  return out[["match_key","TXN_DATE","UOR","AMOUNT"]]



def prep_bank_commercial_ipg_commission_report(
  df: pd.DataFrame,
  *,
  source_file: str = ""
) -> pd.DataFrame:
  """
  Commission report:
    - build match key on: Transaction Date + Unique Order Reference Number + Transaction Amount
    - keep revenue inputs:
        MDR Rate
        Cost Rate
        Exchange Rate
    ✅ NEW: only consider rows where Gateway == 'Commercial Token (LKR)'

  Revenue calculation:
    1. Discount Payment = Transaction Amount * MDR Rate / 100
    2. Bank Commission = Transaction Amount * Cost Rate / 100
    3. Revenue = (Discount Payment - Bank Commission) * Exchange Rate
  """
  df = df.copy()
  df = _drop_empty_rows(df)

  # ✅ NEW: filter by Gateway
  c_gateway = _find_col_any(df, ["Gateway", "GATEWAY", "Payment Gateway", "Gateway Name"])
  if c_gateway:
    gw = df[c_gateway].astype(str).str.strip()
    df = df.loc[gw.eq("Commercial Token (LKR)")].copy()
  else:
    # If Gateway column missing, safer to fail (so you don't calculate from wrong gateway)
    raise ValueError(
      "Commercial commission report missing required column: 'Gateway'. "
      f"Found columns: {list(df.columns)}"
    )

  c_date = _find_col_any(df, ["Transaction Date", "Txn Date", "Date", "TRANSACTION_DATE"])
  c_uor  = _find_col_any(df, ["Unique Order Reference Number", "Unique Order Reference", "Unique Order Ref", "Order Reference"])
  c_amt  = _find_col_any(df, ["Transaction Amount", "Transaction  Amount", "Amount", "AMOUNT"])

  c_mdr  = _find_col_any(df, ["MDR Rate", "MDR", "MDR %", "MDR Rate %", "Merchant Discount Rate"])
  c_cost = _find_col_any(df, ["Cost Rate", "Cost", "Cost %", "Cost Rate %", "Bank Cost Rate"])
  c_fx   = _find_col_any(df, ["Exchange Rate", "ExchangeRate", "FX Rate", "Exchange", "FX"])

  if not c_date or not c_uor or not c_amt:
    raise ValueError(
      "Commercial IPG commission report missing required columns. Need "
      "Transaction Date, Unique Order Reference Number, Transaction Amount. "
      f"Found columns: {list(df.columns)}"
    )

  out = pd.DataFrame({
    "txn_date_raw": df[c_date],
    "uor_raw": df[c_uor],
    "amt_raw": df[c_amt],
    "mdr_raw": df[c_mdr] if c_mdr else np.nan,
    "cost_raw": df[c_cost] if c_cost else np.nan,
    "fx_raw": df[c_fx] if c_fx else np.nan,
  })

  out["TXN_DATE"] = out["txn_date_raw"].apply(_norm_date)
  out["UOR"] = out["uor_raw"].apply(_norm_id)
  out["AMOUNT"] = out["amt_raw"].apply(_norm_amount)

  out["MDR_RATE"] = pd.to_numeric(out["mdr_raw"], errors="coerce")
  out["COST_RATE"] = pd.to_numeric(out["cost_raw"], errors="coerce")
  out["EXCHANGE_RATE"] = pd.to_numeric(out["fx_raw"], errors="coerce")

  out = out.loc[out["TXN_DATE"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["UOR"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["AMOUNT"].notna()].copy()

  # Calculate revenue using new formula
  out["DISCOUNT_PAYMENT_AMOUNT"] = (out["AMOUNT"] * out["MDR_RATE"] / 100).fillna(0).round(4)
  out["BANK_COMMISSION_RATE_PCT"] = (out["AMOUNT"] * out["COST_RATE"] / 100).fillna(0).round(4)

  out["match_key"] = out.apply(
    lambda r: f'{r["TXN_DATE"]}|{r["UOR"]}|{_amt_key(r["AMOUNT"])}',
    axis=1
  )

  out["SOURCE_FILE"] = source_file

  return out[[
    "match_key", "TXN_DATE", "UOR", "AMOUNT",
    "DISCOUNT_PAYMENT_AMOUNT", "BANK_COMMISSION_RATE_PCT",
    "SOURCE_FILE"
  ]]
def load_unreconciled_portal_ipg_commercial_from_db(conn, user_id: int) -> pd.DataFrame:
  import db
  pt = db.open_portal_table("ipg", "commercial")
  rows = conn.execute(
    f"SELECT raw_json FROM {pt} WHERE user_id=? ORDER BY inserted_at ASC, id ASC",
    (int(user_id),)
  ).fetchall()

  if not rows:
    return pd.DataFrame()

  data = []
  for r in rows:
    if r["raw_json"]:
      try:
        data.append(json.loads(r["raw_json"]))
      except Exception:
        pass

  return pd.DataFrame(data)

def calc_commercial_ipg_revenue_dashboard(
  unreconciled_portal_export_df: pd.DataFrame,   # raw export df with normal columns
  commission_df: pd.DataFrame,
) -> tuple[pd.DataFrame, float]:

  p = prep_portal_commercial_ipg_unreconciled_for_revenue(unreconciled_portal_export_df)
  b = commission_df.copy() if commission_df is not None else pd.DataFrame()

  if b.empty:
    return pd.DataFrame(columns=["DATE", "REVENUE"]), 0.0

  portal_keys = set(p["match_key"].astype(str)) if (not p.empty) else set()

  b2 = b.copy()
  if portal_keys:
    b2 = b2.loc[~b2["match_key"].astype(str).isin(portal_keys)].copy()

  b2["DISCOUNT_PAYMENT_AMOUNT"] = pd.to_numeric(b2["DISCOUNT_PAYMENT_AMOUNT"], errors="coerce")
  b2["BANK_COMMISSION_RATE_PCT"] = pd.to_numeric(b2["BANK_COMMISSION_RATE_PCT"], errors="coerce")
  b2 = b2.loc[b2["DISCOUNT_PAYMENT_AMOUNT"].notna() & b2["BANK_COMMISSION_RATE_PCT"].notna()].copy()

  if b2.empty:
    return pd.DataFrame(columns=["DATE", "REVENUE"]), 0.0

  b2["COMMISSION_AMOUNT"] = (b2["DISCOUNT_PAYMENT_AMOUNT"] * (b2["BANK_COMMISSION_RATE_PCT"] / 100)).round(4)
  b2["REVENUE"] = (b2["DISCOUNT_PAYMENT_AMOUNT"] - b2["COMMISSION_AMOUNT"]).round(4)

  daily = (
    b2.groupby("TXN_DATE", as_index=False)["REVENUE"]
      .sum()
      .rename(columns={"TXN_DATE": "DATE"})
  )
  daily["REVENUE"] = daily["REVENUE"].round(4)

  total = float(round(daily["REVENUE"].sum(), 4))
  return daily, total

def calc_commercial_ipg_revenue_dashboard_from_db(conn, *, user_id: int, commission_df: pd.DataFrame):
  """
  Commercial IPG Revenue Dashboard (DB-backed)

  ✅ NEW REQUIRED BEHAVIOR:
    1) Load GMV Commercial IPG unreconciled rows from DB
    2) Build exclusion match_key using:
         - Transaction Date
         - Unique Order Reference Number
         - Transaction in Processing Amount   (from GMV unreconciled export rows)
       => key = TXN_DATE|UOR|AMOUNT

    3) Commission report match_key uses:
         - Transaction Date
         - Unique Order Reference Number
         - Transaction Amount
       => key = TXN_DATE|UOR|AMOUNT

    4) Ignore (exclude) commission rows whose key appears in GMV unreconciled keys.
    5) Revenue per row:
         REVENUE = DISCOUNT_PAYMENT_AMOUNT - BANK_COMMISSION_RATE_PCT   (direct subtraction)
    6) Aggregate daily by TXN_DATE -> DATE

  Returns:
    daily_df: columns [DATE, REVENUE]
    total_rev: float
    info: dict
  """
 
  # ----------------------------
  # 0) Safety: commission_df
  # ----------------------------
  b = commission_df.copy() if commission_df is not None else pd.DataFrame()
  if b.empty:
    return pd.DataFrame(columns=["DATE", "REVENUE"]), 0.0, {"note": "commission_df empty"}

  # ----------------------------
  # 1) Build GMV unreconciled keys from DB (Commercial IPG GMV)
  #    using your UOR+date+processing amount logic
  # ----------------------------
  try:
    gmv_unreconciled_raw = load_unreconciled_portal_ipg_commercial_from_db(conn, int(user_id))
  except Exception as e:
    gmv_unreconciled_raw = pd.DataFrame()
  
  if gmv_unreconciled_raw is None or gmv_unreconciled_raw.empty:
    gmv_keys = set()
  else:
    # This prep expects: Transaction Date, Unique Order Reference Number, Transaction in Processing Amount
    p = prep_portal_commercial_ipg_unreconciled_for_revenue(gmv_unreconciled_raw)
    gmv_keys = set(p["match_key"].astype(str)) if (p is not None and not p.empty) else set()

  # ----------------------------
  # 2) Ensure commission_df has the needed columns + match_key
  #    (best: you pass in output of prep_bank_commercial_ipg_commission_report)
  # ----------------------------
  # If match_key missing, attempt to build it from raw commission columns
  if "match_key" not in b.columns:
    # Build using the same commission prep (includes Gateway filter too)
    b = prep_bank_commercial_ipg_commission_report(b, source_file="")

  # Normalize required numeric fields
  for col in ["DISCOUNT_PAYMENT_AMOUNT", "BANK_COMMISSION_RATE_PCT", "EXCHANGE_RATE"]:
    if col in b.columns:
      b[col] = pd.to_numeric(b[col], errors="coerce")

  # If EXCHANGE_RATE column is missing, check for it in original columns
  if "EXCHANGE_RATE" not in b.columns or b["EXCHANGE_RATE"].isna().all():
    # Try to find it in the original dataframe
    c_fx = _find_col_any(commission_df, ["Exchange Rate", "ExchangeRate", "FX Rate", "Exchange", "FX"])
    if c_fx:
      b["EXCHANGE_RATE"] = pd.to_numeric(commission_df[c_fx], errors="coerce").fillna(1.0)
    else:
      # Default to 1.0 if not found
      b["EXCHANGE_RATE"] = 1.0

  # TXN_DATE should exist from prep_bank_commercial_ipg_commission_report
  if "TXN_DATE" in b.columns:
    b["TXN_DATE"] = pd.to_datetime(b["TXN_DATE"], errors="coerce").dt.date
  else:
    # fallback: try parse any date-like column if someone passed raw
    # (but your prep should always provide TXN_DATE)
    b["TXN_DATE"] = pd.to_datetime(b.get("Transaction Date", None), errors="coerce").dt.date

  # Drop unusable rows
  b = b.loc[
    b["TXN_DATE"].notna()
    & b["match_key"].astype(str).str.strip().ne("")
    & b["DISCOUNT_PAYMENT_AMOUNT"].notna()
    & b["BANK_COMMISSION_RATE_PCT"].notna()
  ].copy()

  if b.empty:
    return pd.DataFrame(columns=["DATE", "REVENUE"]), 0.0, {"note": "no valid commission rows after cleaning"}

  # ----------------------------
  # 3) Exclude commission rows that are still unreconciled in GMV
  # ----------------------------
  b2 = b.copy()
  if gmv_keys:
    b2 = b2.loc[~b2["match_key"].astype(str).isin(gmv_keys)].copy()

  if b2.empty:
    return pd.DataFrame(columns=["DATE", "REVENUE"]), 0.0, {
      "note": "all commission rows excluded (still unreconciled in GMV commercial IPG)",
      "gmv_unreconciled_keys": int(len(gmv_keys)),
      "commission_rows_in": int(len(b)),
      "commission_rows_after_exclusion": 0,
    }

  # ----------------------------
  # 4) Revenue formula: (Discount Payment - Bank Commission) * Exchange Rate
  # ----------------------------
  b2["REVENUE"] = ((b2["DISCOUNT_PAYMENT_AMOUNT"] - b2["BANK_COMMISSION_RATE_PCT"]) * b2["EXCHANGE_RATE"]).round(4)

  daily = (
    b2.groupby("TXN_DATE", as_index=False)["REVENUE"]
      .sum()
      .rename(columns={"TXN_DATE": "DATE"})
  )
  daily["REVENUE"] = pd.to_numeric(daily["REVENUE"], errors="coerce").fillna(0.0).round(4)

  total_rev = float(round(daily["REVENUE"].sum(), 4))

  _excl_comm = b.loc[b["match_key"].astype(str).isin(gmv_keys)].copy() if gmv_keys else pd.DataFrame(columns=b.columns if not b.empty else ["TXN_DATE", "match_key", "REVENUE"])
  if not _excl_comm.empty and all(c in _excl_comm.columns for c in ["DISCOUNT_PAYMENT_AMOUNT", "BANK_COMMISSION_RATE_PCT", "EXCHANGE_RATE"]):
    _excl_comm["REVENUE"] = ((_excl_comm["DISCOUNT_PAYMENT_AMOUNT"] - _excl_comm["BANK_COMMISSION_RATE_PCT"]) * _excl_comm["EXCHANGE_RATE"]).round(4)

  info = {
    "gmv_unreconciled_keys": int(len(gmv_keys)),
    "commission_rows_in": int(len(b)),
    "commission_rows_after_exclusion": int(len(b2)),
    "revenue_formula": "REVENUE = ((Transaction Amount * MDR Rate / 100) - (Transaction Amount * Cost Rate / 100)) * Exchange Rate",
    "exclusion_rule": "excluded if match_key exists in GMV Commercial IPG unreconciled (TXN_DATE|UOR|AMOUNT)",
    "matched_rows": b2[["TXN_DATE", "match_key", "REVENUE"]].copy() if (not b2.empty and "REVENUE" in b2.columns) else pd.DataFrame(columns=["TXN_DATE", "match_key", "REVENUE"]),
    "excluded_rows": _excl_comm[["TXN_DATE", "match_key", "REVENUE"]].copy() if (not _excl_comm.empty and all(c in _excl_comm.columns for c in ["TXN_DATE", "match_key", "REVENUE"])) else pd.DataFrame(columns=["TXN_DATE", "match_key", "REVENUE"]),
  }

  return daily, total_rev, info


# ============================================================
# ✅ EXISTING (DFCC POS / transaction-level) LOGIC — UNCHANGED
# ============================================================
def read_excel_any(path_or_file) -> pd.DataFrame:
  """
  Robust reader for uploads:
    - Real .xlsx/.xlsm -> openpyxl
    - Real .xls        -> xlrd
    - Handles 'fake excel' files that are actually HTML tables or CSV renamed to .xls/.xlsx
    - NEVER blindly falls back to pandas default (which can trigger xlrd CompDocError)
  """
  import os
  import pandas as pd

  p = str(path_or_file)
  _, ext = os.path.splitext(p)
  ext = (ext or "").lower().strip()

  def _apply_header_detection_to_df(df: pd.DataFrame) -> pd.DataFrame:
    """Apply smart header detection to an already-loaded DataFrame."""
    if df is None or df.empty:
      return df

    # Scan enough rows to handle exports with long blank/title sections.
    df_preview = df.head(100).copy()
    df_preview = df_preview.reset_index(drop=True)

    # Common column keywords to identify header row
    HEADER_KEYWORDS = [
      "mid", "tid", "merchant", "terminal",
      "amount", "transaction", "txn", "trxn",
      "date", "time", "datetime",
      "rrn", "arn", "reference", "ref",
      "gateway", "bank", "acquirer",
      "status", "type", "trnx", "card",
      "commission", "mdr", "fee",
      "gross", "net", "settlement",
      "auth", "approval", "batch",
      "discount", "revenue", "payment"
    ]

    header_row_idx = None
    max_keyword_matches = 0

    for idx in range(min(100, len(df_preview))):
      row = df_preview.iloc[idx]

      # Skip completely empty rows
      if row.isna().all() or (row.astype(str).str.strip() == "").all():
        continue

      # Count how many cells in this row match header keywords
      keyword_matches = 0
      non_empty_cells = 0

      for cell in row:
        if pd.notna(cell) and str(cell).strip():
          non_empty_cells += 1
          cell_canon = _canon(str(cell))

          # Check if cell contains any header keyword
          for keyword in HEADER_KEYWORDS:
            if keyword in cell_canon:
              keyword_matches += 1
              break

      # A good header row should have:
      # - At least 3 keyword matches
      # - At least 4 non-empty cells
      if keyword_matches >= 3 and non_empty_cells >= 4:
        if keyword_matches > max_keyword_matches:
          max_keyword_matches = keyword_matches
          header_row_idx = idx

    # If header row found and it's not row 0, reprocess the DataFrame
    if header_row_idx is not None and header_row_idx > 0:
      # Use the detected row as column names
      df.columns = df.iloc[header_row_idx]
      # Drop all rows before and including the header row
      df = df.iloc[header_row_idx + 1:].reset_index(drop=True)

    # Remove empty rows after the header
    mask = ~(df.isna().all(axis=1) | (df.astype(str).apply(lambda x: x.str.strip() == "").all(axis=1)))
    df = df[mask].reset_index(drop=True)

    return df

  def _try_html():
    try:
      tables = pd.read_html(path_or_file)
      if tables and len(tables) > 0:
        return _apply_header_detection_to_df(tables[0])
    except Exception:
      return None
    return None

  def _try_csv():
    try:
      df = pd.read_csv(path_or_file)
      return _apply_header_detection_to_df(df)
    except Exception:
      pass
    try:
      df = pd.read_csv(path_or_file, sep="\t")
      return _apply_header_detection_to_df(df)
    except Exception:
      return None

  def _try_tolerant_xls():
    """Read a recoverable legacy XLS whose OLE container fails xlrd's strict check."""
    book = None
    try:
      import xlrd

      # Some portal exports contain duplicated OLE allocation entries. Excel can
      # open them, but xlrd's default strict validation raises CompDocError before
      # pandas ever gets a chance to inspect or locate the heading row.
      book = xlrd.open_workbook(p, ignore_workbook_corruption=True)
      df = pd.read_excel(book, header=None)
      return _apply_header_detection_to_df(df)
    except Exception:
      return None
    finally:
      if book is not None:
        try:
          book.release_resources()
        except Exception:
          pass

  # CSV explicit
  if ext == ".csv":
    df = _try_csv()
    if df is not None:
      return df
    raise ValueError(f"Could not read CSV file: {os.path.basename(p)}")

  # XLSX/XLSM
  if ext in (".xlsx", ".xlsm", ".xltx", ".xltm"):
    try:
      return _find_and_clean_header(path_or_file, engine="openpyxl")
    except Exception:
      # common: bank/portal exports saved as HTML but named .xlsx
      dfh = _try_html()
      if dfh is not None:
        return dfh
      # common: text/csv renamed to xlsx
      dfc = _try_csv()
      if dfc is not None:
        return dfc
      raise ValueError(
        f"Invalid/corrupted .xlsx: {os.path.basename(p)}. "
        "Open in Excel -> Save As .xlsx -> upload again."
      )

  # XLS (Excel 97-2003)
  if ext == ".xls":
    # Use xlrd's tolerant mode first. It behaves normally for healthy workbooks
    # and also accepts portal exports with recoverable OLE allocation issues.
    dft = _try_tolerant_xls()
    if dft is not None:
      return dft

    # Keep the standard xlrd path as a fallback so its error can be reported.
    try:
      return _find_and_clean_header(path_or_file, engine="xlrd")
    except Exception as xlrd_err:
      xlrd_error = str(xlrd_err)

    # Try pandas default engine (may auto-detect)
    try:
      df = pd.read_excel(path_or_file)
      return _apply_header_detection_to_df(df)
    except Exception:
      pass

    # Try openpyxl (in case it's actually xlsx renamed to xls)
    try:
      return _find_and_clean_header(path_or_file, engine="openpyxl")
    except Exception:
      pass

    # Try HTML (common for bank exports)
    dfh = _try_html()
    if dfh is not None:
      return dfh

    # Try CSV
    dfc = _try_csv()
    if dfc is not None:
      return dfc

    raise ValueError(
      f"Could not read .xls file: {os.path.basename(p)}. Error: {xlrd_error}. "
      "Try opening in Excel and Save As .xlsx format."
    )

  # Unknown ext: try xlsx -> html -> csv
  try:
    return _find_and_clean_header(path_or_file, engine="openpyxl")
  except Exception:
    dfh = _try_html()
    if dfh is not None:
      return dfh
    dfc = _try_csv()
    if dfc is not None:
      return dfc

  raise ValueError(f"Unsupported/unreadable file: {os.path.basename(p)}")

def _resolve_required_cols(
  df: pd.DataFrame,
  required: Dict[str, str],
  mapping: Optional[Dict[str, str]] = None,
) -> Dict[str, str]:
  mapping = mapping or {}

  cols: Dict[str, str] = {}
  missing: List[str] = []
  for logical, legacy_label in required.items():
    ai_col = (mapping.get(logical) or "").strip()
    if ai_col and ai_col in df.columns:
      cols[logical] = ai_col
      continue

    if ai_col:
      found = _find_col(df, ai_col)
      if found:
        cols[logical] = found
        continue

    found = _find_col(df, legacy_label)
    if found:
      cols[logical] = found
      continue

    missing.append(f"{logical} (expected like '{legacy_label}')")

  if missing:
    raise ValueError(
      "Missing required fields: "
      + ", ".join(missing)
      + f". Found columns: {list(df.columns)}"
    )
  return cols

def prep_portal(df: pd.DataFrame, source_file: str, mapping: Optional[Dict[str, str]] = None) -> pd.DataFrame:
  df = df.copy()

  # ✅ FILTER RULES:
  # 1) Ignore any TRNX Type containing "amex"
  # 2) For "void sale": ignore void row AND corresponding SALE row by RRN + AUTH
  trnx_col = _find_col(df, "TRNX Type")
  if trnx_col:
    s = df[trnx_col].astype(str).str.strip()

    amex_mask = s.str.contains(r"\bamex\b", case=False, na=False)
    if amex_mask.any():
      df = df[~amex_mask].copy()
      s = df[trnx_col].astype(str).str.strip()

    void_mask = s.str.contains(r"\bvoid\b", case=False, na=False)
    if void_mask.any():
      rrn_col = _find_col_any(df, [
        "RRN",
        "Retrieval Reference Number",
        "Retrieval Ref No",
        "Retrieval Ref",
        "RRN No",
      ])
      auth_col = _find_col_any(df, [
        "AUTH",
        "Auth",
        "AUTH CODE",
        "Auth Code",
        "Authorization Code",
        "Approval Code",
        "Auth No",
      ])

      if rrn_col and auth_col:
        rrn_norm = df[rrn_col].apply(_norm_id)
        auth_norm = df[auth_col].apply(_norm_id)

        void_pairs = set(
          (r, a)
          for r, a in zip(rrn_norm[void_mask], auth_norm[void_mask])
          if r and a
        )

        keep = ~void_mask
        non_void = ~void_mask

        # ✅ FIXED: make pair mask a pandas Series aligned to df.index (prevents misalignment)
        pair_mask = pd.Series(
          [(r, a) in void_pairs for r, a in zip(rrn_norm, auth_norm)],
          index=df.index
        )

        match_void_pair = (
          non_void
          & rrn_norm.astype(str).ne("")
          & auth_norm.astype(str).ne("")
          & pair_mask
        )

        keep = keep & ~match_void_pair
        df = df[keep].copy()
      else:
        df = df[~void_mask].copy()

  cols = _resolve_required_cols(
    df,
    required={
      "mid": DEFAULT_PORTAL_COLS["MID"],
      "tid": DEFAULT_PORTAL_COLS["TID"],
      "card": DEFAULT_PORTAL_COLS["CARD NUMBER"],
      "amount": DEFAULT_PORTAL_COLS["AMOUNT"],
    },
    mapping=mapping,
  )

  out = pd.DataFrame({
    "mid": df[cols["mid"]],
    "tid": df[cols["tid"]],
    "card_raw": df[cols["card"]],
    "amount": df[cols["amount"]],
  })

  raw_cols = list(df.columns)
  out["raw_cols"] = json.dumps(raw_cols)
  out["raw_json"] = df.apply(
    lambda r: json.dumps(
      {k: (None if pd.isna(v) else (v.item() if hasattr(v, "item") else v)) for k, v in r.to_dict().items()},
      default=str
    ),
    axis=1
  )

  # ✅ transaction date (best-effort; None if column not found)
  _dc = _find_date_col(df)
  if _dc:
    out["txn_date_norm"] = df[_dc].apply(_norm_date)
  else:
    out["txn_date_norm"] = ""

  out["mid_norm"] = out["mid"].apply(_norm_id)
  out["tid_norm"] = out["tid"].apply(_norm_id)
  fl = out["card_raw"].apply(_card_first_last)
  out["card_first4"] = fl.apply(lambda x: x[0])
  out["card_last4"] = fl.apply(lambda x: x[1])
  out["amount_norm"] = out["amount"].apply(_norm_amount)

  out["match_key"] = out.apply(
    lambda r: f'{r["mid_norm"]}|{r["tid_norm"]}|{r["card_first4"]}|{r["card_last4"]}|{r["amount_norm"]}',
    axis=1,
  )
  out["source_file"] = source_file
  return out[["match_key","mid_norm","tid_norm","card_raw","card_first4","card_last4","amount_norm","source_file","raw_cols","raw_json","txn_date_norm"]]

def prep_bank(df: pd.DataFrame, source_file: str, mapping: Optional[Dict[str, str]] = None) -> pd.DataFrame:
  df = df.copy()

  # ✅ BANK FILTER RULES:
  # 1) Ignore completely empty rows
  # 2) Ignore rows where ONLY "WEBXPAY INCOME" has a value (everything else blank)
  df = df.replace(r"^\s*$", pd.NA, regex=True)
  df = df.dropna(how="all").copy()

  income_col = _find_col_any(df, [
    "WEBXPAY INCOME",
    "WEBXPAY INCOME (LKR)",
    "WEBXPAY INCOME LKR",
    "WEBXPAY Income",
    "Webxpay Income",
    "WEBXPAY_INCOME",
  ])

  if income_col:
    other_cols = [c for c in df.columns if c != income_col]
    if other_cols:
      mask_only_income = df[income_col].notna() & df[other_cols].isna().all(axis=1)
      if mask_only_income.any():
        df = df.loc[~mask_only_income].copy()

  cols = _resolve_required_cols(
    df,
    required={
      "mid": DEFAULT_BANK_COLS["MERCHANTID"],
      "tid": DEFAULT_BANK_COLS["TID"],
      "card": DEFAULT_BANK_COLS["CARDNUMBER_MASKED"],
      "amount": DEFAULT_BANK_COLS["GROSSSALES"],
    },
    mapping=mapping,
  )

  out = pd.DataFrame({
    "merchantid": df[cols["mid"]],
    "tid": df[cols["tid"]],
    "card_masked": df[cols["card"]],
    "amount": df[cols["amount"]],
  })

  raw_cols = list(df.columns)
  out["raw_cols"] = json.dumps(raw_cols)
  out["raw_json"] = df.apply(
    lambda r: json.dumps(
      {k: (None if pd.isna(v) else (v.item() if hasattr(v, "item") else v)) for k, v in r.to_dict().items()},
      default=str
    ),
    axis=1
  )

  # ✅ transaction date (best-effort; None if column not found)
  _dc = _find_date_col(df)
  if _dc:
    out["txn_date_norm"] = df[_dc].apply(_norm_date)
  else:
    out["txn_date_norm"] = ""

  out["mid_norm"] = out["merchantid"].apply(_norm_id)
  out["tid_norm"] = out["tid"].apply(_norm_id)
  fl = out["card_masked"].apply(_card_first_last)
  out["card_first4"] = fl.apply(lambda x: x[0])
  out["card_last4"] = fl.apply(lambda x: x[1])
  out["amount_norm"] = out["amount"].apply(_norm_amount)

  out["match_key"] = out.apply(
    lambda r: f'{r["mid_norm"]}|{r["tid_norm"]}|{r["card_first4"]}|{r["card_last4"]}|{r["amount_norm"]}',
    axis=1,
  )
  out["source_file"] = source_file
  return out[["match_key","mid_norm","tid_norm","card_masked","card_first4","card_last4","amount_norm","source_file","raw_cols","raw_json","txn_date_norm"]]

def _pool_from_rows(rows: List[dict]) -> Dict[str, List[int]]:
  pool: Dict[str, List[int]] = {}
  for r in rows:
    pool.setdefault(r["match_key"], []).append(r["id"])
  return pool


def reconcile_and_update_db(
  conn,
  new_portal: pd.DataFrame,
  new_bank: pd.DataFrame,
  user_id: int,
  run_id: Optional[int] = None,
  *,
  open_portal_table: str = "open_portal",
  open_bank_table: str = "open_bank",
  channel: Optional[str] = None,
  bank: Optional[str] = None,
  metric: str = "gmv",
):
  """Consumes new rows and updates open_* tables in the DB.
  - Deletes matched old rows (and logs rows for undo)
  - Inserts unmatched new rows
  - ALSO writes to global MySQL tables:
      unreconciled_portal / unreconciled_bank
      reconciled_portal / reconciled_bank
  Returns stats dict.
  """
  open_portal_rows = conn.execute(
    f"SELECT id, match_key FROM {open_portal_table} WHERE user_id=?",
    (int(user_id),)
  ).fetchall()
  open_bank_rows = conn.execute(
    f"SELECT id, match_key FROM {open_bank_table} WHERE user_id=?",
    (int(user_id),)
  ).fetchall()
  open_portal_pool = _pool_from_rows([dict(r) for r in open_portal_rows])
  open_bank_pool   = _pool_from_rows([dict(r) for r in open_bank_rows])

  # ✅ alt_match_key support: build alt pool from open_portal for step-3 fallback
  has_alt_key = "alt_match_key" in new_portal.columns
  open_portal_alt_pool: Dict[str, List[int]] = {}
  if has_alt_key:
    try:
      alt_rows = conn.execute(
        f"SELECT id, alt_match_key FROM {open_portal_table} WHERE user_id=? AND alt_match_key IS NOT NULL AND alt_match_key != ''",
        (int(user_id),)
      ).fetchall()
      for r in alt_rows:
        ak = r.get("alt_match_key", "") or ""
        if ak:
          open_portal_alt_pool.setdefault(ak, []).append(r["id"])
    except Exception:
      pass  # column may not exist in older installs

  new_bank_pool: Dict[str, List[int]] = {}
  for idx, r in new_bank.reset_index(drop=True).iterrows():
    new_bank_pool.setdefault(r["match_key"], []).append(idx)

  matched_this_run = []

  # 1) Match new portal vs new bank first (same upload)
  #    Try primary match_key first; if unmatched and has alt_match_key, try alt key.
  portal_unmatched_idx = []
  for pidx, prow in new_portal.reset_index(drop=True).iterrows():
    key = prow["match_key"]
    if key in new_bank_pool and new_bank_pool[key]:
      bidx = new_bank_pool[key].pop()
      matched_this_run.append(("new_portal", pidx, "new_bank", bidx, key))
    elif has_alt_key:
      alt_key = prow["alt_match_key"]
      if alt_key and alt_key != key and alt_key in new_bank_pool and new_bank_pool[alt_key]:
        bidx = new_bank_pool[alt_key].pop()
        matched_this_run.append(("new_portal", pidx, "new_bank", bidx, alt_key))
      else:
        portal_unmatched_idx.append(pidx)
    else:
      portal_unmatched_idx.append(pidx)

  # Remaining new bank unmatched
  bank_unmatched_idx = []
  for key, lst in new_bank_pool.items():
    bank_unmatched_idx.extend(lst)

  # 2) Match remaining new portal vs OPEN BANK
  #    Try primary match_key; fallback to alt_match_key for late-night rows.
  final_portal_unmatched = []
  bank_ids_to_delete = []
  for pidx in portal_unmatched_idx:
    key = new_portal.iloc[pidx]["match_key"]
    if key in open_bank_pool and open_bank_pool[key]:
      bid = open_bank_pool[key].pop()
      bank_ids_to_delete.append(bid)
      matched_this_run.append(("new_portal", pidx, "open_bank", bid, key))
    elif has_alt_key:
      alt_key = new_portal.iloc[pidx]["alt_match_key"]
      if alt_key and alt_key != key and alt_key in open_bank_pool and open_bank_pool[alt_key]:
        bid = open_bank_pool[alt_key].pop()
        bank_ids_to_delete.append(bid)
        matched_this_run.append(("new_portal", pidx, "open_bank", bid, alt_key))
      else:
        final_portal_unmatched.append(pidx)
    else:
      final_portal_unmatched.append(pidx)

  # 3) Match remaining new bank vs OPEN PORTAL
  #    Try primary open_portal_pool; fallback to open_portal_alt_pool.
  final_bank_unmatched = []
  portal_ids_to_delete = []
  for bidx in bank_unmatched_idx:
    key = new_bank.iloc[bidx]["match_key"]
    if key in open_portal_pool and open_portal_pool[key]:
      pid = open_portal_pool[key].pop()
      portal_ids_to_delete.append(pid)
      matched_this_run.append(("open_portal", pid, "new_bank", bidx, key))
    elif has_alt_key and key in open_portal_alt_pool and open_portal_alt_pool[key]:
      pid = open_portal_alt_pool[key].pop()
      portal_ids_to_delete.append(pid)
      matched_this_run.append(("open_portal", pid, "new_bank", bidx, key))
    else:
      final_bank_unmatched.append(bidx)

  # Apply deletions (and log rows for undo); also return maps for reconciled insert + global clean-up
  def _log_deleted_portal(ids: List[int]) -> Dict[int, dict]:
    out: Dict[int, dict] = {}
    if not run_id or not ids:
      return out
    qs = ",".join(["?"] * len(ids))
    rows = conn.execute(
      f"SELECT id, match_key, mid, tid, card_raw, card_first4, card_last4, amount, source_file, raw_cols, raw_json, transaction_date, inserted_at FROM {open_portal_table} WHERE user_id=? AND id IN ({qs})",
      [int(user_id)] + [int(i) for i in ids]
    ).fetchall()
    if not rows:
      return out
    out = {int(r["id"]): dict(r) for r in rows}

    conn.executemany(
      """INSERT OR REPLACE INTO recon_deleted_portal(
           run_id, user_id, channel, bank, open_table, orig_id, match_key, mid, tid, card_raw, card_first4, card_last4,
           amount, source_file, raw_cols, raw_json, transaction_date, inserted_at
         ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
      [
        (
          int(run_id), int(user_id), channel, bank, open_portal_table, int(r["id"]), r["match_key"], r["mid"], r["tid"], r["card_raw"],
          r["card_first4"], r["card_last4"], r["amount"], r["source_file"], r["raw_cols"], r["raw_json"], r.get("transaction_date"), r["inserted_at"]
        )
        for r in rows
      ]
    )
    return out

  def _log_deleted_bank(ids: List[int]) -> Dict[int, dict]:
    out: Dict[int, dict] = {}
    if not run_id or not ids:
      return out
    qs = ",".join(["?"] * len(ids))
    rows = conn.execute(
      f"SELECT id, match_key, merchantid, tid, card_masked, card_first4, card_last4, amount, source_file, raw_cols, raw_json, transaction_date, inserted_at FROM {open_bank_table} WHERE user_id=? AND id IN ({qs})",
      [int(user_id)] + [int(i) for i in ids]
    ).fetchall()
    if not rows:
      return out
    out = {int(r["id"]): dict(r) for r in rows}

    conn.executemany(
      """INSERT OR REPLACE INTO recon_deleted_bank(
           run_id, user_id, channel, bank, open_table, orig_id, match_key, merchantid, tid, card_masked, card_first4, card_last4,
           amount, source_file, raw_cols, raw_json, transaction_date, inserted_at
         ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
      [
        (
          int(run_id), int(user_id), channel, bank, open_bank_table, int(r["id"]), r["match_key"], r["merchantid"], r["tid"], r["card_masked"],
          r["card_first4"], r["card_last4"], r["amount"], r["source_file"], r["raw_cols"], r["raw_json"], r.get("transaction_date"), r["inserted_at"]
        )
        for r in rows
      ]
    )
    return out

  deleted_portal_map = _log_deleted_portal(portal_ids_to_delete)
  deleted_bank_map   = _log_deleted_bank(bank_ids_to_delete)

  # Insert reconciled rows (both sides) for ALL matches
  rec_portal_rows = []
  rec_bank_rows = []

  def _portal_from_new(idx: int) -> dict:
    r = new_portal.iloc[idx]
    return {
      "match_key": r["match_key"],
      "mid": r.get("mid_norm"),
      "tid": r.get("tid_norm"),
      "card_raw": r.get("card_raw"),
      "card_first4": r.get("card_first4"),
      "card_last4": r.get("card_last4"),
      "amount": float(r.get("amount_norm") or 0.0),
      "source_file": r.get("source_file"),
      "raw_cols": r.get("raw_cols"),
      "raw_json": r.get("raw_json"),
      "transaction_date": r.get("txn_date_norm") or None,
    }

  def _bank_from_new(idx: int) -> dict:
    r = new_bank.iloc[idx]
    return {
      "match_key": r["match_key"],
      "merchantid": r.get("mid_norm"),
      "tid": r.get("tid_norm"),
      "card_masked": r.get("card_masked"),
      "card_first4": r.get("card_first4"),
      "card_last4": r.get("card_last4"),
      "amount": float(r.get("amount_norm") or 0.0),
      "source_file": r.get("source_file"),
      "raw_cols": r.get("raw_cols"),
      "raw_json": r.get("raw_json"),
      "transaction_date": r.get("txn_date_norm") or None,
    }

  for a_src, a_id, b_src, b_id, key in matched_this_run:
    # portal side
    if a_src == "new_portal":
      pr = _portal_from_new(a_id)
      rec_portal_rows.append((
        int(user_id), int(run_id) if run_id else None, channel, bank,
        pr["match_key"], pr["mid"], pr["tid"], pr["card_raw"], pr["card_first4"], pr["card_last4"],
        pr["amount"], pr["source_file"], pr["raw_cols"], pr["raw_json"], pr.get("transaction_date"), metric
      ))
    elif a_src == "open_portal":
      r = deleted_portal_map.get(int(a_id))
      if r:
        rec_portal_rows.append((
          int(user_id), int(run_id) if run_id else None, channel, bank,
          r["match_key"], r.get("mid"), r.get("tid"), r.get("card_raw"), r.get("card_first4"), r.get("card_last4"),
          float(r.get("amount") or 0.0), r.get("source_file"), r.get("raw_cols"), r.get("raw_json"), r.get("transaction_date"), metric
        ))

    # bank side
    if b_src == "new_bank":
      br = _bank_from_new(b_id)
      rec_bank_rows.append((
        int(user_id), int(run_id) if run_id else None, channel, bank,
        br["match_key"], br["merchantid"], br["tid"], br["card_masked"], br["card_first4"], br["card_last4"],
        br["amount"], br["source_file"], br["raw_cols"], br["raw_json"], br.get("transaction_date"), metric
      ))
    elif b_src == "open_bank":
      r = deleted_bank_map.get(int(b_id))
      if r:
        rec_bank_rows.append((
          int(user_id), int(run_id) if run_id else None, channel, bank,
          r["match_key"], r.get("merchantid"), r.get("tid"), r.get("card_masked"), r.get("card_first4"), r.get("card_last4"),
          float(r.get("amount") or 0.0), r.get("source_file"), r.get("raw_cols"), r.get("raw_json"), r.get("transaction_date"), metric
        ))

  if rec_portal_rows:
    conn.executemany(
      """INSERT INTO reconciled_portal(
           user_id, run_id, channel, bank, match_key, mid, tid, card_raw, card_first4, card_last4,
           amount, source_file, raw_cols, raw_json, transaction_date, `type`
         ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
      rec_portal_rows
    )
  if rec_bank_rows:
    conn.executemany(
      """INSERT INTO reconciled_bank(
           user_id, run_id, channel, bank, match_key, merchantid, tid, card_masked, card_first4, card_last4,
           amount, source_file, raw_cols, raw_json, transaction_date, `type`
         ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
      rec_bank_rows
    )

  # Remove matched open rows from global unreconciled tables (delete by composite identity)
  if deleted_portal_map:
    conn.executemany(
      "DELETE FROM unreconciled_portal WHERE user_id=? AND channel=? AND bank=? AND open_table=? AND match_key=? AND inserted_at=?",
      [
        (int(user_id), channel, bank, open_portal_table, r["match_key"], r["inserted_at"])
        for r in deleted_portal_map.values()
      ]
    )
  if deleted_bank_map:
    conn.executemany(
      "DELETE FROM unreconciled_bank WHERE user_id=? AND channel=? AND bank=? AND open_table=? AND match_key=? AND inserted_at=?",
      [
        (int(user_id), channel, bank, open_bank_table, r["match_key"], r["inserted_at"])
        for r in deleted_bank_map.values()
      ]
    )

  if portal_ids_to_delete:
    conn.executemany(
      f"DELETE FROM {open_portal_table} WHERE user_id=? AND id=?",
      [(int(user_id), i) for i in portal_ids_to_delete]
    )
  if bank_ids_to_delete:
    conn.executemany(
      f"DELETE FROM {open_bank_table} WHERE user_id=? AND id=?",
      [(int(user_id), i) for i in bank_ids_to_delete]
    )

  now_ts = datetime.utcnow().strftime("%Y-%m-%d %H:%M:%S")

  # Insert remaining unmatched new portal rows
  if final_portal_unmatched:
    rows = []
    global_rows = []
    for pidx in final_portal_unmatched:
      r = new_portal.iloc[pidx]
      _td = r.get("txn_date_norm") or None
      if _td == "":
        _td = None
      _alt_mk = r.get("alt_match_key", "") or None
      if _alt_mk == "":
        _alt_mk = None
      rows.append((
        int(user_id),
        int(run_id) if run_id else None,
        r["match_key"],
        _alt_mk,
        r["mid_norm"],
        r["tid_norm"],
        r["card_raw"],
        r["card_first4"],
        r["card_last4"],
        r["amount_norm"],
        r["source_file"],
        r.get("raw_cols"),
        r.get("raw_json"),
        _td,
        now_ts,
      ))
      global_rows.append((
        int(user_id), channel, bank, open_portal_table, int(run_id) if run_id else None,
        r["match_key"], r["mid_norm"], r["tid_norm"], r["card_raw"], r["card_first4"], r["card_last4"],
        r["amount_norm"], r["source_file"], r.get("raw_cols"), r.get("raw_json"), _td, now_ts, metric
      ))
    conn.executemany(
      f"""INSERT INTO {open_portal_table}(
            user_id, run_id, match_key, alt_match_key, mid, tid, card_raw, card_first4, card_last4, amount, source_file,
            raw_cols, raw_json, transaction_date, inserted_at
          ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
      rows
    )
    conn.executemany(
      """INSERT INTO unreconciled_portal(
           user_id, channel, bank, open_table, run_id, match_key, mid, tid, card_raw, card_first4, card_last4,
           amount, source_file, raw_cols, raw_json, transaction_date, inserted_at, `type`
         ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
      global_rows
    )

  # Insert remaining unmatched new bank rows
  if final_bank_unmatched:
    rows = []
    global_rows = []
    for bidx in final_bank_unmatched:
      r = new_bank.iloc[bidx]
      _td = r.get("txn_date_norm") or None
      if _td == "":
        _td = None
      rows.append((
        int(user_id),
        int(run_id) if run_id else None,
        r["match_key"],
        r["mid_norm"],
        r["tid_norm"],
        r["card_masked"],
        r["card_first4"],
        r["card_last4"],
        r["amount_norm"],
        r["source_file"],
        r.get("raw_cols"),
        r.get("raw_json"),
        _td,
        now_ts,
      ))
      global_rows.append((
        int(user_id), channel, bank, open_bank_table, int(run_id) if run_id else None,
        r["match_key"], r["mid_norm"], r["tid_norm"], r["card_masked"], r["card_first4"], r["card_last4"],
        r["amount_norm"], r["source_file"], r.get("raw_cols"), r.get("raw_json"), _td, now_ts, metric
      ))
    conn.executemany(
      f"""INSERT INTO {open_bank_table}(
            user_id, run_id, match_key, merchantid, tid, card_masked, card_first4, card_last4, amount, source_file,
            raw_cols, raw_json, transaction_date, inserted_at
          ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
      rows
    )
    conn.executemany(
      """INSERT INTO unreconciled_bank(
           user_id, channel, bank, open_table, run_id, match_key, merchantid, tid, card_masked, card_first4, card_last4,
           amount, source_file, raw_cols, raw_json, transaction_date, inserted_at, `type`
         ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
      global_rows
    )

  return {
    "matched_count": len(matched_this_run),
    "new_portal_rows": int(len(new_portal)),
    "new_bank_rows": int(len(new_bank)),
    "inserted_portal": int(len(final_portal_unmatched)),
    "inserted_bank": int(len(final_bank_unmatched)),
    "deleted_open_portal": int(len(portal_ids_to_delete)),
    "deleted_open_bank": int(len(bank_ids_to_delete)),
  }


def export_unreconciled(
  conn,
  out_path: str,
  user_id: int,
  *,
  open_portal_table: str = "open_portal",
  open_bank_table: str = "open_bank",
  channel: str = "",
  bank: str = "",
  portal_sheet_name: str = "Unreconciled_Portal",
  bank_sheet_name: str = "Unreconciled_Bank",
):
  """Export unreconciled rows.

  Requirements:
  - Export columns must NOT be hardcoded; use the exact uploaded columns.
  - Add a column showing the date it first became unreconciled.
  - Highlight rows: >=7 days (yellow), >=14 days (red).

  If channel + bank are provided the global unreconciled_portal / unreconciled_bank
  tables are used as the source of truth so that manual DB deletions are immediately
  reflected in the download.  Falls back to open_* tables when not provided.
  """
  def _safe_date_only(inserted_at: str) -> str:
    if not inserted_at:
      return ""
    return str(inserted_at)[:10]

  def _build_df(table: str, global_table: str = "", ch: str = "", bk: str = "") -> pd.DataFrame:
    if global_table and ch and bk:
      rows = conn.execute(
        f"SELECT raw_cols, raw_json, source_file, inserted_at FROM {global_table} "
        f"WHERE user_id=? AND channel=? AND bank=? AND `type`='gmv' ORDER BY inserted_at DESC",
        (int(user_id), ch, bk)
      ).fetchall()
    else:
      rows = conn.execute(
        f"SELECT raw_cols, raw_json, source_file, inserted_at FROM {table} WHERE user_id=? ORDER BY inserted_at DESC",
        (int(user_id),)
      ).fetchall()
    if not rows:
      return pd.DataFrame()

    col_order: List[str] = []
    seen = set()
    parsed_rows = []
    for rr in rows:
      raw_cols = []
      if rr["raw_cols"]:
        try:
          raw_cols = json.loads(rr["raw_cols"])
        except Exception:
          raw_cols = []
      for c in raw_cols:
        if c not in seen:
          seen.add(c)
          col_order.append(c)

      payload = {}
      if rr["raw_json"]:
        try:
          payload = json.loads(rr["raw_json"])
        except Exception:
          payload = {}
      payload = dict(payload)

      # Some older/custom flows did not populate raw_cols. Include every key in
      # raw_json so their current open balance still exports with all columns.
      for c in payload.keys():
        if c not in seen:
          seen.add(c)
          col_order.append(c)

      # ✅ FIXED INDENTATION (was causing syntax error)
      fixed = {}
      for k, v in payload.items():
        if v is None or (isinstance(v, float) and pd.isna(v)):
          fixed[k] = ""
        else:
          fixed[k] = str(v)
      payload = fixed

      payload["SOURCE_FILE"] = rr["source_file"]
      payload["FIRST_UNRECONCILED_DATE"] = _safe_date_only(rr["inserted_at"])
      parsed_rows.append(payload)

    for c in ["SOURCE_FILE", "FIRST_UNRECONCILED_DATE"]:
      if c not in seen:
        col_order.append(c)

    df = pd.DataFrame(parsed_rows)
    return df.reindex(columns=col_order)

  portal_df = _build_df(open_portal_table, "unreconciled_portal", channel, bank)
  bank_df   = _build_df(open_bank_table,   "unreconciled_bank",   channel, bank)

  yellow = PatternFill(start_color="FFF59D", end_color="FFF59D", fill_type="solid")
  red    = PatternFill(start_color="FF8A80", end_color="FF8A80", fill_type="solid")

  def _apply_aging(ws, first_date_col_idx: int):
    today = date.today()
    for r in range(2, ws.max_row + 1):
      v = ws.cell(row=r, column=first_date_col_idx).value
      if not v:
        continue
      try:
        d0 = datetime.strptime(str(v)[:10], "%Y-%m-%d").date()
      except Exception:
        continue
      age = (today - d0).days
      fill = red if age >= 14 else (yellow if age >= 7 else None)
      if fill is None:
        continue
      for c in range(1, ws.max_column + 1):
        ws.cell(row=r, column=c).fill = fill

  with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
    portal_df.to_excel(writer, index=False, sheet_name=portal_sheet_name)
    bank_df.to_excel(writer, index=False, sheet_name=bank_sheet_name)

    wb = writer.book
    for sheet_name, df in [(portal_sheet_name, portal_df), (bank_sheet_name, bank_df)]:
      ws = wb[sheet_name]
      if df.empty:
        continue
      try:
        col_idx = list(df.columns).index("FIRST_UNRECONCILED_DATE") + 1
      except ValueError:
        continue
      _apply_aging(ws, col_idx)


def export_report(
  conn,
  out_path: str,
  user_id: int,
  *,
  channel: str = "",
  bank: str = "",
  type_filter: str = "",
  status: str = "unreconciled",
  date_from: str = "",
  date_to: str = "",
):
  """Export reconciled or unreconciled rows for a specific channel/bank/type/date range.

  Reconstructs original uploaded columns from raw_cols/raw_json.
  status='reconciled'   → queries reconciled_portal / reconciled_bank
  status='unreconciled' → queries unreconciled_portal / unreconciled_bank
  Date range filters on reconciled_at (reconciled) or inserted_at (unreconciled).
  """
  if status == "reconciled":
    portal_table = "reconciled_portal"
    bank_table   = "reconciled_bank"
    date_col     = "reconciled_at"
    date_label   = "RECONCILED_DATE"
    portal_sheet = "Reconciled_Portal"
    bank_sheet   = "Reconciled_Bank"
  else:
    portal_table = "unreconciled_portal"
    bank_table   = "unreconciled_bank"
    date_col     = "inserted_at"
    date_label   = "FIRST_UNRECONCILED_DATE"
    portal_sheet = "Unreconciled_Portal"
    bank_sheet   = "Unreconciled_Bank"

  def _build_where(extra_params: list) -> tuple[str, list]:
    parts = ["user_id = %s"]
    params: list = [int(user_id)]
    if channel:
      parts.append("channel = %s")
      params.append(channel)
    if bank:
      # HNB IPG GMV and HNB Revenue store gateway names as bank (e.g. "HNB - USD")
      if bank in ("hnb_ipg_gmv", "hnb_revenue"):
        parts.append("UPPER(bank) LIKE 'HNB %'")
        if not channel:
          parts.append("channel = 'ipg'")
        if bank == "hnb_ipg_gmv" and not type_filter:
          parts.append("(`type`='gmv' OR `type` IS NULL OR `type`='')")
        elif bank == "hnb_revenue" and not type_filter:
          parts.append("(`type`='gmv' OR `type` IS NULL OR `type`='')")
          parts.append("revenue IS NOT NULL")
      else:
        parts.append("bank = %s")
        params.append(bank)
    if type_filter:
      parts.append("`type` = %s")
      params.append(type_filter)
    if date_from and date_to:
      parts.append(f"DATE({date_col}) BETWEEN %s AND %s")
      params.extend([date_from, date_to])
    elif date_from:
      parts.append(f"DATE({date_col}) >= %s")
      params.append(date_from)
    elif date_to:
      parts.append(f"DATE({date_col}) <= %s")
      params.append(date_to)
    return " AND ".join(parts), params

  # For HNB modes, include all DB columns alongside raw_json data
  is_hnb = bank in ("hnb_ipg_gmv", "hnb_revenue")

  # DB columns to append after raw_json data (portal vs bank differ slightly)
  PORTAL_DB_COLS = [
    ("bank",             "GATEWAY"),
    ("channel",          "CHANNEL"),
    ("amount",           "DB_AMOUNT"),
    ("mid",              "MID"),
    ("tid",              "TID"),
    ("card_raw",         "CARD_RAW"),
    ("card_first4",      "CARD_FIRST4"),
    ("card_last4",       "CARD_LAST4"),
    ("transaction_date", "TRANSACTION_DATE"),
    ("type",             "TYPE"),
    ("revenue",          "REVENUE"),
    ("match_key",        "MATCH_KEY"),
  ]
  BANK_DB_COLS = [
    ("bank",             "GATEWAY"),
    ("channel",          "CHANNEL"),
    ("amount",           "DB_AMOUNT"),
    ("merchantid",       "MERCHANTID"),
    ("tid",              "TID"),
    ("card_masked",      "CARD_MASKED"),
    ("card_first4",      "CARD_FIRST4"),
    ("card_last4",       "CARD_LAST4"),
    ("transaction_date", "TRANSACTION_DATE"),
    ("type",             "TYPE"),
    ("match_key",        "MATCH_KEY"),
  ]

  def _query_df(table: str) -> pd.DataFrame:
    where_clause, params = _build_where([])
    sql = (
      f"SELECT raw_cols, raw_json, source_file, {date_col} AS _date_col, "
      f"bank, channel, amount, tid, card_first4, card_last4, transaction_date, `type`, match_key, "
      + ("mid, card_raw, revenue " if "portal" in table else "merchantid, card_masked ")
      + f"FROM {table} WHERE {where_clause} ORDER BY {date_col} DESC"
    )
    # Use raw connection to pass list params directly
    rows = conn.execute(sql.replace("%s", "?"), tuple(params)).fetchall()
    if not rows:
      return pd.DataFrame()

    extra_db_cols = PORTAL_DB_COLS if "portal" in table else BANK_DB_COLS

    col_order: List[str] = []
    seen: set = set()
    parsed_rows = []
    for rr in rows:
      raw_cols_val: list = []
      if rr["raw_cols"]:
        try:
          raw_cols_val = json.loads(rr["raw_cols"])
        except Exception:
          raw_cols_val = []
      for c in raw_cols_val:
        if c not in seen:
          seen.add(c)
          col_order.append(c)

      payload: dict = {}
      if rr["raw_json"]:
        try:
          payload = json.loads(rr["raw_json"])
        except Exception:
          payload = {}

      fixed: dict = {}
      for k, v in payload.items():
        if v is None or (isinstance(v, float) and pd.isna(v)):
          fixed[k] = ""
        else:
          fixed[k] = str(v)
      payload = fixed

      payload["SOURCE_FILE"] = rr["source_file"] or ""
      date_val = rr["_date_col"]
      payload[date_label] = str(date_val)[:10] if date_val else ""

      # Append all DB columns for HNB (or just SOURCE_FILE/date for others)
      if is_hnb:
        for db_col, label in extra_db_cols:
          try:
            val = rr[db_col]
          except (KeyError, IndexError):
            val = None
          if val is None or (isinstance(val, float) and pd.isna(val)):
            payload[label] = ""
          else:
            payload[label] = val

      parsed_rows.append(payload)

    for c in ["SOURCE_FILE", date_label]:
      if c not in seen:
        col_order.append(c)

    if is_hnb:
      for _, label in extra_db_cols:
        if label not in seen:
          col_order.append(label)

    df = pd.DataFrame(parsed_rows)
    return df.reindex(columns=col_order)

  portal_df = _query_df(portal_table)
  bank_df   = _query_df(bank_table)

  yellow = PatternFill(start_color="FFF59D", end_color="FFF59D", fill_type="solid")
  red    = PatternFill(start_color="FF8A80", end_color="FF8A80", fill_type="solid")

  def _apply_aging_report(ws, date_col_idx: int):
    today = date.today()
    for r in range(2, ws.max_row + 1):
      v = ws.cell(row=r, column=date_col_idx).value
      if not v:
        continue
      try:
        d0 = datetime.strptime(str(v)[:10], "%Y-%m-%d").date()
      except Exception:
        continue
      age = (today - d0).days
      fill = red if age >= 14 else (yellow if age >= 7 else None)
      if fill is None:
        continue
      for c in range(1, ws.max_column + 1):
        ws.cell(row=r, column=c).fill = fill

  with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
    portal_df.to_excel(writer, index=False, sheet_name=portal_sheet)
    bank_df.to_excel(writer, index=False, sheet_name=bank_sheet)

    if status == "unreconciled":
      wb = writer.book
      for sheet_name, df in [(portal_sheet, portal_df), (bank_sheet, bank_df)]:
        ws = wb[sheet_name]
        if df.empty:
          continue
        try:
          col_idx = list(df.columns).index(date_label) + 1
        except ValueError:
          continue
        _apply_aging_report(ws, col_idx)


# =============================================================================
# ✅ Revenue reconciliation: HNB IPG USD-USD (segment-based, date-lag matching)
#    FIX: do NOT sum different merchants together inside the same segment.
#         Matching is now done per (SEGMENT_ID + MERCHANT) chunk.
# =============================================================================

# Segment IDs found inside bank "Particulars" and the portal merchants that belong to each.
HNB_IPG_USD_SEGMENTS: Dict[str, Dict[str, object]] = {
  "13548914": {"segment": "WEBXPAY_CLOTHING", "merchants": ["Arienti Pvt Ltd"]},
  "13548911": {"segment": "WEBXPAY_EXPORTS", "merchants": ["PERSTAFF PRECISION TECHNOLOGIES (PRIVATE) LIMITED"]},
  "13548909": {"segment": "WEBXPAY_HOTEL", "merchants": ["WILD ADVENTURE VILLAS (PVT) LTD", "Tribe Yala (PVT) LTD"]},
  "13548908": {"segment": "WEBXPAY_TRAVEL", "merchants": ["Far Out (Private) Ltd", "Transco Travels Pvt Ltd"]},
}

HNB_IPG_USD_MERCHANT_TO_SEGID: Dict[str, str] = {}
for _sid, _info in HNB_IPG_USD_SEGMENTS.items():
  for _m in _info.get("merchants", []) or []:
    HNB_IPG_USD_MERCHANT_TO_SEGID[str(_m).strip().upper()] = _sid


def _pick_col(df: pd.DataFrame, candidates: List[str]) -> Optional[str]:
  """Pick a column from df that matches any candidate (case-insensitive, trimmed)."""
  cols = {str(c).strip().lower(): c for c in df.columns}
  for cand in candidates:
    key = str(cand).strip().lower()
    if key in cols:
      return cols[key]
  # fallback: substring contains
  for cand in candidates:
    key = str(cand).strip().lower()
    for k, orig in cols.items():
      if key in k:
        return orig
  return None


def _parse_mixed_dates(s: pd.Series) -> pd.Series:
  """
  ✅ FIX: correctly parse both:
    - ISO strings like 2025-12-02T03:05:23+0530  (must be dayfirst=False)
    - dd/mm/yyyy strings like 03/12/2025         (usually dayfirst=True)
  """
  if s is None or s.empty:
    return pd.to_datetime(s, errors="coerce")

  sample = None
  for v in s.tolist():
    if pd.notna(v) and str(v).strip():
      sample = str(v).strip()
      break

  if not sample:
    return pd.to_datetime(s, errors="coerce")

  is_iso = bool(re.match(r"^\d{4}[-/]\d{1,2}[-/]\d{1,2}", sample))
  return pd.to_datetime(s, errors="coerce", dayfirst=(False if is_iso else True))


def prep_portal_hnb_ipg_usd_revenue(df: pd.DataFrame, *, source_file: str = "") -> pd.DataFrame:
  """
  Portal side (IPG HNB USD-USD revenue):
    - Use Transaction Date, Merchant Registered Name
    - Revenue is computed using rates:
        MDR_AMOUNT  = Transaction Amount * MDR Rate / 100
        BANK_COST   = Transaction Amount * Cost Rate / 100
        REVENUE     = MDR_AMOUNT - BANK_COST
  """
  if df is None or df.empty:
    return pd.DataFrame(columns=[
      "PORTAL_DATE", "MERCHANT", "SEGMENT_ID", "SEGMENT", "REVENUE", "SOURCE_FILE"
    ])

  c_date = _pick_col(df, ["Transaction Date", "TransactionDate", "Txn Date", "Date"])
  c_merchant = _pick_col(df, ["Merchant Registered Name", "Merchant Name", "Merchant", "Registered Name"])

  c_amount = _pick_col(df, ["Transaction Amount", "Txn Amount", "TransactionAmount", "Amount", "AMOUNT"])
  c_mdr_rate = _pick_col(df, ["MDR Rate %", "MDR Rate", "MDR %", "MDR"])
  c_cost_rate = _pick_col(df, ["Cost Rate %", "Cost Rate", "Bank Cost Rate %", "Bank Cost Rate", "Cost %", "COST RATE"])

  out = pd.DataFrame({
    "PORTAL_DATE": _parse_mixed_dates(df[c_date]) if c_date else pd.NaT,
    "MERCHANT": df[c_merchant].astype(str).str.strip() if c_merchant else "",
    "TXN_AMOUNT": pd.to_numeric(df[c_amount], errors="coerce") if c_amount else np.nan,
    "MDR_RATE": pd.to_numeric(df[c_mdr_rate], errors="coerce") if c_mdr_rate else np.nan,
    "COST_RATE": pd.to_numeric(df[c_cost_rate], errors="coerce") if c_cost_rate else np.nan,
  })

  # Revenue = (Amount*MDR%/100) - (Amount*Cost%/100)
  amt = out["TXN_AMOUNT"].fillna(0)
  mdr = out["MDR_RATE"].fillna(0)
  cost = out["COST_RATE"].fillna(0)

  out["MDR_AMOUNT"] = amt * mdr / 100.0
  out["BANK_COST"] = amt * cost / 100.0
  out["REVENUE"] = out["MDR_AMOUNT"] - out["BANK_COST"]

  out["MERCHANT_NORM"] = out["MERCHANT"].astype(str).str.strip().str.upper()
  out["SEGMENT_ID"] = out["MERCHANT_NORM"].map(HNB_IPG_USD_MERCHANT_TO_SEGID).fillna("")
  out["SEGMENT"] = out["SEGMENT_ID"].map(lambda x: HNB_IPG_USD_SEGMENTS.get(x, {}).get("segment", "") if x else "")
  out["SOURCE_FILE"] = source_file

  out = out.dropna(subset=["PORTAL_DATE"])
  out = out[out["MERCHANT"].astype(str).str.len() > 0]

  return out[["PORTAL_DATE", "MERCHANT", "SEGMENT_ID", "SEGMENT", "REVENUE", "SOURCE_FILE"]]


def prep_bank_hnb_ipg_usd_revenue(df: pd.DataFrame, *, source_file: str = "") -> pd.DataFrame:
  """Bank side: Date, Particulars, Credit. Extract segment_id digits from Particulars."""
  if df is None or df.empty:
    return pd.DataFrame(columns=["BANK_DATE", "PARTICULARS", "SEGMENT_ID", "SEGMENT", "CREDIT", "SOURCE_FILE"])

  c_date = _pick_col(df, ["Date", "DATE", "Value Date", "Txn Date", "Transaction Date"])
  c_part = _pick_col(df, ["Particulars", "PARTICULARS", "Description", "Narration"])
  c_credit = _pick_col(df, ["Credit", "CREDIT", "Cr", "Amount", "Credit Amount"])

  out = pd.DataFrame({
    "BANK_DATE": _parse_mixed_dates(df[c_date]) if c_date else pd.NaT,
    "PARTICULARS": df[c_part].astype(str).str.strip() if c_part else "",
    "CREDIT": pd.to_numeric(df[c_credit], errors="coerce") if c_credit else np.nan,
  })

  out["SEGMENT_ID"] = out["PARTICULARS"].str.extract(r"(\d{8})", expand=False).fillna("")
  out["SEGMENT"] = out["SEGMENT_ID"].map(lambda x: HNB_IPG_USD_SEGMENTS.get(x, {}).get("segment", "") if x else "")
  out["SOURCE_FILE"] = source_file

  out = out.dropna(subset=["BANK_DATE"])
  out = out[out["CREDIT"].notna()]

  return out[["BANK_DATE", "PARTICULARS", "SEGMENT_ID", "SEGMENT", "CREDIT", "SOURCE_FILE"]]

def reconcile_hnb_ipg_usd_revenue(portal_df, bank_df, *, tol: float = 0.01):
  """
  Weekly merchants (BY NAME ONLY):
    - PERSTAFF: weekly_net = sum(week) - 2   (NO gross match, NO fallback)
    - TRANSCO : weekly_net = sum(week) - 2   (NO gross match, NO fallback)
    - FAR OUT : weekly_sum = sum(week)       (fallback allowed)

  ✅ IMPORTANT CHANGE:
     For these weekly merchants, DO NOT use bank date as an eligibility constraint.
     Bank may post week2 before week1. We match purely by value, and only use dates
     as a tie-breaker to choose the "most appropriate" bucket when multiple match.
  """
 

  p = portal_df.copy() if portal_df is not None else pd.DataFrame()
  b = bank_df.copy() if bank_df is not None else pd.DataFrame()

  if p.empty:
    p = pd.DataFrame(columns=["PORTAL_DATE", "MERCHANT", "SEGMENT_ID", "SEGMENT", "REVENUE"])
  if b.empty:
    b = pd.DataFrame(columns=["BANK_DATE", "PARTICULARS", "SEGMENT_ID", "SEGMENT", "CREDIT"])

  p["PORTAL_DATE"] = pd.to_datetime(p.get("PORTAL_DATE"), errors="coerce")
  b["BANK_DATE"]   = pd.to_datetime(b.get("BANK_DATE"), errors="coerce")
  p["REVENUE"]     = pd.to_numeric(p.get("REVENUE"), errors="coerce").fillna(0)
  b["CREDIT"]      = pd.to_numeric(b.get("CREDIT"), errors="coerce")

  # Keep bank rows exactly as-is (NO GROUPBY)
  b2 = b[
    (b["SEGMENT_ID"].astype(str).str.len() > 0) &
    (b["BANK_DATE"].notna()) &
    (b["CREDIT"].notna())
  ].copy()

  # preserve original appearance order for same-date lines
  b2["_row"] = np.arange(len(b2))
  b2 = b2.sort_values(["SEGMENT_ID", "BANK_DATE", "_row"], ascending=[True, True, True])

  # portal used flag
  p["_USED"] = False
  p["_pid"]  = np.arange(len(p))

  # normalize merchant for stable matching
  p["MERCHANT"] = p.get("MERCHANT", "").astype(str).str.strip()
  p["MERCHANT_NORM"] = p["MERCHANT"].astype(str).str.strip().str.upper()

  reconciled_rows = []
  unreconciled_bank_rows = []

  # -----------------------------
  # Weekly Fri->Thu helpers
  # -----------------------------
  def _week_start_friday(d: pd.Timestamp) -> pd.Timestamp:
    d = pd.Timestamp(d).normalize()
    wd = d.weekday()  # Mon=0..Sun=6
    if wd in (4, 5, 6):  # Fri/Sat/Sun -> back to Fri
      return d - pd.Timedelta(days=(wd - 4))
    return d - pd.Timedelta(days=(wd + 3))  # Mon..Thu -> previous Fri

  def _merchant_priority_list_for_segment(seg_id: str, pseg_df: pd.DataFrame) -> list[str]:
    seg_merchants = HNB_IPG_USD_SEGMENTS.get(seg_id, {}).get("merchants", []) or []
    seg_merchants_norm = [str(m).strip().upper() for m in seg_merchants if str(m).strip()]
    portal_merchants_norm = sorted(
      [m for m in pseg_df["MERCHANT_NORM"].dropna().unique().tolist() if str(m).strip()]
    )
    out, seen = [], set()
    for m in seg_merchants_norm + portal_merchants_norm:
      if m not in seen:
        out.append(m)
        seen.add(m)
    return out

  # -----------------------------
  # Weekly special merchants (BY NAME ONLY)
  # -----------------------------
  WEEKLY_SPECIALS = [
    ("PERSTAFF PRECISION TECHNOLOGIES (PRIVATE) LIMITED", 2.0),
    ("TRANSCO TRAVELS PVT LTD", 2.0),
    ("FAR OUT (PRIVATE) LTD", 0.0),
  ]

  weekly_rules = []
  for name, adj in WEEKLY_SPECIALS:
    norm = name.strip().upper()
    seg_id = HNB_IPG_USD_MERCHANT_TO_SEGID.get(norm, "")
    weekly_rules.append({"name": name, "norm": norm, "seg_id": str(seg_id), "adj": float(adj)})

  # Pre-build weekly tables per merchant
  weekly_data = {}
  for rule in weekly_rules:
    mnorm = rule["norm"]
    mdf = p[p["MERCHANT_NORM"] == mnorm][["_pid", "PORTAL_DATE", "REVENUE", "MERCHANT", "MERCHANT_NORM", "SEGMENT_ID"]].copy()
    mdf = mdf[mdf["PORTAL_DATE"].notna()].sort_values("PORTAL_DATE").reset_index(drop=True)
    if not mdf.empty:
      mdf["WEEK_START"] = mdf["PORTAL_DATE"].map(_week_start_friday)
      mdf["WEEK_END"] = mdf["WEEK_START"] + pd.Timedelta(days=6)  # label only
    weekly_data[mnorm] = mdf

  # Track used weeks per merchant (so same Fri->Thu bucket won't be reused)
  used_bucket_starts_by_merchant = {r["norm"]: set() for r in weekly_rules}

  # Segments that belong to "-2 weekly merchants" (PERSTAFF + TRANSCO) => NO fallback
  minus2_seg_ids = set(
    str(r["seg_id"]) for r in weekly_rules
    if r.get("seg_id") and float(r.get("adj") or 0) > 0
  )

  # -----------------------------
  # Process per segment (bank drives segmentation)
  # -----------------------------
  for seg in sorted(b2["SEGMENT_ID"].astype(str).unique().tolist()):
    bseg = b2[b2["SEGMENT_ID"].astype(str) == seg].reset_index(drop=True)

    # portal rows for this segment (normal flow uses segment mapping)
    pseg_all = p[p["SEGMENT_ID"].astype(str) == seg][["_pid", "PORTAL_DATE", "REVENUE", "MERCHANT", "MERCHANT_NORM"]].copy()
    pseg_all = pseg_all[pseg_all["PORTAL_DATE"].notna()].sort_values(["MERCHANT_NORM", "PORTAL_DATE"]).reset_index(drop=True)

    merchant_order = _merchant_priority_list_for_segment(seg, pseg_all)

    for _, brow in bseg.iterrows():
      bank_date   = brow["BANK_DATE"]
      bank_credit = float(brow["CREDIT"])
      seg_name    = brow.get("SEGMENT", "") or ""
      particulars = brow.get("PARTICULARS", "") or ""

      # ---------------------------------------------------------
      # 1) Try WEEKLY match first (only if this segment matches)
      #    ✅ date is NOT an eligibility constraint for weekly merchants
      #    ✅ date is used only as tie-break
      # ---------------------------------------------------------
      matched_special = None

      for rule in weekly_rules:
        if not rule["seg_id"] or str(seg) != str(rule["seg_id"]):
          continue

        mnorm = rule["norm"]
        adj = float(rule["adj"])
        mdf = weekly_data.get(mnorm, pd.DataFrame())
        if mdf is None or mdf.empty:
          continue

        # Only unused portal rows
        m_unused = mdf[mdf["_pid"].map(lambda pid: bool(p.loc[p["_pid"] == pid, "_USED"].iloc[0]) == False)].copy()
        if m_unused.empty:
          continue

        candidates = []
        for (wstart, wend), g in m_unused.groupby(["WEEK_START", "WEEK_END"], sort=False):
          if wstart in used_bucket_starts_by_merchant[mnorm]:
            continue

          gross = float(g["REVENUE"].sum())
          net = gross - adj

          # ✅ HARD RULE for "-2" merchants:
          # NEVER match if bank equals gross (without -2)
          if adj > 0 and abs(gross - bank_credit) <= tol:
            continue

          if abs(net - bank_credit) <= tol:
            last_portal_date = pd.to_datetime(g["PORTAL_DATE"].max(), errors="coerce")
            # tie-break score: closest portal bucket to bank date (if bank_date exists)
            if pd.notna(bank_date) and pd.notna(last_portal_date):
              tie = abs((pd.Timestamp(bank_date).normalize() - pd.Timestamp(last_portal_date).normalize()).days)
            else:
              tie = 10**9

            candidates.append((tie, pd.Timestamp(last_portal_date) if pd.notna(last_portal_date) else pd.Timestamp("1900-01-01"),
                               wstart, wend, gross, net, g))

        if candidates:
          # pick the "most appropriate":
          #  1) closest portal bucket to bank date (tie-break only)
          #  2) if tie, most recent portal date
          candidates.sort(key=lambda x: (x[0], -x[1].value), reverse=False)
          tie, lastp, wstart, wend, gross, net, g = candidates[0]

          matched_special = {
            "MNORM": mnorm,
            "MERCHANT": rule["name"],
            "MATCHED_PIDS": g["_pid"].tolist(),
            "ROWS": int(len(g)),
            "GROSS": float(gross),
            "NET": float(net),
            "ADJ": float(adj),
            "WEEK_START": wstart,
            "WEEK_END": wend,
            "FIRST_DATE": g["PORTAL_DATE"].min(),
            "LAST_DATE": g["PORTAL_DATE"].max(),
          }
          break  # stop after first matching weekly merchant for this segment

      if matched_special is not None:
        p.loc[p["_pid"].isin(matched_special["MATCHED_PIDS"]), "_USED"] = True
        used_bucket_starts_by_merchant[matched_special["MNORM"]].add(matched_special["WEEK_START"])

        reconciled_rows.append({
          "BANK_DATE": bank_date.date(),
          "SEGMENT_ID": seg,
          "SEGMENT": seg_name,
          "MERCHANT": matched_special["MERCHANT"],
          "BANK_CREDIT": bank_credit,
          "PORTAL_REVENUE_SUM": float(round(matched_special["NET"], 2)),
          "DIFFERENCE": float(round(matched_special["NET"] - bank_credit, 2)),
          "MATCHED_PORTAL_ROWS": matched_special["ROWS"],
          "PORTAL_FIRST_DATE": pd.to_datetime(matched_special["FIRST_DATE"]).date(),
          "PORTAL_LAST_DATE":  pd.to_datetime(matched_special["LAST_DATE"]).date(),
          "BANK_PARTICULARS": particulars,
          "STATUS": "RECONCILED",
          "PORTAL_GROSS_SUM": float(round(matched_special["GROSS"], 2)),
          "ADJUSTMENT_MINUS": float(round(matched_special["ADJ"], 2)),
          "WEEK_START": pd.Timestamp(matched_special["WEEK_START"]).date(),
          "WEEK_END": pd.Timestamp(matched_special["WEEK_END"]).date(),
        })
        continue

      # ---------------------------------------------------------
      # ✅ NO FALLBACK ONLY for PERSTAFF + TRANSCO segments
      # ---------------------------------------------------------
      if str(seg) in minus2_seg_ids:
        unreconciled_bank_rows.append({
          "BANK_DATE": bank_date.date(),
          "SEGMENT_ID": seg,
          "SEGMENT": seg_name,
          "MERCHANT": "",
          "BANK_CREDIT": bank_credit,
          "PORTAL_REVENUE_SUM": np.nan,
          "DIFFERENCE": np.nan,
          "MATCHED_PORTAL_ROWS": 0,
          "BANK_PARTICULARS": particulars,
          "STATUS": "UNRECONCILED",
        })
        continue

      # ---------------------------------------------------------
      # 2) NORMAL logic (unchanged) for this bank line
      # ---------------------------------------------------------
      best = None
      for mnorm in merchant_order:
        cand = pseg_all[pseg_all["MERCHANT_NORM"] == mnorm].copy()
        if cand.empty:
          continue

        cand = cand[cand["_pid"].map(lambda pid: bool(p.loc[p["_pid"] == pid, "_USED"].iloc[0]) == False)]
        cand = cand[cand["PORTAL_DATE"] < bank_date].sort_values("PORTAL_DATE").reset_index(drop=True)
        if cand.empty:
          continue

        s = 0.0
        l = 0
        found_idx = None

        for r in range(len(cand)):
          s += float(cand.loc[r, "REVENUE"])
          while (s - bank_credit) > tol and l <= r:
            s -= float(cand.loc[l, "REVENUE"])
            l += 1
          if abs(s - bank_credit) <= tol:
            found_idx = (l, r, float(s))
            break

        if found_idx is not None:
          l0, r0, sumv = found_idx
          matched = cand.loc[l0:r0].copy()
          matched_pids = matched["_pid"].tolist()

          best = {
            "MERCHANT_NORM": mnorm,
            "MERCHANT": matched["MERCHANT"].iloc[0] if "MERCHANT" in matched.columns else "",
            "MATCHED_PIDS": matched_pids,
            "SUM": sumv,
            "FIRST_DATE": matched["PORTAL_DATE"].iloc[0],
            "LAST_DATE": matched["PORTAL_DATE"].iloc[-1],
            "ROWS": int(len(matched_pids)),
          }
          break

      if best is not None:
        p.loc[p["_pid"].isin(best["MATCHED_PIDS"]), "_USED"] = True
        reconciled_rows.append({
          "BANK_DATE": bank_date.date(),
          "SEGMENT_ID": seg,
          "SEGMENT": seg_name,
          "MERCHANT": best["MERCHANT"],
          "BANK_CREDIT": bank_credit,
          "PORTAL_REVENUE_SUM": float(round(best["SUM"], 2)),
          "DIFFERENCE": float(round(best["SUM"] - bank_credit, 2)),
          "MATCHED_PORTAL_ROWS": best["ROWS"],
          "PORTAL_FIRST_DATE": best["FIRST_DATE"].date(),
          "PORTAL_LAST_DATE":  best["LAST_DATE"].date(),
          "BANK_PARTICULARS": particulars,
          "STATUS": "RECONCILED",
        })
      else:
        unreconciled_bank_rows.append({
          "BANK_DATE": bank_date.date(),
          "SEGMENT_ID": seg,
          "SEGMENT": seg_name,
          "MERCHANT": "",
          "BANK_CREDIT": bank_credit,
          "PORTAL_REVENUE_SUM": np.nan,
          "DIFFERENCE": np.nan,
          "MATCHED_PORTAL_ROWS": 0,
          "BANK_PARTICULARS": particulars,
          "STATUS": "UNRECONCILED",
        })

  reconciled_df = pd.DataFrame(reconciled_rows)
  unreconciled_bank_df = pd.DataFrame(unreconciled_bank_rows)
  unreconciled_portal_df = p[p["_USED"] == False].copy()

  return reconciled_df, unreconciled_bank_df, unreconciled_portal_df

# =============================================================================
# ✅ ADD: Suggestion helpers for HNB IPG USD-USD Revenue
#    - Weekly bucket suggestions (PERSTAFF/TRANSCO/FAR OUT)
#    - Row-level (single portal row) closest bank suggestion for any merchant
#    These DO NOT reconcile. They only annotate Unreconciled_Portal.
# =============================================================================

def _hnb__safe_float(v):
  try:
    if v is None or (isinstance(v, float) and pd.isna(v)):
      return None
    return float(v)
  except Exception:
    try:
      return float(pd.to_numeric(v, errors="coerce"))
    except Exception:
      return None

def _hnb__week_start_friday(d: pd.Timestamp) -> pd.Timestamp:
  d = pd.Timestamp(d).normalize()
  wd = d.weekday()  # Mon=0..Sun=6
  if wd in (4, 5, 6):  # Fri/Sat/Sun -> back to Fri
    return d - pd.Timedelta(days=(wd - 4))
  return d - pd.Timedelta(days=(wd + 3))  # Mon..Thu -> previous Fri

def _hnb__ensure_cols(df: pd.DataFrame, cols: list[str]) -> pd.DataFrame:
  for c in cols:
    if c not in df.columns:
      df[c] = ""
  return df

def add_weekly_possible_bank_matches_to_unreconciled_portal(
  unreconciled_portal_df: pd.DataFrame,
  unreconciled_bank_df: pd.DataFrame,
  *,
  tol: float = 0.01,
  max_abs_diff: float = 50.0,
) -> pd.DataFrame:
  """
  Weekly suggestions (BY NAME ONLY):
    - PERSTAFF: weekly_net = sum(Fri..Thu) - 2
    - TRANSCO : weekly_net = sum(Fri..Thu) - 2
    - FAR OUT : weekly_sum = sum(Fri..Thu)      (no -2)

  ✅ IMPORTANT:
    - NO reconciliation happens here.
    - DOES NOT depend on bank date ordering (bank week2 can appear before week1).
    - Only uses values + SEGMENT_ID, and adds suggestion columns.
    - Writes the suggestion onto *all portal rows* of that week bucket.

  ✅ NEW RULE:
    - Suggested bank posting date MUST be >= last portal transaction date in that bucket.

  It will NOT overwrite an existing weekly suggestion in the row.
  """

  up = unreconciled_portal_df.copy() if unreconciled_portal_df is not None else pd.DataFrame()
  ub = unreconciled_bank_df.copy() if unreconciled_bank_df is not None else pd.DataFrame()

  if up.empty or ub.empty:
    return up

  # ---- normalize portal ----
  up["PORTAL_DATE"] = pd.to_datetime(up.get("PORTAL_DATE"), errors="coerce")
  up["REVENUE"] = pd.to_numeric(up.get("REVENUE"), errors="coerce").fillna(0.0)
  up["MERCHANT"] = up.get("MERCHANT", "").astype(str).str.strip()
  up["MERCHANT_NORM"] = up["MERCHANT"].str.upper()
  up["SEGMENT_ID"] = up.get("SEGMENT_ID", "").astype(str)

  # ---- normalize bank ----
  ub["BANK_DATE"] = pd.to_datetime(ub.get("BANK_DATE"), errors="coerce")
  bank_amt_col = "BANK_CREDIT" if "BANK_CREDIT" in ub.columns else ("CREDIT" if "CREDIT" in ub.columns else "")
  if not bank_amt_col:
    return up
  ub["__BANK_AMT__"] = pd.to_numeric(ub[bank_amt_col], errors="coerce")
  if "BANK_PARTICULARS" in ub.columns:
    ub["__BANK_PART__"] = ub["BANK_PARTICULARS"].astype(str)
  else:
    ub["__BANK_PART__"] = ub.get("PARTICULARS", "").astype(str)

  ub["SEGMENT_ID"] = ub.get("SEGMENT_ID", "").astype(str)
  ub = ub[ub["__BANK_AMT__"].notna()].copy()
  if ub.empty:
    return up

  # ---- ensure suggestion cols ----
  up = _hnb__ensure_cols(up, [
    "SUGGESTION_TYPE",  # WEEKLY_BUCKET / ROW_LEVEL
    "WEEK_START", "WEEK_END",
    "WEEK_GROSS_SUM", "WEEK_ADJ", "WEEK_NET_SUM",
    "SUGGESTED_BANK_DATE", "SUGGESTED_BANK_CREDIT", "SUGGESTED_BANK_PARTICULARS",
    "SUGGESTED_DIFF_PORTAL_MINUS_BANK",
    
  ])

  # ---- weekly rules BY NAME ONLY ----
  weekly_rules = {
    "PERSTAFF PRECISION TECHNOLOGIES (PRIVATE) LIMITED": 2.0,
    "TRANSCO TRAVELS PVT LTD": 2.0,
    "FAR OUT (PRIVATE) LTD": 0.0,
  }
  weekly_norms = {k.upper(): float(v) for k, v in weekly_rules.items()}

  wdf = up[up["MERCHANT_NORM"].isin(weekly_norms.keys())].copy()
  wdf = wdf[wdf["PORTAL_DATE"].notna()].copy()
  if wdf.empty:
    return up

  wdf["__WEEK_START__"] = wdf["PORTAL_DATE"].map(_hnb__week_start_friday)
  wdf["__WEEK_END__"] = wdf["__WEEK_START__"] + pd.Timedelta(days=6)

  # bank candidates per segment
  bank_by_seg: dict[str, pd.DataFrame] = {}
  for seg, g in ub.groupby("SEGMENT_ID", sort=False):
    bank_by_seg[str(seg)] = g.reset_index(drop=True)

  # group into buckets: (SEGMENT_ID, MERCHANT_NORM, WEEK_START)
  for (seg, mnorm, ws), g in wdf.groupby(["SEGMENT_ID", "MERCHANT_NORM", "__WEEK_START__"], sort=False):
    seg = str(seg)
    if not seg:
      continue

    idxs = g.index.tolist()

    # do not overwrite if already has weekly suggestion
    already = up.loc[idxs, "SUGGESTION_TYPE"].astype(str).str.upper().eq("WEEKLY_BUCKET")
    if already.any():
      continue

    adj = float(weekly_norms.get(mnorm, 0.0))
    gross = float(g["REVENUE"].sum())
    net = gross - adj

    cands = bank_by_seg.get(seg)
    if cands is None or cands.empty:
      continue

    # ✅ NEW RULE: bank posting date must NOT be before last portal txn date in bucket
    last_portal_date = pd.to_datetime(g["PORTAL_DATE"].max(), errors="coerce")
    if pd.notna(last_portal_date):
      cands = cands[
        (cands["BANK_DATE"].notna()) &
        (pd.to_datetime(cands["BANK_DATE"], errors="coerce") >= pd.Timestamp(last_portal_date).normalize())
      ].copy()
    else:
      # if portal bucket date is invalid (shouldn't happen), don't suggest
      continue

    if cands.empty:
      continue

    # choose closest by value
    diffs = (cands["__BANK_AMT__"] - net).abs()
    best_pos = int(diffs.values.argmin())
    best = cands.iloc[best_pos]

    bank_amt = float(best["__BANK_AMT__"])
    diff_val = float(round(net - bank_amt + 1e-9, 2))
    if abs(diff_val) > max_abs_diff and abs(diff_val) > tol:
      continue

    # fill suggestion for all rows in bucket
    we = (pd.Timestamp(ws) + pd.Timedelta(days=6)).date()
    ws_date = pd.Timestamp(ws).date()

    note = f"Weekly Fri-Thu bucket for {mnorm} (gross={gross:.2f}, adj={adj:.2f}, net={net:.2f}). Closest bank in SEGMENT_ID={seg}. (Bank date >= last portal date enforced)"

    up.loc[idxs, "SUGGESTION_TYPE"] = "WEEKLY_BUCKET"
    up.loc[idxs, "WEEK_START"] = ws_date
    up.loc[idxs, "WEEK_END"] = we
    up.loc[idxs, "WEEK_GROSS_SUM"] = round(gross, 2)
    up.loc[idxs, "WEEK_ADJ"] = round(adj, 2)
    up.loc[idxs, "WEEK_NET_SUM"] = round(net, 2)

    up.loc[idxs, "SUGGESTED_BANK_DATE"] = best.get("BANK_DATE")
    up.loc[idxs, "SUGGESTED_BANK_CREDIT"] = round(bank_amt, 2)
    up.loc[idxs, "SUGGESTED_BANK_PARTICULARS"] = str(best.get("__BANK_PART__", "") or "")
    up.loc[idxs, "SUGGESTED_DIFF_PORTAL_MINUS_BANK"] = round(diff_val, 2)
   
  return up


def add_row_level_possible_bank_matches_to_unreconciled_portal(
  unreconciled_portal_df: pd.DataFrame,
  unreconciled_bank_df: pd.DataFrame,
  *,
  tol: float = 0.01,
  max_abs_diff: float = 50.0,
) -> pd.DataFrame:
  """
  Row-level suggestion for ANY merchant (including non-weekly):
    For each portal row, find the closest bank CREDIT within the same SEGMENT_ID.
  ✅ Does NOT reconcile, only annotates.
  ✅ Does NOT overwrite weekly suggestion rows (SUGGESTION_TYPE == WEEKLY_BUCKET).

  ✅ NEW RULE:
    - Suggested bank posting date MUST be >= that portal row's PORTAL_DATE.
  """

  up = unreconciled_portal_df.copy() if unreconciled_portal_df is not None else pd.DataFrame()
  ub = unreconciled_bank_df.copy() if unreconciled_bank_df is not None else pd.DataFrame()

  if up.empty or ub.empty:
    return up

  up["PORTAL_DATE"] = pd.to_datetime(up.get("PORTAL_DATE"), errors="coerce")
  up["REVENUE"] = pd.to_numeric(up.get("REVENUE"), errors="coerce").fillna(0.0)
  up["SEGMENT_ID"] = up.get("SEGMENT_ID", "").astype(str)

  bank_amt_col = "BANK_CREDIT" if "BANK_CREDIT" in ub.columns else ("CREDIT" if "CREDIT" in ub.columns else "")
  if not bank_amt_col:
    return up

  ub["__BANK_AMT__"] = pd.to_numeric(ub[bank_amt_col], errors="coerce")
  ub["BANK_DATE"] = pd.to_datetime(ub.get("BANK_DATE"), errors="coerce")
  if "BANK_PARTICULARS" in ub.columns:
    ub["__BANK_PART__"] = ub["BANK_PARTICULARS"].astype(str)
  else:
    ub["__BANK_PART__"] = ub.get("PARTICULARS", "").astype(str)
  ub["SEGMENT_ID"] = ub.get("SEGMENT_ID", "").astype(str)

  ub = ub[ub["__BANK_AMT__"].notna()].copy()
  if ub.empty:
    return up

  up = _hnb__ensure_cols(up, [
    "SUGGESTION_TYPE",
    "SUGGESTED_BANK_DATE", "SUGGESTED_BANK_CREDIT", "SUGGESTED_BANK_PARTICULARS",
    "SUGGESTED_DIFF_PORTAL_MINUS_BANK",
    
  ])

  # bank by segment for speed
  bank_by_seg: dict[str, pd.DataFrame] = {}
  for seg, g in ub.groupby("SEGMENT_ID", sort=False):
    bank_by_seg[str(seg)] = g.reset_index(drop=True)

  for idx, r in up.iterrows():
    # don't overwrite weekly bucket suggestions
    if str(r.get("SUGGESTION_TYPE", "")).strip().upper() == "WEEKLY_BUCKET":
      continue

    seg = str(r.get("SEGMENT_ID", "") or "")
    if not seg:
      continue

    pv = float(r.get("REVENUE", 0.0))
    pdate = pd.to_datetime(r.get("PORTAL_DATE"), errors="coerce")

    cands = bank_by_seg.get(seg)
    if cands is None or cands.empty:
      continue

    # ✅ NEW RULE: bank posting date must NOT be before this portal row date
    if pd.notna(pdate):
      cands2 = cands[
        (cands["BANK_DATE"].notna()) &
        (pd.to_datetime(cands["BANK_DATE"], errors="coerce") >= pd.Timestamp(pdate).normalize())
      ].copy()
      if cands2.empty:
        continue
      cands = cands2
    else:
      # if portal date missing, skip suggestion (safer)
      continue

    diffs = (cands["__BANK_AMT__"] - pv).abs()
    best_pos = int(diffs.values.argmin())
    best = cands.iloc[best_pos]

    bank_amt = float(best["__BANK_AMT__"])
    diff_val = float(round(pv - bank_amt + 1e-9, 2))

    if abs(diff_val) > max_abs_diff and abs(diff_val) > tol:
      continue

    up.at[idx, "SUGGESTION_TYPE"] = "ROW_LEVEL"
    up.at[idx, "SUGGESTED_BANK_DATE"] = best.get("BANK_DATE")
    up.at[idx, "SUGGESTED_BANK_CREDIT"] = round(bank_amt, 2)
    up.at[idx, "SUGGESTED_BANK_PARTICULARS"] = str(best.get("__BANK_PART__", "") or "")
    up.at[idx, "SUGGESTED_DIFF_PORTAL_MINUS_BANK"] = round(diff_val, 2)
  
  return up

def export_hnb_ipg_usd_revenue_report(
  reconciled_df,
  unreconciled_bank_df,
  unreconciled_portal_df,
  *,
  out_path: str,
):
 
  rec = reconciled_df if reconciled_df is not None else pd.DataFrame()
  ub = unreconciled_bank_df if unreconciled_bank_df is not None else pd.DataFrame()
  up = unreconciled_portal_df if unreconciled_portal_df is not None else pd.DataFrame()

  # ✅ ADD SUGGESTIONS (does not reconcile)
  if not up.empty and not ub.empty:
    up = add_weekly_possible_bank_matches_to_unreconciled_portal(
      up, ub, tol=0.01, max_abs_diff=50.0
    )
    up = add_row_level_possible_bank_matches_to_unreconciled_portal(
      up, ub, tol=0.01, max_abs_diff=50.0
    )

  def _sumcol(df, col):
    if df is None or df.empty or col not in df.columns:
      return 0.0
    return float(pd.to_numeric(df[col], errors="coerce").fillna(0).sum())

  summary = pd.DataFrame([{
    "RECONCILED_BANK_ROWS": len(rec),
    "UNRECONCILED_BANK_ROWS": len(ub),
    "UNRECONCILED_PORTAL_ROWS": len(up),
    "RECONCILED_BANK_TOTAL": _sumcol(rec, "BANK_CREDIT"),
    "UNRECONCILED_BANK_TOTAL": _sumcol(ub, "BANK_CREDIT"),
    "UNRECONCILED_PORTAL_TOTAL_REVENUE": _sumcol(up, "REVENUE"),
  }])

  with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
    summary.to_excel(writer, index=False, sheet_name="Summary")
    rec.to_excel(writer, index=False, sheet_name="Reconciled")
    ub.to_excel(writer, index=False, sheet_name="Unreconciled_Bank")
    up.to_excel(writer, index=False, sheet_name="Unreconciled_Portal")


# ============================================================
# ✅ SEYLAN JUSTPAY — REVENUE CALCULATION + DASHBOARD
# ============================================================
def prep_bank_seylan_justpay_commission_report(
  df: pd.DataFrame,
  *,
  source_file: str = ""
) -> pd.DataFrame:
  """
  JustPay commission report (Bank side)

  Required:
    - Gateway (must contain "JustPay" to keep row)
    - Transaction Date
    - Reference / Description (contains JustPay reference)
    - Transaction Amount
    - Bank Commission Amount (or commission value)
    - Merchant ID (optional; used to exclude 592877465181)
  """
  df = _drop_empty_rows(df.copy())

  # ✅ FILTER: keep ONLY JustPay rows using Gateway column
  gateway_col = _find_col_any(df, ["Gateway", "GATEWAY", "Payment Gateway", "PAYMENT GATEWAY"])
  if not gateway_col:
    raise ValueError(
      "JustPay commission report missing Gateway column (needed to filter JustPay rows). "
      f"Found columns: {list(df.columns)}"
    )

  df = df.loc[
    df[gateway_col].astype(str).str.contains(r"just\s*pay|justpay", case=False, na=False)
  ].copy()

  # ✅ EXCLUDE Merchant ID 592877465181 (robust column detection)
  mid_col = _find_col_any(df, ["Merchant ID", "MERCHANT ID", "MERCHANTID", "MerchantId", "MID", "MERCHANT_ID"])
  if mid_col:
    df = df.loc[df[mid_col].astype(str).str.strip() != "592877465181"].copy()

  c_date = _find_col_any(df, ["Transaction Date", "Txn Date", "Date", "TRANSACTION_DATE"])
  c_ref  = _find_col_any(df, ["Transaction Description", "Description", "Narration", "Reference"])
 # ✅ AMOUNT should be Discount Payment Amount (fallback to Transaction Payment Amount / Transaction Amount)
  c_amt = _find_col_any(df, [
    "Discount Payment Amount", "DISCOUNT PAYMENT AMOUNT", "Discounted Payment Amount",
    "Transaction Payment Amount", "Payment Amount", "Txn Payment Amount", "TRANSACTION_PAYMENT_AMOUNT",
    "Transaction Amount", "Amount", "AMOUNT"
  ])

  # ✅ COMMISSION should be Bank Commission Rate% (fallback to commission amount columns)
  c_comm = _find_col_any(df, [
    "Bank Commission Rate%", "Bank Commission Rate %", "Bank Commission Rate",
    "Bank Commission", "Commission Amount", "Commission", "Bank Commission Amount"
  ])

  if not c_date or not c_ref or not c_amt or not c_comm:
    raise ValueError(
      "JustPay commission report missing required columns. Need "
      "Transaction Date, Description, Transaction Amount, Bank Commission."
    )

  out = pd.DataFrame({
    "TXN_DATE": df[c_date].apply(_norm_date),
    "REF14": df[c_ref].apply(_norm_first14),
    "AMOUNT": df[c_amt].apply(_norm_amount),
    "COMMISSION": df[c_comm].apply(_norm_amount),

  })

  out = out.loc[
    out["TXN_DATE"].astype(str).str.strip().ne("") &
    out["REF14"].astype(str).str.strip().ne("") &
    out["AMOUNT"].notna() &
    out["COMMISSION"].notna()
  ].copy()

  out["match_key"] = out.apply(
    lambda r: f'{r["TXN_DATE"]}|{r["REF14"]}|{_amt_key(r["AMOUNT"])}',
    axis=1
  )

  out["SOURCE_FILE"] = source_file

  return out[[
    "match_key",
    "TXN_DATE",
    "REF14",
    "AMOUNT",
    "COMMISSION",
    "SOURCE_FILE",
  ]]


def calc_seylan_justpay_revenue_dashboard(
  unreconciled_portal_justpay_df: pd.DataFrame,
  commission_df: pd.DataFrame,
  *,
  tol: float = 2.0,
  comm_tol: float = 0.01,
) -> tuple[pd.DataFrame, float, dict]:

  info = {
    "excluded_by_unreconciled_gmv": 0,
    "included_commission_rows": 0,
  }

  # ---------------- helpers ----------------
  def _num(x):
    v = pd.to_numeric(x, errors="coerce")
    if pd.isna(v):
      return None
    return float(round(float(v) + 1e-9, 2))

  def _uor_full(x) -> str:
    s = "" if x is None else str(x)
    s = _canon(s)
    return s.strip()

  def _uor14(x) -> str:
    s = _uor_full(x)
    return s[:14] if s else ""

  # ---------------- build unreconciled GMV map ----------------
  # FULL_UOR -> [amounts]
  unreconciled_uor_to_amts: dict[str, list[float]] = {}
  # fallback REF14 -> [amounts]
  unreconciled_ref14_to_amts: dict[str, list[float]] = {}

  if unreconciled_portal_justpay_df is not None and not unreconciled_portal_justpay_df.empty:

    # if DB-shaped pool, do NOT run portal prep
    cols = set(map(str, unreconciled_portal_justpay_df.columns))
    looks_like_db_pool = (
      ("ref14" in cols or "REF14" in cols or "card_raw" in cols)
      and ("calc_amount_norm" in cols or "amount" in cols)
    )

    if looks_like_db_pool:
      p = unreconciled_portal_justpay_df.copy()
    else:
      try:
        p = prep_portal_seylan_justpay(unreconciled_portal_justpay_df)
      except Exception:
        p = unreconciled_portal_justpay_df.copy()

    # portal reference (FULL)
    ref_col = ""
    for cand in [
      "Unique Order Reference Number",
      "Unique Order Reference",
      "ref_raw", "REF_RAW",
      "Reference",
      "card_raw", "CARD_RAW",
      "ref14", "REF14",
    ]:
      if cand in p.columns:
        ref_col = cand
        break

    amt_col = ""
    for cand in [
      "calc_amount_norm",
      "CALC_PORTAL_AMOUNT",
      "PAYMENT_AMOUNT",
      "Transaction Payment Amount",
      "AMOUNT", "amount_norm",
      "Transaction Amount",
      "Amount",
      "amount",
    ]:
      if cand in p.columns:
        amt_col = cand
        break

    if ref_col and amt_col:
      tmp = p[[ref_col, amt_col]].copy()
      tmp["__UOR_FULL"] = tmp[ref_col].apply(_uor_full)
      tmp["__REF14"] = tmp[ref_col].apply(_uor14)
      tmp["__AMT"] = tmp[amt_col].apply(_num)

      tmp = tmp.loc[tmp["__AMT"].notna()].copy()

      for _, r in tmp.iterrows():
        amt = r["__AMT"]
        if amt is None:
          continue

        uor = r["__UOR_FULL"]
        if uor:
          unreconciled_uor_to_amts.setdefault(uor, []).append(float(amt))

        r14 = r["__REF14"]
        if r14:
          unreconciled_ref14_to_amts.setdefault(r14, []).append(float(amt))

  # ---------------- prep bank commission ----------------
  b = commission_df.copy() if commission_df is not None else pd.DataFrame()
  if b.empty:
    return pd.DataFrame(columns=["DATE", "REVENUE"]), 0.0, info

  need_cols = {"TXN_DATE", "REF14", "AMOUNT", "COMMISSION"}
  if not need_cols.issubset(b.columns):
    b = prep_bank_seylan_justpay_commission_report(b)

  if b.empty:
    return pd.DataFrame(columns=["DATE", "REVENUE"]), 0.0, info

  b = b.copy()

  # FULL reference from bank side (description / narration etc.)
  bank_ref_full_col = ""
  for cand in ["REFERENCE", "Reference", "DESCRIPTION", "Description", "NARRATION", "Narration"]:
    if cand in b.columns:
      bank_ref_full_col = cand
      break

  if bank_ref_full_col:
    b["UOR_FULL"] = b[bank_ref_full_col].apply(_uor_full)
  else:
    b["UOR_FULL"] = b["REF14"].apply(_uor_full)

  b["REF14"] = b["REF14"].apply(_uor14)
  b["AMOUNT"] = b["AMOUNT"].apply(_num)
  b["COMMISSION"] = b["COMMISSION"].apply(_num)

    # ---------------- exclusion logic (FIX: exclude by reference ONLY) ----------------
  # You said: if unreconciled portal GMV contains it AND commission report contains it,
  # then it MUST be ignored — regardless of amount.
  #
  # So we exclude purely by reference match:
  #   1) FULL UOR match if available
  #   2) REF14 fallback

  unreconciled_uor_set = set(unreconciled_uor_to_amts.keys())      # full references seen in portal pool
  unreconciled_ref14_set = set(unreconciled_ref14_to_amts.keys())  # 14-char fallback refs

  before = len(b)

  # normalize refs on bank side
  b["UOR_FULL"] = b["UOR_FULL"].apply(_uor_full)
  b["REF14"] = b["REF14"].apply(_uor14)

  _b_all_jp = b.copy()  # capture all rows (normalized) before exclusion

  # ✅ exclude if bank row reference exists in portal unreconciled pool
  b = b.loc[
    ~(
      (b["UOR_FULL"].astype(str).str.strip().ne("") & b["UOR_FULL"].isin(unreconciled_uor_set))
      | (b["REF14"].astype(str).str.strip().ne("") & b["REF14"].isin(unreconciled_ref14_set))
    )
  ].copy()

  info["excluded_by_unreconciled_gmv"] = int(before - len(b))

  # capture excluded rows for portal tracking
  _excl_jp = _b_all_jp.loc[_b_all_jp.index.difference(b.index)].copy()

  # ---------------- revenue ----------------
  b["REVENUE"] = (b["AMOUNT"] - b["COMMISSION"]).round(4)
  b = b.loc[b["REVENUE"].notna()].copy()

  b["TXN_DATE"] = pd.to_datetime(b["TXN_DATE"], errors="coerce").dt.date
  b = b.loc[b["TXN_DATE"].notna()].copy()

  if not _excl_jp.empty:
    _excl_jp["REVENUE"] = (_excl_jp["AMOUNT"] - _excl_jp["COMMISSION"]).round(4)
    _excl_jp["TXN_DATE"] = pd.to_datetime(_excl_jp["TXN_DATE"], errors="coerce").dt.date
    _excl_jp["match_key"] = _excl_jp["REF14"].astype(str)

  b["match_key"] = b["REF14"].astype(str)
  _jp_rcols = [c for c in ["TXN_DATE", "match_key", "REVENUE"] if c in b.columns]
  _jp_ecols = [c for c in ["TXN_DATE", "match_key", "REVENUE"] if c in _excl_jp.columns]
  info["matched_rows"] = b[_jp_rcols].copy() if not b.empty else pd.DataFrame(columns=["TXN_DATE", "match_key", "REVENUE"])
  info["excluded_rows"] = _excl_jp[_jp_ecols].copy() if not _excl_jp.empty else pd.DataFrame(columns=["TXN_DATE", "match_key", "REVENUE"])

  daily = (
    b.groupby("TXN_DATE", as_index=False)["REVENUE"]
     .sum()
     .rename(columns={"TXN_DATE": "DATE"})
  )

  daily["REVENUE"] = daily["REVENUE"].round(4)

  if daily.empty:
    return pd.DataFrame(columns=["DATE", "REVENUE"]), 0.0, info

  daily["DATE"] = pd.to_datetime(daily["DATE"]).dt.date
  idx = pd.date_range(start=daily["DATE"].min(), end=daily["DATE"].max(), freq="D").date

  daily = daily.set_index("DATE").reindex(idx)
  daily["REVENUE"] = daily["REVENUE"].ffill(limit=6).fillna(0.0).round(4)
  daily = daily.reset_index().rename(columns={"index": "DATE"})

  total = float(daily["REVENUE"].sum().round(4))
  info["included_commission_rows"] = int(len(b))

  return daily[["DATE", "REVENUE"]], total, info


def calc_seylan_justpay_revenue_dashboard_from_db(
  conn,
  *,
  user_id: int,
  commission_df: pd.DataFrame,
):
  import db

  pt = db.open_portal_table("ipg", "seylan_justpay")

  # ✅ FIX: build unreconciled pool from DB columns (raw_json is often blank)
  # In your GMV carry-forward, portal rows are stored as:
  #   card_raw = REF/UOR (you store REF14 here)
  #   amount   = calc_amount_norm used for matching
  unreconciled_df = conn.read_sql(
    f"""
    SELECT
      card_raw AS ref14,
      amount   AS calc_amount_norm
    FROM {pt}
    WHERE user_id=?
    """,
    params=(int(user_id),)
  )

  return calc_seylan_justpay_revenue_dashboard(
    unreconciled_df,
    commission_df,
  )
# ============================================================
# ✅HNB Custodial 
# ============================================================
def prep_bank_hnb_revenue_commission_report(
  df: pd.DataFrame,
  *,
  source_file: str = ""
) -> pd.DataFrame:
  """
  HNB Custodial Revenue — Commission Report Prep

  Required columns:
    - Gateway
    - Transaction Date
    - Merchant ID
    - Transaction Amount
    - MDR Rate
    - Cost Rate
    - Exchange Rate

  Filters (keep ONLY):
    NTB AMEX - MPGS (LKR)
    NTB AMEX TOKEN - MPGS (LKR)
    Nations Trust Bank - AMEX
    HNB - LKR
    HNB Cybersource (USD)

  Revenue per row:
    1. Discount Payment = Transaction Amount * MDR Rate / 100
    2. Bank Commission = Transaction Amount * Cost Rate / 100
    3. Revenue = (Discount Payment - Bank Commission) * Exchange Rate

  Note:
    - For *ignoring unreconciled rows*, we will use Transaction Amount match_key.
    - For *revenue*, we will calculate using the new formula.
  """
  df = _drop_empty_rows(df.copy())

  allowed_gateways = {
    "ntb amex - mpgs (lkr)",
    "ntb amex token - mpgs (lkr)",
    "nations trust bank - amex",
    "hnb - lkr",
    "hnb cybersource (usd)",
  }

  c_gateway = _find_col_any(df, ["Gateway", "GATEWAY", "Payment Gateway", "Gateway Name", "Channel"])
  c_date    = _find_col_any(df, ["Transaction Date", "Txn Date", "Date", "TRANSACTION_DATE"])
  c_mid     = _find_col_any(df, ["Merchant ID", "MerchantId", "MID", "MERCHANT_ID", "MERCHANT ID"])
  c_amt     = _find_col_any(df, ["Transaction Amount", "Transaction  Amount", "Amount", "AMOUNT"])

  # Revenue columns (required)
  c_mdr     = _find_col_any(df, ["MDR Rate", "MDR", "MDR %", "MDR Rate %", "Merchant Discount Rate"])
  c_cost    = _find_col_any(df, ["Cost Rate", "Cost", "Cost %", "Cost Rate %", "Bank Cost Rate"])
  c_fx      = _find_col_any(df, ["Exchange Rate", "ExchangeRate", "FX Rate", "Exchange", "FX"])

  if not c_gateway or not c_date or not c_mid or not c_amt:
    raise ValueError(
      "HNB Custodial commission report missing required columns. Need "
      "Gateway, Transaction Date, Merchant ID, Transaction Amount. "
      f"Found columns: {list(df.columns)}"
    )

  if not c_mdr or not c_cost or not c_fx:
    raise ValueError(
      "HNB Custodial commission report missing required revenue columns. Need "
      "MDR Rate, Cost Rate, Exchange Rate. "
      f"Found columns: {list(df.columns)}"
    )

  # ✅ gateway filter
  gw = df[c_gateway].astype(str).str.strip().str.lower()
  df = df.loc[gw.isin(allowed_gateways)].copy()

  if df.empty:
    return pd.DataFrame(columns=[
      "match_key", "TXN_DATE", "MID", "TXN_AMOUNT",
      "DISCOUNT_PAYMENT_AMOUNT", "BANK_COMMISSION_VALUE", "REVENUE",
      "GATEWAY", "SOURCE_FILE"
    ])

  # Build DataFrame using new revenue formula
  out = pd.DataFrame({
    "GATEWAY": df[c_gateway].astype(str).str.strip(),
    "txn_date_raw": df[c_date],
    "mid_raw": df[c_mid],
    "txn_amt_raw": df[c_amt],
    "mdr_raw": df[c_mdr],
    "cost_raw": df[c_cost],
    "fx_raw": df[c_fx],
  })

  out["TXN_DATE"] = out["txn_date_raw"].apply(_norm_date)
  out["MID"] = out["mid_raw"].apply(_norm_id)
  out["TXN_AMOUNT"] = out["txn_amt_raw"].apply(_norm_amount)

  out["MDR_RATE"] = pd.to_numeric(out["mdr_raw"], errors="coerce")
  out["COST_RATE"] = pd.to_numeric(out["cost_raw"], errors="coerce")
  out["EXCHANGE_RATE"] = pd.to_numeric(out["fx_raw"], errors="coerce")

  # drop unusable
  out = out.loc[out["TXN_DATE"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["MID"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["TXN_AMOUNT"].notna()].copy()
  out = out.loc[out["MDR_RATE"].notna()].copy()
  out = out.loc[out["COST_RATE"].notna()].copy()
  out = out.loc[out["EXCHANGE_RATE"].notna()].copy()

  # ✅ Revenue formula:
  # Discount Payment = Transaction Amount * MDR Rate / 100
  # Bank Commission = Transaction Amount * Cost Rate / 100
  # Revenue = (Discount Payment - Bank Commission) * Exchange Rate
  out["DISCOUNT_PAYMENT_AMOUNT"] = (out["TXN_AMOUNT"] * out["MDR_RATE"] / 100).round(4)
  out["BANK_COMMISSION_VALUE"] = (out["TXN_AMOUNT"] * out["COST_RATE"] / 100).round(4)
  out["REVENUE"] = ((out["DISCOUNT_PAYMENT_AMOUNT"] - out["BANK_COMMISSION_VALUE"]) * out["EXCHANGE_RATE"]).round(4)

  # ✅ match_key for exclusion (uses Transaction Amount)
  out["match_key"] = out.apply(
    lambda r: f'{r["TXN_DATE"]}|{r["MID"]}|{_amt_key(r["TXN_AMOUNT"])}',
    axis=1
  )

  out["SOURCE_FILE"] = source_file

  return out[[
    "match_key", "TXN_DATE", "MID", "TXN_AMOUNT",
    "DISCOUNT_PAYMENT_AMOUNT", "BANK_COMMISSION_VALUE", "REVENUE",
    "GATEWAY", "SOURCE_FILE"
  ]]


def calc_hnb_revenue_dashboard(
  unreconciled_portal_export_df: pd.DataFrame,
  commission_df: pd.DataFrame,
) -> tuple[pd.DataFrame, float]:
  """
  NON-DB version (same shape as your existing revenue dashboards)

  Exclusion:
    - Build keys from unreconciled portal rows using:
        Transaction Date, Merchant ID, Transaction in Processing Amount
    - Exclude commission rows where:
        TXN_DATE + MID + TXN_AMOUNT matches unreconciled key

  Revenue:
    - Use Discount Payment Amount - Bank Commission Rate % (direct subtraction)

  Returns:
    daily_df: DATE, REVENUE
    total: float
  """
  b = commission_df.copy() if commission_df is not None else pd.DataFrame()
  if b.empty:
    return pd.DataFrame(columns=["DATE", "REVENUE"]), 0.0

  # ensure prepared (build match_key + REVENUE)
  if "match_key" not in b.columns or "REVENUE" not in b.columns:
    b = prep_bank_hnb_revenue_commission_report(b, source_file="")

  # build unreconciled GMV keys from provided export df
  p = _drop_empty_rows((unreconciled_portal_export_df or pd.DataFrame()).copy())
  if p.empty:
    # no exclusions, just aggregate
    daily = (
      b.groupby("TXN_DATE", as_index=False)["REVENUE"]
       .sum()
       .rename(columns={"TXN_DATE": "DATE"})
    )
    daily["REVENUE"] = pd.to_numeric(daily["REVENUE"], errors="coerce").fillna(0.0).round(4)
    total = float(round(daily["REVENUE"].sum(), 4))
    return daily, total

  c_date = _find_col_any(p, ["Transaction Date", "Txn Date", "Date", "TRANSACTION_DATE"])
  c_mid  = _find_col_any(p, ["Merchant ID", "MerchantId", "MID", "MERCHANT_ID", "MERCHANT ID"])
  c_amt  = _find_col_any(p, ["Transaction in Processing Amount", "Processing Amount", "Transaction Amount", "Amount", "AMOUNT"])

  if not c_date or not c_mid or not c_amt:
    raise ValueError(
      "Unreconciled GMV portal export missing required columns for HNB revenue exclusion. Need "
      "Transaction Date, Merchant ID, Transaction in Processing Amount. "
      f"Found columns: {list(p.columns)}"
    )

  p2 = pd.DataFrame({
    "TXN_DATE": p[c_date].apply(_norm_date),
    "MID": p[c_mid].apply(_norm_id),
    "AMOUNT": p[c_amt].apply(_norm_amount),
  })

  p2 = p2.loc[p2["TXN_DATE"].astype(str).str.strip().ne("")].copy()
  p2 = p2.loc[p2["MID"].astype(str).str.strip().ne("")].copy()
  p2 = p2.loc[p2["AMOUNT"].notna()].copy()

  p2["match_key"] = p2.apply(
    lambda r: f'{r["TXN_DATE"]}|{r["MID"]}|{_amt_key(r["AMOUNT"])}',
    axis=1
  )

  blocked = set(p2["match_key"].astype(str).tolist())

  b2 = b.loc[~b["match_key"].astype(str).isin(blocked)].copy()

  if b2.empty:
    return pd.DataFrame(columns=["DATE", "REVENUE"]), 0.0

  daily = (
    b2.groupby("TXN_DATE", as_index=False)["REVENUE"]
      .sum()
      .rename(columns={"TXN_DATE": "DATE"})
  )
  daily["REVENUE"] = pd.to_numeric(daily["REVENUE"], errors="coerce").fillna(0.0).round(4)
  total = float(round(daily["REVENUE"].sum(), 4))
  return daily, total


def calc_hnb_revenue_dashboard_from_db(
  conn,
  *,
  user_id: int,
  commission_df: pd.DataFrame,
) -> tuple[pd.DataFrame, float, dict]:
  """
  DB-backed version (7-day carry-forward handled outside via db.revenue_daily + db.get_revenue_dashboard_7day)

  ✅ Exclusions from DB unreconciled GMV in THREE IPG modes:
    - ipg + hnb_cybersource_slt
    - ipg + hnb_cybersource_usd
    - ipg + ntb

  Exclusion key uses:
    TXN_DATE | MID | AMOUNT
  where AMOUNT comes from GMV portal unreconciled rows (stored as 'amount' in open_portal tables).

  Commission side key uses:
    TXN_DATE | MID | TXN_AMOUNT   (Transaction Amount)

  Revenue uses:
    DISCOUNT_PAYMENT_AMOUNT - BANK_COMMISSION_VALUE
  """
  import db

  info = {
    "gmv_unreconciled_keys": 0,
    "commission_rows_in": 0,
    "commission_rows_after_exclusion": 0,
  }

  b = commission_df.copy() if commission_df is not None else pd.DataFrame()
  if b.empty:
    return pd.DataFrame(columns=["DATE", "REVENUE"]), 0.0, {**info, "note": "commission_df empty"}

  # ensure prepared
  if "match_key" not in b.columns or "REVENUE" not in b.columns:
    b = prep_bank_hnb_revenue_commission_report(b, source_file="")

  info["commission_rows_in"] = int(len(b))
  if b.empty:
    return pd.DataFrame(columns=["DATE", "REVENUE"]), 0.0, {**info, "note": "no valid commission rows after prep"}

  # ---- build GMV unreconciled keys from DB open_portal tables (3 modes)
  gmv_keys = set()

  def _load_mode_keys(bank: str):
    pt = db.open_portal_table("ipg", bank)
    rows = conn.execute(
      f"SELECT raw_json, amount FROM {pt} WHERE user_id=?",
      (int(user_id),)
    ).fetchall()

    if not rows:
      return

    for r in rows:
      # raw_json is a json string of original uploaded row
      raw = {}
      try:
        raw = json.loads(r["raw_json"] or "{}")
      except Exception:
        raw = {}

      # try several likely headers (portal files vary)
      dt = raw.get("Transaction Date") or raw.get("Txn Date") or raw.get("Date") or raw.get("TRANSACTION_DATE") or ""
      mid = raw.get("Merchant ID") or raw.get("MerchantId") or raw.get("MID") or raw.get("MERCHANT_ID") or ""

      txn_date = _norm_date(dt)
      mid_n = _norm_id(mid)

      # ✅ GMV side uses processing amount; in DB we have normalized numeric in column `amount`
      amt = _norm_amount(r["amount"])

      if txn_date and mid_n and amt is not None:
        gmv_keys.add(f"{txn_date}|{mid_n}|{_amt_key(amt)}")

  for bank in ["hnb_cybersource_slt", "hnb_cybersource_usd", "ntb"]:
    try:
      _load_mode_keys(bank)
    except Exception:
      # if a mode table doesn't exist or schema differs, skip safely
      pass

  info["gmv_unreconciled_keys"] = int(len(gmv_keys))

  # ---- exclude commission rows that are still unreconciled in GMV
  b2 = b.copy()
  if gmv_keys:
    b2 = b2.loc[~b2["match_key"].astype(str).isin(gmv_keys)].copy()

  info["commission_rows_after_exclusion"] = int(len(b2))

  if b2.empty:
    return pd.DataFrame(columns=["DATE", "REVENUE"]), 0.0, {**info, "note": "all commission rows excluded due to GMV unreconciled"}

  daily = (
    b2.groupby("TXN_DATE", as_index=False)["REVENUE"]
      .sum()
      .rename(columns={"TXN_DATE": "DATE"})
  )
  daily["REVENUE"] = pd.to_numeric(daily["REVENUE"], errors="coerce").fillna(0.0).round(4)
  total = float(round(daily["REVENUE"].sum(), 4))

  info["revenue_formula"] = "REVENUE = Discount Payment Amount - Bank Commission Rate % (direct subtraction)"
  info["exclusion_rule"] = "Excluded if TXN_DATE|MID|TXN_AMOUNT exists in GMV unreconciled keys from (HNB CS SLT, HNB CS USD, NTB)"

  _excl_hnb = b.loc[~b.index.isin(b2.index)].copy() if not b.empty else pd.DataFrame(columns=["TXN_DATE", "match_key", "REVENUE"])
  info["matched_rows"] = b2[["TXN_DATE", "match_key", "REVENUE"]].copy() if (not b2.empty and "REVENUE" in b2.columns) else pd.DataFrame(columns=["TXN_DATE", "match_key", "REVENUE"])
  info["excluded_rows"] = _excl_hnb[["TXN_DATE", "match_key", "REVENUE"]].copy() if (not _excl_hnb.empty and all(c in _excl_hnb.columns for c in ["TXN_DATE", "match_key", "REVENUE"])) else pd.DataFrame(columns=["TXN_DATE", "match_key", "REVENUE"])

  return daily, total, info

# ============================================================
# ✅ SEYLAN (MPGS) — REVENUE DASHBOARD (NEW)
# - Filter commission report by allowed gateways
# - Ignore merchant id 592877465181
# - Exclude commission rows that match unreconciled GMV portal rows
#   from BOTH: ipg/seylan_ipg_lkr + ipg/seylan_usd_ipg
# - Match key:
#     TXN_DATE + MID + (PORTAL Processing Amount)  vs  TXN_DATE + MID + (Bank Payment Amount)
# - Revenue:
#     discount payment amount - COMMISSION_RATE   (DIRECT SUBTRACT, DO NOT MULTIPLY)
# - Carry-forward exactly like JustPay: ffill(limit=6)
# ============================================================

def prep_bank_seylan_revenue_commission_report(
  df: pd.DataFrame,
  *,
  source_file: str = ""
) -> pd.DataFrame:
  """
  Required columns (commission report):
    - Gateway
    - Transaction Date
    - Merchant ID
    - Transaction Amount
    - MDR Rate
    - Cost Rate
    - Exchange Rate

  Revenue calculation:
    1. Discount Payment = Transaction Amount * MDR Rate / 100
    2. Bank Commission = Transaction Amount * Cost Rate / 100
    3. Revenue = (Discount Payment - Bank Commission) * Exchange Rate

  Filters:
    - Keep ONLY gateways:
        Google Pay - USD (MPGS)
        Google Pay - LKR (MPGS)
        Seylan Bank - USD
        Seylan Bank - LKR
        Seylan Bank Token - LKR
        Seylan Bank Promotion - LKR
    - Ignore Merchant ID 592877465181
  """

  df = _drop_empty_rows(df.copy())

  allowed_gateways = {
    "google pay - usd (mpgs)",
    "google pay - lkr (mpgs)",
    "seylan bank - usd",
    "seylan bank - lkr",
    "seylan bank token - lkr",
    "seylan bank promotion - lkr",
  }

  c_gateway = _find_col_any(df, ["Gateway", "GATEWAY", "Payment Gateway", "PAYMENT GATEWAY"])
  if not c_gateway:
    raise ValueError(
      "Seylan Revenue commission report missing Gateway column. "
      f"Found columns: {list(df.columns)}"
    )

  # Filter allowed gateways
  gw = df[c_gateway].astype(str).str.strip().str.lower()
  df = df.loc[gw.isin(allowed_gateways)].copy()

  # Required columns
  c_date = _find_col_any(df, ["Transaction Date", "Txn Date", "Date", "TRANSACTION_DATE"])
  c_mid  = _find_col_any(df, ["Merchant ID", "MERCHANT ID", "MERCHANTID", "MerchantId", "MID", "MERCHANT_ID"])
  c_txn_amt = _find_col_any(df, ["Transaction Amount", "Txn Amount", "Amount", "TRANSACTION_AMOUNT"])
  c_mdr  = _find_col_any(df, ["MDR Rate", "MDR", "MDR %", "MDR Rate %", "Merchant Discount Rate"])
  c_cost = _find_col_any(df, ["Cost Rate", "Cost", "Cost %", "Cost Rate %", "Bank Cost Rate"])
  c_fx   = _find_col_any(df, ["Exchange Rate", "ExchangeRate", "FX Rate", "Exchange", "FX"])

  if not c_date or not c_mid or not c_txn_amt or not c_mdr or not c_cost or not c_fx:
    raise ValueError(
      "Seylan Revenue commission report missing required columns. Need: "
      "Gateway, Transaction Date, Merchant ID, Transaction Amount, MDR Rate, Cost Rate, Exchange Rate. "
      f"Found columns: {list(df.columns)}"
    )

  out = pd.DataFrame({
    "TXN_DATE": df[c_date].apply(_norm_date),
    "MID": df[c_mid].apply(_norm_id),
    "TXN_AMOUNT": df[c_txn_amt].apply(_norm_amount),
    "MDR_RATE": pd.to_numeric(df[c_mdr], errors="coerce"),
    "COST_RATE": pd.to_numeric(df[c_cost], errors="coerce"),
    "EXCHANGE_RATE": pd.to_numeric(df[c_fx], errors="coerce"),
    "GATEWAY": df[c_gateway].astype(str).str.strip(),
  })

  # Ignore merchant id
  out = out.loc[out["MID"].astype(str).str.strip() != "592877465181"].copy()

  # Calculate revenue components using new formula
  out["PAYMENT_AMOUNT"] = (out["TXN_AMOUNT"] * out["MDR_RATE"] / 100).round(4)
  out["COMMISSION"] = (out["TXN_AMOUNT"] * out["COST_RATE"] / 100).round(4)

  # keep only good rows
  out = out.loc[
    out["TXN_DATE"].astype(str).str.strip().ne("") &
    out["MID"].astype(str).str.strip().ne("") &
    out["TXN_AMOUNT"].notna() &
    out["PAYMENT_AMOUNT"].notna() &
    out["COMMISSION"].notna() &
    out["EXCHANGE_RATE"].notna()
  ].copy()

  # Match key: date + mid + transaction amount
  out["match_key"] = out.apply(
    lambda r: f'{r["TXN_DATE"]}|{r["MID"]}|{_amt_key(r["TXN_AMOUNT"])}',
    axis=1
  )

  out["SOURCE_FILE"] = source_file

  return out[[
    "match_key",
    "TXN_DATE",
    "MID",
    "PAYMENT_AMOUNT",
    "TXN_AMOUNT",
    "COMMISSION",
    "EXCHANGE_RATE",
    "GATEWAY",
    "SOURCE_FILE",
  ]]


def calc_seylan_revenue_dashboard(
  unreconciled_portal_df: pd.DataFrame,
  commission_df: pd.DataFrame,
) -> tuple[pd.DataFrame, float, dict]:

  info = {
    "excluded_by_unreconciled_gmv": 0,
    "included_commission_rows": 0,
  }

  # ---------------- prep commission ----------------
  b = commission_df.copy() if commission_df is not None else pd.DataFrame()
  if b.empty:
    return pd.DataFrame(columns=["DATE", "REVENUE"]), 0.0, info

  need_cols = {"TXN_DATE", "MID", "PAYMENT_AMOUNT", "COMMISSION"}
  if not need_cols.issubset(set(b.columns)):
    b = prep_bank_seylan_revenue_commission_report(b)

  if b.empty:
    return pd.DataFrame(columns=["DATE", "REVENUE"]), 0.0, info

  # ---------------- build exclusion set from unreconciled portal ----------------
  # portal match key uses Transaction Date + Merchant Id + Transaction in Processing Amount
  excl_keys: set[str] = set()

  p = unreconciled_portal_df.copy() if unreconciled_portal_df is not None else pd.DataFrame()
  if not p.empty:

    # If coming from DB, it might be raw_json only; handle both styles.
    cols = set(map(str, p.columns))

    # DB extraction style: already prepared columns
    if {"TXN_DATE", "MID", "PROC_AMOUNT"}.issubset(cols):
      tmp = p[["TXN_DATE", "MID", "PROC_AMOUNT"]].copy()
      tmp["TXN_DATE"] = tmp["TXN_DATE"].apply(_norm_date)
      tmp["MID"] = tmp["MID"].apply(_norm_id)
      tmp["PROC_AMOUNT"] = tmp["PROC_AMOUNT"].apply(_norm_amount)

      tmp = tmp.loc[
        tmp["TXN_DATE"].astype(str).str.strip().ne("") &
        tmp["MID"].astype(str).str.strip().ne("") &
        tmp["PROC_AMOUNT"].notna()
      ].copy()

      for _, r in tmp.iterrows():
        excl_keys.add(f'{r["TXN_DATE"]}|{r["MID"]}|{_amt_key(r["PROC_AMOUNT"])}')

    else:
      # raw_json style
      def _pick(d: dict, candidates: list[str]) -> str:
        if not isinstance(d, dict):
          return ""
        cmap = { _canon(k): k for k in d.keys() }
        for cand in candidates:
          kk = cmap.get(_canon(cand), "")
          if kk:
            return kk
        for cand in candidates:
          want = _canon(cand)
          if not want:
            continue
          for ck, origk in cmap.items():
            if want in ck or ck in want:
              return origk
        return ""

      for _, r in p.iterrows():
        d = {}
        try:
          d = json.loads(r.get("raw_json") or "{}") if isinstance(r.get("raw_json"), str) else {}
        except Exception:
          d = {}

        k_date = _pick(d, ["Transaction Date", "Txn Date", "Date", "TRANSACTION_DATE"])
        k_mid  = _pick(d, ["Merchant Id", "Merchant ID", "MERCHANTID", "MID", "MERCHANT_ID"])
        k_amt  = _pick(d, ["Transaction in Processing Amount", "Processing Amount", "TRANSACTION_IN_PROCESSING_AMOUNT"])

        if not k_date or not k_mid or not k_amt:
          continue

        txd = _norm_date(d.get(k_date))
        mid = _norm_id(d.get(k_mid))
        amt = _norm_amount(d.get(k_amt))

        if not txd or not mid or amt is None:
          continue

        excl_keys.add(f"{txd}|{mid}|{_amt_key(amt)}")

  # ---------------- exclude matched commission rows ----------------
  b = b.copy()
  b["TXN_DATE"] = b["TXN_DATE"].apply(_norm_date)
  b["MID"] = b["MID"].apply(_norm_id)
  b["PAYMENT_AMOUNT"] = b["PAYMENT_AMOUNT"].apply(_norm_amount)
  b["COMMISSION"] = b["COMMISSION"].apply(_norm_amount)

  b = b.loc[
    b["TXN_DATE"].astype(str).str.strip().ne("") &
    b["MID"].astype(str).str.strip().ne("") &
    b["PAYMENT_AMOUNT"].notna() &
    b["COMMISSION"].notna()
  ].copy()

  # ✅ For exclusion ONLY: use Transaction Amount (TXN_AMOUNT) to match portal PROC_AMOUNT
  b["match_key"] = b.apply(
    lambda r: (
      f'{r["TXN_DATE"]}|{r["MID"]}|{_amt_key(r["TXN_AMOUNT"])}'
      if ("TXN_AMOUNT" in b.columns and pd.notna(r.get("TXN_AMOUNT")))
      else f'{r["TXN_DATE"]}|{r["MID"]}|{_amt_key(r["PAYMENT_AMOUNT"])}'
    ),
    axis=1
  )


  before = len(b)
  _b_all_sr = b.copy()  # capture all rows before exclusion
  b = b.loc[~b["match_key"].isin(excl_keys)].copy()
  info["excluded_by_unreconciled_gmv"] = int(before - len(b))

  # capture excluded rows for portal tracking
  _excl_sr = _b_all_sr.loc[_b_all_sr.index.difference(b.index)].copy()

  # ---------------- revenue: (Discount Payment - Bank Commission) * Exchange Rate ----------------
  # Ensure EXCHANGE_RATE exists, default to 1.0 if missing
  if "EXCHANGE_RATE" not in b.columns or b["EXCHANGE_RATE"].isna().all():
    b["EXCHANGE_RATE"] = 1.0
  else:
    b["EXCHANGE_RATE"] = pd.to_numeric(b["EXCHANGE_RATE"], errors="coerce").fillna(1.0)

  b["REVENUE"] = ((b["PAYMENT_AMOUNT"] - b["COMMISSION"]) * b["EXCHANGE_RATE"]).round(4)
  b = b.loc[b["REVENUE"].notna()].copy()

  b["TXN_DATE"] = pd.to_datetime(b["TXN_DATE"], errors="coerce").dt.date
  b = b.loc[b["TXN_DATE"].notna()].copy()

  if not _excl_sr.empty:
    if "EXCHANGE_RATE" not in _excl_sr.columns or _excl_sr["EXCHANGE_RATE"].isna().all():
      _excl_sr["EXCHANGE_RATE"] = 1.0
    else:
      _excl_sr["EXCHANGE_RATE"] = pd.to_numeric(_excl_sr["EXCHANGE_RATE"], errors="coerce").fillna(1.0)
    _excl_sr["REVENUE"] = ((_excl_sr["PAYMENT_AMOUNT"] - _excl_sr["COMMISSION"]) * _excl_sr["EXCHANGE_RATE"]).round(4)
    _excl_sr["TXN_DATE"] = pd.to_datetime(_excl_sr["TXN_DATE"], errors="coerce").dt.date

  _sr_rcols = [c for c in ["TXN_DATE", "match_key", "REVENUE"] if c in b.columns]
  _sr_ecols = [c for c in ["TXN_DATE", "match_key", "REVENUE"] if c in _excl_sr.columns]
  info["matched_rows"] = b[_sr_rcols].copy() if not b.empty else pd.DataFrame(columns=["TXN_DATE", "match_key", "REVENUE"])
  info["excluded_rows"] = _excl_sr[_sr_ecols].copy() if not _excl_sr.empty else pd.DataFrame(columns=["TXN_DATE", "match_key", "REVENUE"])

  daily = (
    b.groupby("TXN_DATE", as_index=False)["REVENUE"]
     .sum()
     .rename(columns={"TXN_DATE": "DATE"})
  )

  daily["REVENUE"] = daily["REVENUE"].round(4)

  if daily.empty:
    return pd.DataFrame(columns=["DATE", "REVENUE"]), 0.0, info

  # ✅ Carry-forward exactly like JustPay (7 days -> limit 6)
  daily["DATE"] = pd.to_datetime(daily["DATE"]).dt.date
  idx = pd.date_range(start=daily["DATE"].min(), end=daily["DATE"].max(), freq="D").date

  daily = daily.set_index("DATE").reindex(idx)
  daily["REVENUE"] = daily["REVENUE"].ffill(limit=6).fillna(0.0).round(4)
  daily = daily.reset_index().rename(columns={"index": "DATE"})

  total = float(daily["REVENUE"].sum().round(4))
  info["included_commission_rows"] = int(len(b))

  return daily[["DATE", "REVENUE"]], total, info


def calc_seylan_revenue_dashboard_from_db(
  conn,
  *,
  user_id: int,
  commission_df: pd.DataFrame,
):
  """
  Builds unreconciled pool from DB open portal tables:
    - ipg / seylan_ipg_lkr
    - ipg / seylan_usd_ipg

  Exclusion matches:
    portal (Transaction Date + Merchant Id + Transaction in Processing Amount)
    against
    commission (Transaction Date + Merchant ID + Transaction Payment Amount)
  """

  import db

  pt_lkr = db.open_portal_table("ipg", "seylan_ipg_lkr")
  pt_usd = db.open_portal_table("ipg", "seylan_usd_ipg")

  unreconciled_portal = pd.concat([
    conn.read_sql(
      f"SELECT raw_json FROM {pt_lkr} WHERE user_id=?",
      params=(int(user_id),)
    ),
    conn.read_sql(
      f"SELECT raw_json FROM {pt_usd} WHERE user_id=?",
      params=(int(user_id),)
    ),
  ], ignore_index=True)

  return calc_seylan_revenue_dashboard(
    unreconciled_portal,
    commission_df,
  )

# ============================================================
# ✅ HNB CYBERSOURCE (LKR) — REVENUE DASHBOARD (LIKE CUSTODIAL)
# ============================================================

def prep_bank_hnb_cybersource_lkr_revenue_commission_report(
  df: pd.DataFrame,
  *,
  source_file: str = ""
) -> pd.DataFrame:
  """
  HNB Cybersource (LKR) Revenue — Commission Report Prep

  Required columns:
    - Gateway
    - Transaction Date
    - Merchant ID
    - Transaction Amount
    - MDR Rate
    - Cost Rate
    - Exchange Rate

  Filter (keep ONLY):
    HNB Cybersource (LKR)

  Revenue per row:
    1. Discount Payment = Transaction Amount * MDR Rate / 100
    2. Bank Commission = Transaction Amount * Cost Rate / 100
    3. Revenue = (Discount Payment - Bank Commission) * Exchange Rate

  Note:
    - For ignoring unreconciled rows, we use Transaction Amount match_key.
    - For revenue, we calculate using the new formula.
  """
  df = _drop_empty_rows(df.copy())

  allowed_gateways = {
    "hnb cybersource (lkr)",
  }

  c_gateway = _find_col_any(df, ["Gateway", "GATEWAY", "Payment Gateway", "Gateway Name", "Channel"])
  c_date    = _find_col_any(df, ["Transaction Date", "Txn Date", "Date", "TRANSACTION_DATE"])
  c_mid     = _find_col_any(df, ["Merchant ID", "MerchantId", "MID", "MERCHANT_ID", "MERCHANT ID"])
  c_amt     = _find_col_any(df, ["Transaction Amount", "Transaction  Amount", "Amount", "AMOUNT"])
  c_mdr     = _find_col_any(df, ["MDR Rate", "MDR", "MDR %", "MDR Rate %", "Merchant Discount Rate"])
  c_cost    = _find_col_any(df, ["Cost Rate", "Cost", "Cost %", "Cost Rate %", "Bank Cost Rate"])
  c_fx      = _find_col_any(df, ["Exchange Rate", "ExchangeRate", "FX Rate", "Exchange", "FX"])

  if not c_gateway or not c_date or not c_mid or not c_amt or not c_mdr or not c_cost or not c_fx:
    raise ValueError(
      "HNB Cybersource (LKR) commission report missing required columns. Need "
      "Gateway, Transaction Date, Merchant ID, Transaction Amount, MDR Rate, Cost Rate, Exchange Rate. "
      f"Found columns: {list(df.columns)}"
    )

  # ✅ gateway filter
  gw = df[c_gateway].astype(str).str.strip().str.lower()
  df = df.loc[gw.isin(allowed_gateways)].copy()

  if df.empty:
    return pd.DataFrame(columns=[
      "match_key", "TXN_DATE", "MID", "TXN_AMOUNT",
      "DISCOUNT_PAYMENT_AMOUNT", "BANK_COMMISSION_VALUE", "REVENUE",
      "GATEWAY", "SOURCE_FILE"
    ])

  # Build DataFrame using new revenue formula
  out = pd.DataFrame({
    "GATEWAY": df[c_gateway].astype(str).str.strip(),
    "txn_date_raw": df[c_date],
    "mid_raw": df[c_mid],
    "txn_amt_raw": df[c_amt],
    "mdr_raw": df[c_mdr],
    "cost_raw": df[c_cost],
    "fx_raw": df[c_fx],
  })

  out["TXN_DATE"] = out["txn_date_raw"].apply(_norm_date)
  out["MID"] = out["mid_raw"].apply(_norm_id)
  out["TXN_AMOUNT"] = out["txn_amt_raw"].apply(_norm_amount)

  out["MDR_RATE"] = pd.to_numeric(out["mdr_raw"], errors="coerce")
  out["COST_RATE"] = pd.to_numeric(out["cost_raw"], errors="coerce")
  out["EXCHANGE_RATE"] = pd.to_numeric(out["fx_raw"], errors="coerce")

  # drop unusable
  out = out.loc[out["TXN_DATE"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["MID"].astype(str).str.strip().ne("")].copy()
  out = out.loc[out["TXN_AMOUNT"].notna()].copy()
  out = out.loc[out["MDR_RATE"].notna()].copy()
  out = out.loc[out["COST_RATE"].notna()].copy()
  out = out.loc[out["EXCHANGE_RATE"].notna()].copy()

  # ✅ Revenue formula:
  # Discount Payment = Transaction Amount * MDR Rate / 100
  # Bank Commission = Transaction Amount * Cost Rate / 100
  # Revenue = (Discount Payment - Bank Commission) * Exchange Rate
  out["DISCOUNT_PAYMENT_AMOUNT"] = (out["TXN_AMOUNT"] * out["MDR_RATE"] / 100).round(4)
  out["BANK_COMMISSION_VALUE"] = (out["TXN_AMOUNT"] * out["COST_RATE"] / 100).round(4)
  out["REVENUE"] = ((out["DISCOUNT_PAYMENT_AMOUNT"] - out["BANK_COMMISSION_VALUE"]) * out["EXCHANGE_RATE"]).round(4)

  # ✅ match_key for exclusion (uses Transaction Amount)
  out["match_key"] = out.apply(
    lambda r: f'{r["TXN_DATE"]}|{r["MID"]}|{_amt_key(r["TXN_AMOUNT"])}',
    axis=1
  )

  out["SOURCE_FILE"] = source_file

  return out[[
    "match_key", "TXN_DATE", "MID", "TXN_AMOUNT",
    "DISCOUNT_PAYMENT_AMOUNT", "BANK_COMMISSION_VALUE", "REVENUE",
    "GATEWAY", "SOURCE_FILE"
  ]]


def calc_hnb_cybersource_lkr_revenue_dashboard_from_db(
  conn,
  *,
  user_id: int,
  commission_df: pd.DataFrame,
) -> tuple[pd.DataFrame, float, dict]:
  """
  DB-backed version (7-day carry-forward handled outside via db.revenue_daily + db.get_revenue_dashboard_7day)

  ✅ Exclusions ONLY from DB unreconciled GMV in:
    - ipg + hnb_cybersource_lkr

  Exclusion key uses:
    TXN_DATE | MID | AMOUNT
  where AMOUNT comes from GMV portal unreconciled rows (stored as 'amount' in open_portal tables).

  Commission side key uses:
    TXN_DATE | MID | TXN_AMOUNT   (Transaction Amount)

  Revenue uses:
    DISCOUNT_PAYMENT_AMOUNT - BANK_COMMISSION_VALUE
  """
  import db

  info = {
    "gmv_unreconciled_keys": 0,
    "commission_rows_in": 0,
    "commission_rows_after_exclusion": 0,
  }

  b = commission_df.copy() if commission_df is not None else pd.DataFrame()
  if b.empty:
    return pd.DataFrame(columns=["DATE", "REVENUE"]), 0.0, {**info, "note": "commission_df empty"}

  # ensure prepared
  if "match_key" not in b.columns or "REVENUE" not in b.columns:
    b = prep_bank_hnb_cybersource_lkr_revenue_commission_report(b, source_file="")

  info["commission_rows_in"] = int(len(b))
  if b.empty:
    return pd.DataFrame(columns=["DATE", "REVENUE"]), 0.0, {**info, "note": "no valid commission rows after prep"}

  # ---- build GMV unreconciled keys from DB open_portal table (ONLY hnb_cybersource_lkr)
  gmv_keys = set()

  def _load_lkr_keys():
    pt = db.open_portal_table("ipg", "hnb_cybersource_lkr")
    rows = conn.execute(
      f"SELECT raw_json, amount FROM {pt} WHERE user_id=?",
      (int(user_id),)
    ).fetchall()

    if not rows:
      return

    for r in rows:
      raw = {}
      try:
        raw = json.loads(r["raw_json"] or "{}")
      except Exception:
        raw = {}

      dt = raw.get("Transaction Date") or raw.get("Txn Date") or raw.get("Date") or raw.get("TRANSACTION_DATE") or ""
      mid = raw.get("Merchant ID") or raw.get("MerchantId") or raw.get("MID") or raw.get("MERCHANT_ID") or ""

      txn_date = _norm_date(dt)
      mid_n = _norm_id(mid)

      # ✅ GMV side uses processing amount; in DB we have normalized numeric in column `amount`
      amt = _norm_amount(r["amount"])

      if txn_date and mid_n and amt is not None:
        gmv_keys.add(f"{txn_date}|{mid_n}|{_amt_key(amt)}")

  try:
    _load_lkr_keys()
  except Exception:
    pass

  info["gmv_unreconciled_keys"] = int(len(gmv_keys))

  # ---- exclude commission rows that are still unreconciled in GMV
  b2 = b.copy()
  if gmv_keys:
    b2 = b2.loc[~b2["match_key"].astype(str).isin(gmv_keys)].copy()

  info["commission_rows_after_exclusion"] = int(len(b2))

  if b2.empty:
    return pd.DataFrame(columns=["DATE", "REVENUE"]), 0.0, {**info, "note": "all commission rows excluded due to GMV unreconciled"}

  daily = (
    b2.groupby("TXN_DATE", as_index=False)["REVENUE"]
      .sum()
      .rename(columns={"TXN_DATE": "DATE"})
  )
  daily["REVENUE"] = pd.to_numeric(daily["REVENUE"], errors="coerce").fillna(0.0).round(4)
  total = float(round(daily["REVENUE"].sum(), 4))

  info["revenue_formula"] = "REVENUE = Discount Payment Amount - Bank Commission Rate % (direct subtraction)"
  info["exclusion_rule"] = "Excluded if TXN_DATE|MID|TXN_AMOUNT exists in GMV unreconciled keys from (HNB CS LKR)"
  info["gateway_filter"] = "ONLY HNB Cybersource (LKR)"

  _excl_lkr = b.loc[~b.index.isin(b2.index)].copy() if not b.empty else pd.DataFrame(columns=["TXN_DATE", "match_key", "REVENUE"])
  info["matched_rows"] = b2[["TXN_DATE", "match_key", "REVENUE"]].copy() if (not b2.empty and "REVENUE" in b2.columns) else pd.DataFrame(columns=["TXN_DATE", "match_key", "REVENUE"])
  info["excluded_rows"] = _excl_lkr[["TXN_DATE", "match_key", "REVENUE"]].copy() if (not _excl_lkr.empty and all(c in _excl_lkr.columns for c in ["TXN_DATE", "match_key", "REVENUE"])) else pd.DataFrame(columns=["TXN_DATE", "match_key", "REVENUE"])

  return daily, total, info


# ============================================================
# ✅ HNB USD-USD — COMMISSION + BANK RECONCILIATION
# ============================================================

# Merchant Registered Name to PARTICULARS ID mapping
# ============================================================================
# HNB USD-USD RECONCILIATION CONFIGURATION
# ============================================================================
# Segment Classification:
#   13548914: WEBXPAY_CLOTHING → Arienti Pvt Ltd
#   13548911: WEBXPAY_EXPORTS → PERSTAFF
#   13548909: WEBXPAY_HOTEL → Wild Adventure, Tribe Yala
#   13548908: WEBXPAY_TRAVEL → Far Out, Transco Travels
#
# Reconciliation is STRICTLY per (SEGMENT_ID + MERCHANT) - never combined
# ============================================================================

HNB_USD_SEGMENT_INFO: dict[str, dict] = {
  "13548914": {"name": "WEBXPAY_CLOTHING", "merchants": ["arienti pvt ltd"]},
  "13548911": {"name": "WEBXPAY_EXPORTS", "merchants": ["perstaff precision technologies (private) limited"]},
  "13548909": {"name": "WEBXPAY_HOTEL", "merchants": ["wild adventure villas (pvt) ltd", "tribe yala (pvt) ltd"]},
  "13548908": {"name": "WEBXPAY_TRAVEL", "merchants": ["far out (private) ltd", "transco travels pvt ltd"]},
}

# Merchant name to SEGMENT_ID mapping (flexible matching)
HNB_USD_MERCHANT_TO_SEGMENT: dict[str, str] = {
  "arienti pvt ltd": "13548914",
  "arienti": "13548914",
  "wild adventure villas (pvt) ltd": "13548909",
  "wild adventure villas": "13548909",
  "wild adventure": "13548909",
  "tribe yala (pvt) ltd": "13548909",
  "tribe yala": "13548909",
  "transco travels pvt ltd": "13548908",
  "transco travels": "13548908",
  "transco": "13548908",
  "far out (private) ltd": "13548908",
  "far out": "13548908",
  "farout": "13548908",
  "perstaff precision technologies (private) limited": "13548911",
  "perstaff precision technologies": "13548911",
  "perstaff": "13548911",
}

# Keep old name for backwards compatibility
HNB_USD_MERCHANT_TO_PARTICULARS = HNB_USD_MERCHANT_TO_SEGMENT

# CATEGORY A: Weekly Summation Merchants (Friday→Thursday)
# These merchants use weekly aggregation with CEFT deduction rules
HNB_USD_WEEKLY_MERCHANTS: dict[str, dict] = {
  "perstaff precision technologies (private) limited": {"ceft": 2.0, "segment": "13548911"},
  "perstaff": {"ceft": 2.0, "segment": "13548911"},
  "transco travels pvt ltd": {"ceft": 2.0, "segment": "13548908"},
  "transco travels": {"ceft": 2.0, "segment": "13548908"},
  "transco": {"ceft": 2.0, "segment": "13548908"},
  "far out (private) ltd": {"ceft": 0.0, "segment": "13548908"},  # No CEFT deduction
  "far out": {"ceft": 0.0, "segment": "13548908"},
  "farout": {"ceft": 0.0, "segment": "13548908"},
}

# CATEGORY B: Normal (1-to-1) Merchants
# These merchants do NOT use weekly summation
HNB_USD_NORMAL_MERCHANTS: set = {
  "arienti pvt ltd", "arienti",
  "wild adventure villas (pvt) ltd", "wild adventure villas", "wild adventure",
  "tribe yala (pvt) ltd", "tribe yala",
}

# Difference threshold for reconciliation
HNB_USD_DIFF_THRESHOLD = 2.50  # USD


def prep_hnb_usd_usd_commission_report(
  df: pd.DataFrame,
  *,
  source_file: str = ""
) -> pd.DataFrame:
  """
  HNB USD-USD Commission Report Prep

  - Auto-detect header row (ignore rows before column headers)
  - Filter Gateway = 'HNB - USD' (case-insensitive)
  - Extract: Transaction Date, Merchant Registered Name, Transaction Amount, MDR Rate, Cost Rate
  - Calculate Revenue = (Transaction Amount * MDR Rate / 100) - (Transaction Amount * Cost Rate / 100)
  - Map merchant to PARTICULARS ID
  """
  df = df.copy()

  # Auto-detect header row
  df = _reset_header_from_df(df, [
    "Gateway", "Merchant Registered Name", "Transaction Date", "Transaction Amount", "MDR Rate", "Cost Rate"
  ])
  df = _drop_empty_rows(df)

  # Find columns
  c_gateway = _find_col_any(df, ["Gateway", "GATEWAY", "Payment Gateway"])
  c_merchant = _find_col_any(df, ["Merchant Registered Name", "Merchant Name", "Merchant", "MERCHANT"])
  c_date = _find_col_any(df, ["Transaction Date", "Txn Date", "Date", "TRANSACTION_DATE"])
  c_amt = _find_col_any(df, ["Transaction Amount", "Transaction  Amount", "Amount", "AMOUNT"])
  c_mdr = _find_col_any(df, ["MDR Rate", "MDR", "MDR %", "MDR Rate %", "Merchant Discount Rate"])
  c_cost = _find_col_any(df, ["Cost Rate", "Cost", "Cost %", "Cost Rate %", "Bank Cost Rate"])

  if not c_gateway:
    raise ValueError(
      "HNB USD-USD commission report missing 'Gateway' column. "
      f"Found columns: {list(df.columns)}"
    )

  if not c_merchant or not c_date or not c_amt:
    raise ValueError(
      "HNB USD-USD commission report missing required columns. Need "
      "Merchant Registered Name, Transaction Date, Transaction Amount. "
      f"Found columns: {list(df.columns)}"
    )

  if not c_mdr or not c_cost:
    raise ValueError(
      "HNB USD-USD commission report missing revenue columns. Need "
      "MDR Rate, Cost Rate. "
      f"Found columns: {list(df.columns)}"
    )

  # Filter Gateway = "HNB - USD" (case-insensitive, flexible matching)
  gw = df[c_gateway].astype(str).str.strip().str.lower()
  mask = (
    gw.str.contains(r"hnb.*usd|hnb\s*-\s*usd", case=False, na=False)
  )
  df = df.loc[mask].copy()

  if df.empty:
    return pd.DataFrame(columns=[
      "TXN_DATE", "MERCHANT", "MERCHANT_NORM", "PARTICULARS_ID", "AMOUNT", "REVENUE", "SOURCE_FILE"
    ])

  out = pd.DataFrame({
    "txn_date_raw": df[c_date],
    "merchant_raw": df[c_merchant],
    "amt_raw": df[c_amt],
    "mdr_raw": df[c_mdr],
    "cost_raw": df[c_cost],
  })

  out["TXN_DATE"] = out["txn_date_raw"].apply(_norm_date)
  out["MERCHANT"] = out["merchant_raw"].astype(str).str.strip()
  out["MERCHANT_NORM"] = out["MERCHANT"].str.lower().str.strip()
  out["AMOUNT"] = out["amt_raw"].apply(_norm_amount)
  out["MDR_RATE"] = out["mdr_raw"].apply(_norm_amount)
  out["COST_RATE"] = out["cost_raw"].apply(_norm_amount)

  # Calculate Revenue = (Transaction Amount * MDR Rate / 100) - (Transaction Amount * Cost Rate / 100)
  out["MDR_AMOUNT"] = (out["AMOUNT"] * out["MDR_RATE"] / 100).round(4)
  out["COST_AMOUNT"] = (out["AMOUNT"] * out["COST_RATE"] / 100).round(4)
  out["REVENUE"] = (out["MDR_AMOUNT"] - out["COST_AMOUNT"]).round(2)

  # Map merchant to PARTICULARS ID using flexible substring matching
  def _map_merchant_to_pid(merchant_norm: str) -> str:
    m = str(merchant_norm).lower().strip()
    # First try exact match
    if m in HNB_USD_MERCHANT_TO_PARTICULARS:
      return HNB_USD_MERCHANT_TO_PARTICULARS[m]
    # Then try substring matching - check if any known merchant is in the name
    for known_merchant, pid in HNB_USD_MERCHANT_TO_PARTICULARS.items():
      if known_merchant in m or m in known_merchant:
        return pid
    # Try keyword matching for common names
    if "perstaff" in m:
      return "13548911"
    if "transco" in m:
      return "13548908"
    if "far out" in m or "farout" in m:
      return "13548908"
    if "arienti" in m:
      return "13548914"
    # Wild Adventure and Tribe Yala - one-to-one matching
    if "wild adventure" in m or "wild" in m:
      return "13548909"
    if "tribe yala" in m or "tribe" in m:
      return "13548909"
    return ""

  out["PARTICULARS_ID"] = out["MERCHANT_NORM"].apply(_map_merchant_to_pid)

  # Filter to ONLY keep the 6 registered merchants (those with valid PARTICULARS_ID)
  # Merchants without a valid PARTICULARS_ID are not registered for HNB USD-USD
  out = out.loc[out["PARTICULARS_ID"].astype(str).str.strip().ne("")].copy()

  # Filter valid rows
  out = out.loc[
    out["TXN_DATE"].astype(str).str.strip().ne("") &
    out["AMOUNT"].notna()
  ].copy()

  out["SOURCE_FILE"] = source_file

  return out[[
    "TXN_DATE", "MERCHANT", "MERCHANT_NORM", "PARTICULARS_ID", "AMOUNT", "REVENUE", "SOURCE_FILE"
  ]]


def prep_hnb_usd_usd_bank_statement(
  df: pd.DataFrame,
  *,
  source_file: str = ""
) -> pd.DataFrame:
  """
  HNB USD-USD Bank Statement Prep

  - Auto-detect header row (ignore rows before column headers)
  - Extract: Date, PARTICULARS, CREDIT
  - PARTICULARS contains merchant IDs (13548914, 13548911, 13548909, 13548908)
  """
  df = df.copy()

  # Auto-detect header row
  df = _reset_header_from_df(df, ["Date", "PARTICULARS", "CREDIT"])
  df = _drop_empty_rows(df)

  # Find columns
  c_date = _find_col_any(df, ["Date", "Value Date", "Transaction Date", "Txn Date", "DATE"])
  c_particulars = _find_col_any(df, ["PARTICULARS", "Particulars", "Description", "DESCRIPTION", "Details"])
  c_credit = _find_col_any(df, ["CREDIT", "Credit", "Credit Amount", "Amount", "AMOUNT"])

  if not c_date or not c_particulars or not c_credit:
    raise ValueError(
      "HNB USD-USD bank statement missing required columns. Need "
      "Date, PARTICULARS, CREDIT. "
      f"Found columns: {list(df.columns)}"
    )

  out = pd.DataFrame({
    "date_raw": df[c_date],
    "particulars_raw": df[c_particulars],
    "credit_raw": df[c_credit],
  })

  # Bank dates are DD/MM/YYYY format (e.g., 01/12/2025 = December 1st)
  out["BANK_DATE"] = out["date_raw"].apply(lambda v: _norm_date(v, dayfirst=True))
  out["PARTICULARS_RAW"] = out["particulars_raw"].astype(str).str.strip()

  # Extract PARTICULARS ID from the particulars column
  # Can be numeric ID or merchant name that we map to an ID
  known_ids = {"13548914", "13548911", "13548909", "13548908"}

  def extract_particulars_id(p: str) -> str:
    p = str(p).strip()
    p_lower = p.lower()

    # First check for known numeric IDs
    for pid in known_ids:
      if pid in p:
        return pid

    # If the particulars itself is a number, use it
    if p.isdigit() and p in known_ids:
      return p

    # Try matching merchant keywords to determine ID
    if "perstaff" in p_lower:
      return "13548911"
    if "transco" in p_lower:
      return "13548908"
    if "far out" in p_lower or "farout" in p_lower:
      return "13548908"
    if "arienti" in p_lower:
      return "13548914"
    # Wild Adventure and Tribe Yala - one-to-one matching
    if "wild adventure" in p_lower or "wild" in p_lower:
      return "13548909"
    if "tribe yala" in p_lower or "tribe" in p_lower:
      return "13548909"

    # Return empty - this row won't be matched
    return ""

  out["PARTICULARS_ID"] = out["PARTICULARS_RAW"].apply(extract_particulars_id)
  out["CREDIT"] = out["credit_raw"].apply(_norm_amount).round(2)

  # Filter valid rows - MUST have valid PARTICULARS_ID (one of the 4 segment IDs)
  # Only keep bank rows that match our known segments
  out = out.loc[
    out["BANK_DATE"].astype(str).str.strip().ne("") &
    out["CREDIT"].notna() &
    (out["CREDIT"] > 0) &
    out["PARTICULARS_ID"].astype(str).str.strip().ne("")  # Must have valid segment ID
  ].copy()

  out["SOURCE_FILE"] = source_file

  return out[[
    "BANK_DATE", "PARTICULARS_RAW", "PARTICULARS_ID", "CREDIT", "SOURCE_FILE"
  ]]


def _get_week_key(date_str: str) -> str:
  """
  Get Friday-Thursday week key for a date.
  Week starts on Friday and ends on Thursday.
  Returns: "YYYY-WW" format based on the Friday start date.
  """
  try:
    dt = pd.to_datetime(date_str, errors="coerce")
    if pd.isna(dt):
      return ""
    # Find the Friday of this week (weekday: Mon=0, Tue=1, ..., Fri=4, Sat=5, Sun=6)
    # If today is Friday (4), use today
    # If today is Sat (5) or Sun (6), use previous Friday
    # If today is Mon-Thu (0-3), use previous Friday
    weekday = dt.weekday()
    if weekday < 4:  # Mon-Thu: go back to previous Friday
      days_back = weekday + 3
    elif weekday == 4:  # Friday: use this day
      days_back = 0
    else:  # Sat-Sun: go back to Friday
      days_back = weekday - 4
    friday = dt - timedelta(days=days_back)
    return friday.strftime("%Y-%m-%d")
  except Exception:
    return ""



def reconcile_hnb_usd_usd(
  commission_df: pd.DataFrame,
  bank_df: pd.DataFrame,
) -> dict:
  """
  HNB USD-USD Reconciliation Logic

  Updated to behave like the provided reconciliation workbook:

  1) Weekly merchants (PERSTAFF / TRANSCO / FAR OUT)
     - group portal revenue by Friday->Thursday week
     - use expected bank = weekly revenue minus CEFT (if applicable)
     - match to the FUTURE bank row in the same segment with the closest value
     - keep the match even when the difference is high, because the workbook
       still links those rows and shows the variance separately

  2) Normal merchants (ARIENTI / WILD ADVENTURE / TRIBE YALA)
     - process transactions in chronological order
     - build chronological prefix groups from the earliest unmatched portal row
     - match each group to the closest FUTURE bank row in the same segment
     - this allows same-day, multi-day, and weekend carry-forward grouping
       exactly like the example workbook
  """
  result = {
    "reconciled": [],
    "possible_matches": [],
    "unreconciled_commission": [],
    "unreconciled_bank": [],
    "stats": {}
  }

  # For normal merchants, accept workbook-style grouping differences up to this level.
  # This keeps Tribe Yala type matches (~1 USD variance) but avoids forcing clearly
  # wrong matches such as Wild Adventure 1.43 -> 3.56.
  NORMAL_RECONCILED_THRESHOLD = 1.25
  NORMAL_LOOKAHEAD_DAYS = 14
  NORMAL_MAX_GROUP_ROWS = 8

  if commission_df.empty and bank_df.empty:
    return result

  comm = commission_df.copy() if not commission_df.empty else pd.DataFrame()
  bank = bank_df.copy() if not bank_df.empty else pd.DataFrame()

  if not comm.empty and "REVENUE" in comm.columns:
    comm["REVENUE"] = pd.to_numeric(comm["REVENUE"], errors="coerce").round(4)
  if not bank.empty and "CREDIT" in bank.columns:
    bank["CREDIT"] = pd.to_numeric(bank["CREDIT"], errors="coerce").round(2)

  comm_matched = set()
  bank_matched = set()

  if not comm.empty:
    comm["_idx"] = range(len(comm))
    comm["TXN_DATE_DT"] = pd.to_datetime(comm["TXN_DATE"], errors="coerce")
  if not bank.empty:
    bank["_idx"] = range(len(bank))
    bank["BANK_DATE_DT"] = pd.to_datetime(bank["BANK_DATE"], errors="coerce")

  def is_weekly_merchant(merchant_norm: str) -> bool:
    m = str(merchant_norm).lower()
    return any(k in m for k in ["perstaff", "transco", "far out", "farout"])

  def get_ceft_charge(merchant_norm: str) -> float:
    m = str(merchant_norm).lower()
    if "perstaff" in m or "transco" in m:
      return 2.0
    return 0.0

  def _score_bank_candidate(expected_amount: float, txn_dt, bank_row):
    # Match purely by value difference - NO date ordering consideration
    # Bank settlement can come days/weeks before or after portal transaction
    b_amt = round(float(bank_row["CREDIT"]), 2)
    diff = abs(round(expected_amount, 2) - b_amt)
    return (round(diff, 4), int(bank_row["_idx"]))

  if not comm.empty:
    comm["_segment_merchant"] = comm["PARTICULARS_ID"].astype(str) + "|" + comm["MERCHANT_NORM"].astype(str)

    for seg_merch in comm["_segment_merchant"].unique():
      seg_comm = comm[comm["_segment_merchant"] == seg_merch].copy()
      if seg_comm.empty:
        continue

      seg_comm = seg_comm.sort_values(["TXN_DATE_DT", "_idx"]).reset_index(drop=True)
      segment_id = str(seg_comm["PARTICULARS_ID"].iloc[0])
      merchant_norm = str(seg_comm["MERCHANT_NORM"].iloc[0]).lower()

      seg_bank = bank[bank["PARTICULARS_ID"] == segment_id].copy() if not bank.empty else pd.DataFrame()
      seg_bank = seg_bank.sort_values(["BANK_DATE_DT", "_idx"]).reset_index(drop=True)

      if is_weekly_merchant(merchant_norm):
        ceft = get_ceft_charge(merchant_norm)

        seg_comm["WEEK_KEY"] = seg_comm["TXN_DATE"].apply(_get_week_key)

        weekly_groups = seg_comm.groupby("WEEK_KEY").agg({
          "REVENUE": "sum",
          "_idx": list,
          "TXN_DATE_DT": "min",
          "MERCHANT": "first",
          "PARTICULARS_ID": "first",
        }).reset_index()

        for _, week_row in weekly_groups.iterrows():
          week_key = week_row["WEEK_KEY"]
          if not week_key:
            continue

          weekly_gross = round(float(week_row["REVENUE"]), 4)
          weekly_net = round(weekly_gross - ceft, 4)
          comm_idxs = week_row["_idx"]

          best_bank = None
          best_score = None
          for _, b_row in seg_bank.iterrows():
            b_idx = b_row["_idx"]
            if b_idx in bank_matched:
              continue
            score = _score_bank_candidate(weekly_net, week_row["TXN_DATE_DT"], b_row)
            if best_score is None or score < best_score:
              best_score = score
              best_bank = b_row

          if best_bank is not None:
            b_idx = best_bank["_idx"]
            b_amt = round(float(best_bank["CREDIT"]), 2)
            diff = round(b_amt - round(weekly_net, 2), 2)

            result["reconciled"].append({
              "commission": {
                "WEEK_KEY": week_key,
                "MERCHANT": week_row["MERCHANT"],
                "SEGMENT_ID": segment_id,
                "PARTICULARS_ID": segment_id,
                "REVENUE_SUM": round(weekly_gross, 2),
                "WEEKLY_GROSS": round(weekly_gross, 2),
                "CEFT_CHARGE": ceft,
                "EXPECTED_BANK": round(weekly_net, 2),
                "WEEKLY_NET": round(weekly_net, 2),
                "_idxs": comm_idxs,
              },
              "bank": best_bank.to_dict(),
              "difference": diff,
              "match_type": "weekly_net" if ceft > 0 else "weekly_gross",
            })
            for idx in comm_idxs:
              comm_matched.add(idx)
            bank_matched.add(b_idx)

      else:
        while True:
          remaining = seg_comm[~seg_comm["_idx"].isin(comm_matched)].copy()
          if remaining.empty:
            break

          remaining = remaining.sort_values(["TXN_DATE_DT", "_idx"]).reset_index(drop=True)
          first_row = remaining.iloc[0]

          prefixes = []
          running_sum = 0.0
          idxs = []
          end_dt = first_row["TXN_DATE_DT"]

          for _, c_row in remaining.iterrows():
            if pd.notna(first_row["TXN_DATE_DT"]) and pd.notna(c_row["TXN_DATE_DT"]):
              if (c_row["TXN_DATE_DT"] - first_row["TXN_DATE_DT"]).days > NORMAL_LOOKAHEAD_DAYS:
                break

            running_sum += float(c_row.get("REVENUE", 0) or 0)
            idxs.append(c_row["_idx"])
            end_dt = c_row["TXN_DATE_DT"]

            prefixes.append({
              "idxs": list(idxs),
              "sum_revenue": round(running_sum, 4),
              "end_dt": end_dt,
              "merchant": c_row.get("MERCHANT", first_row.get("MERCHANT", "")),
            })

            if len(idxs) >= NORMAL_MAX_GROUP_ROWS:
              break

          best_match = None
          best_score = None

          for pref in prefixes:
            expected_amount = round(pref["sum_revenue"], 2)
            for _, b_row in seg_bank.iterrows():
              b_idx = b_row["_idx"]
              if b_idx in bank_matched:
                continue

              # NO date ordering check - match purely by value (least difference)
              # This allows matching even when bank settlement comes days/weeks after portal transaction

              diff = abs(expected_amount - round(float(b_row["CREDIT"]), 2))
              # Score prioritizes: 1) value difference, 2) fewer rows in group, 3) bank index
              score = (
                round(diff, 4),
                len(pref["idxs"]),
                int(b_idx),
              )

              if best_score is None or score < best_score:
                best_score = score
                best_match = (pref, b_row)

          if best_match is not None and best_score is not None and best_score[0] <= NORMAL_RECONCILED_THRESHOLD:
            pref, best_bank = best_match
            b_idx = best_bank["_idx"]
            expected_amount = round(pref["sum_revenue"], 2)
            b_amt = round(float(best_bank["CREDIT"]), 2)
            diff = round(b_amt - expected_amount, 2)

            result["reconciled"].append({
              "commission": {
                "TXN_DATE": str(first_row.get("TXN_DATE", "")),
                "MERCHANT": first_row.get("MERCHANT", ""),
                "SEGMENT_ID": segment_id,
                "PARTICULARS_ID": segment_id,
                "REVENUE_SUM": expected_amount,
                "REVENUE": expected_amount,
                "EXPECTED_BANK": expected_amount,
                "_idxs": pref["idxs"],
              },
              "bank": best_bank.to_dict(),
              "difference": diff,
              "match_type": "exact_1to1" if len(pref["idxs"]) == 1 else "exact_daily_sum",
            })

            for idx in pref["idxs"]:
              comm_matched.add(idx)
            bank_matched.add(b_idx)
          else:
            # No acceptable workbook-style grouping found for the earliest remaining row.
            # Leave it unreconciled and continue with the next row.
            comm_matched.add(first_row["_idx"])
            result["unreconciled_commission"].append(first_row.to_dict())

  # Collect unreconciled commission rows not already emitted above
  if not comm.empty:
    already_emitted = {r.get("_idx") for r in result["unreconciled_commission"] if isinstance(r, dict)}
    for _, row in comm.iterrows():
      if row["_idx"] in comm_matched:
        continue
      if row["_idx"] in already_emitted:
        continue
      result["unreconciled_commission"].append(row.to_dict())

  if not bank.empty:
    for _, row in bank.iterrows():
      if row["_idx"] not in bank_matched:
        result["unreconciled_bank"].append(row.to_dict())

  reconciled_count = len(result["reconciled"])
  reconciled_with_diff = sum(1 for r in result["reconciled"] if abs(r.get("difference", 0)) > 0.01)
  possible_matches_count = len(result["possible_matches"])

  result["stats"] = {
    "total_commission": len(comm) if not comm.empty else 0,
    "total_bank": len(bank) if not bank.empty else 0,
    "reconciled_count": reconciled_count,
    "reconciled_rows": reconciled_count,
    "reconciled_with_difference": reconciled_with_diff,
    "reconciled_exact": reconciled_count - reconciled_with_diff,
    "possible_matches_count": possible_matches_count,
    "unreconciled_commission_count": len(result["unreconciled_commission"]),
    "unreconciled_bank_count": len(result["unreconciled_bank"]),
  }

  return result


# Keep the old function name for backward compatibility
def prep_bank_hnb_usd_usd_commission_report(
  df: pd.DataFrame,
  *,
  source_file: str = ""
) -> pd.DataFrame:
  """
  DEPRECATED: Use prep_hnb_usd_usd_commission_report instead.
  This function is kept for backward compatibility.
  """
  return prep_hnb_usd_usd_commission_report(df, source_file=source_file)


def reconcile_hnb_usd_usd_transaction_level(
  commission_df: pd.DataFrame,
  bank_df: pd.DataFrame,
  tolerance: float = 50.0,
) -> pd.DataFrame:
  """
  Simple transaction-level matching for HNB USD-USD.
  For each portal row:
  1. Find best matching bank row by SEGMENT_ID and value (Revenue ≈ CREDIT)
  2. Add "Reconciliation with Bank Statement" column (matched bank CREDIT)

  IMPORTANT: Does NOT consider date ordering - matches purely by SEGMENT_ID and value.
  This allows matching even when bank settlement comes days/weeks after the portal transaction.
  Works for both normal merchants (Arienti, Tribe Yala, etc.) and weekly merchants (Perstaff, Transco, Far Out).
  """
  if commission_df is None or commission_df.empty:
    return pd.DataFrame()

  result = commission_df.copy()
  result["Reconciliation with Bank Statement"] = None

  if bank_df is None or bank_df.empty:
    return result

  bank = bank_df.copy()
  bank_used = set()

  # Ensure numeric types
  if "REVENUE" in result.columns:
    result["REVENUE"] = pd.to_numeric(result["REVENUE"], errors="coerce").fillna(0).round(4)
  if "CREDIT" in bank.columns:
    bank["CREDIT"] = pd.to_numeric(bank["CREDIT"], errors="coerce").fillna(0).round(2)

  # Add index column to bank for tracking
  bank["_bank_idx"] = range(len(bank))

  # For each portal row, find best matching bank row by SEGMENT_ID and value (no date consideration)
  for idx in result.index:
    portal_row = result.loc[idx]
    portal_segment = str(portal_row.get("PARTICULARS_ID", "")).strip()
    portal_revenue = float(portal_row.get("REVENUE", 0) or 0)

    if not portal_segment or portal_revenue == 0:
      continue

    # Find bank rows with matching SEGMENT_ID that haven't been used
    matching_bank = bank[
      (bank["PARTICULARS_ID"].astype(str).str.strip() == portal_segment) &
      (~bank["_bank_idx"].isin(bank_used))
    ].copy()

    if matching_bank.empty:
      continue

    # Find the best match by value only (closest to portal revenue) - NO date ordering
    matching_bank["_value_diff"] = abs(matching_bank["CREDIT"] - portal_revenue)
    matching_bank = matching_bank.sort_values("_value_diff")

    best_match = matching_bank.iloc[0]
    value_diff = best_match["_value_diff"]

    # Match if within tolerance (higher tolerance for weekly merchants with CEFT charges)
    if value_diff <= tolerance:
      bank_credit = float(best_match["CREDIT"])
      bank_idx = best_match["_bank_idx"]

      result.at[idx, "Reconciliation with Bank Statement"] = bank_credit
      bank_used.add(bank_idx)

  return result


def calc_hnb_usd_usd_reconciliation(
  commission_df: pd.DataFrame,
  bank_df: pd.DataFrame,
  *,
  source_file_comm: str = "",
  source_file_bank: str = "",
) -> dict:
  """
  HNB USD-USD Full Reconciliation with Bank Statement.

  1. Prep commission report (filter Gateway = HNB - USD)
  2. Prep bank statement (extract PARTICULARS ID and CREDIT)
  3. Reconcile based on merchant-to-PARTICULARS mapping and rules
  4. Return reconciled, unreconciled, and possible matches

  Returns dict with:
  - reconciled: list of matched pairs with differences
  - unreconciled_commission: list of unmatched commission rows
  - unreconciled_bank: list of unmatched bank rows
  - possible_matches: list of potential matches with differences
  - stats: summary statistics
  - prepped_commission: DataFrame of prepped commission data
  - prepped_bank: DataFrame of prepped bank data
  """
  # Prep commission report
  comm = pd.DataFrame()
  if commission_df is not None and not commission_df.empty:
    comm = prep_hnb_usd_usd_commission_report(commission_df, source_file=source_file_comm)

  # Prep bank statement
  bank = pd.DataFrame()
  if bank_df is not None and not bank_df.empty:
    bank = prep_hnb_usd_usd_bank_statement(bank_df, source_file=source_file_bank)

  # Reconcile
  result = reconcile_hnb_usd_usd(comm, bank)

  # Add prepped data to result
  result["prepped_commission"] = comm
  result["prepped_bank"] = bank

  # Add transaction-level matching with reconciliation columns
  enhanced_portal = reconcile_hnb_usd_usd_transaction_level(comm, bank)
  result["enhanced_portal"] = enhanced_portal

  return result


def calc_hnb_usd_usd_revenue_dashboard_from_db(
  conn,
  *,
  user_id: int,
  commission_df: pd.DataFrame,
) -> tuple[pd.DataFrame, float, dict]:
  """
  HNB USD-USD Revenue Dashboard (commission-only, no GMV exclusion).
  DEPRECATED: Use calc_hnb_usd_usd_reconciliation for full reconciliation.

  1. Take commission report filtered to HNB-USD gateway
  2. Aggregate by AMOUNT
  3. Aggregate daily by TXN_DATE

  Returns:
    daily_df: [DATE, REVENUE]
    total_rev: float
    info: dict
  """
  info: dict = {
    "commission_rows_in": 0,
    "commission_rows_after_exclusion": 0,
  }

  b = commission_df.copy() if commission_df is not None else pd.DataFrame()
  if b.empty:
    info["note"] = "commission_df empty"
    return pd.DataFrame(columns=["DATE", "REVENUE"]), 0.0, info

  # Use new prep function
  if "AMOUNT" not in b.columns:
    b = prep_hnb_usd_usd_commission_report(b, source_file="")

  info["commission_rows_in"] = int(len(b))

  if b.empty:
    info["note"] = "no valid commission rows after prep (gateway filter may have excluded all)"
    return pd.DataFrame(columns=["DATE", "REVENUE"]), 0.0, info

  info["commission_rows_after_exclusion"] = int(len(b))

  # Use AMOUNT as revenue for this simple dashboard
  if "AMOUNT" in b.columns:
    b["REVENUE"] = b["AMOUNT"]
  else:
    b["REVENUE"] = 0

  daily = (
    b.groupby("TXN_DATE", as_index=False)["REVENUE"]
      .sum()
      .rename(columns={"TXN_DATE": "DATE"})
  )
  daily["REVENUE"] = pd.to_numeric(daily["REVENUE"], errors="coerce").fillna(0.0).round(4)
  total = float(round(daily["REVENUE"].sum(), 4))

  info["gateway_filter"] = "HNB - USD"
  info["matched_rows"] = b.copy() if not b.empty else pd.DataFrame()
  info["excluded_rows"] = pd.DataFrame()

  return daily, total, info


# ============================================================
# ✅ SEYLAN JUSTPAY — REVENUE EXPORT (SAME STYLE AS COMMERCIAL)
#   - 1 Excel file
#   - Sheet: Summary
#   - Sheet: Daily_Revenue
#   - (NO extra “included/excluded rows” sheets)
# ============================================================

def export_seylan_justpay_revenue_report(
  daily_df: pd.DataFrame,
  total_revenue: float,
  info: Optional[dict] = None,
  *,
  out_path: str,
):
  """
  Mirrors the Commercial Revenue export style:
    - Summary sheet (single row)
    - Daily_Revenue sheet (DATE, REVENUE)

  Parameters:
    daily_df: DataFrame with columns ["DATE", "REVENUE"]
    total_revenue: float
    info: optional dict with stats (ex: excluded rows count, etc.)
  """

  daily = daily_df.copy() if daily_df is not None else pd.DataFrame(columns=["DATE", "REVENUE"])
  if not daily.empty:
    # Normalize
    if "DATE" in daily.columns:
      daily["DATE"] = pd.to_datetime(daily["DATE"], errors="coerce").dt.date
    if "REVENUE" in daily.columns:
      daily["REVENUE"] = pd.to_numeric(daily["REVENUE"], errors="coerce").fillna(0.0).round(4)

    daily = daily[["DATE", "REVENUE"]].copy()

  info = info or {}

  summary_row = {
    "TOTAL_REVENUE": float(round(float(total_revenue or 0.0) + 1e-9, 2)),
  }

  # If you pass info from your calc fn, we keep it (like commercial: a compact summary row)
  # These keys are optional and won't break anything if not provided.
  for k in [
    "gmv_unreconciled_keys",
    "commission_rows_in",
    "commission_rows_after_exclusion",
    "revenue_formula",
    "exclusion_rule",
    "note",
  ]:
    if k in info:
      summary_row[k.upper()] = info[k]

  summary = pd.DataFrame([summary_row])

  with pd.ExcelWriter(out_path, engine="openpyxl") as w:
    summary.to_excel(w, index=False, sheet_name="Summary")
    daily.to_excel(w, index=False, sheet_name="Daily_Revenue")

# =============================================================================
# ✅ HNB IPG (Revenue) 
# =============================================================================
def prep_bank_hnb_ipg_commission_report(df: pd.DataFrame, *, source_file: str = "") -> pd.DataFrame:
  """
  HNB IPG Revenue dashboard (commission report only):
    - Filter GATEWAY to FriMi + Lanka QR
    - Revenue = DISCOUNT_PAYMENT_AMOUNT - BANK_COMMISSION_RATE_PCT  (NO MULTIPLY)
  Returns normalized rows:
    TXN_DATE, DISCOUNT_PAYMENT_AMOUNT, BANK_COMMISSION_RATE_PCT, GATEWAY, REVENUE, SOURCE_FILE
  """
  if df is None or df.empty:
    return pd.DataFrame(columns=[
      "TXN_DATE","DISCOUNT_PAYMENT_AMOUNT","BANK_COMMISSION_RATE_PCT","GATEWAY","REVENUE","SOURCE_FILE"
    ])

  out = df.copy()

  # Normalize column keys
  colmap = {str(c).strip().upper(): c for c in out.columns}

  def _pick(*names):
    for n in names:
      if n in colmap:
        return colmap[n]
    return None

  c_date = _pick("TXN_DATE", "DATE", "TRANSACTION_DATE", "TRANSACTION DATE")
  c_gateway = _pick("GATEWAY", "PAYMENT_GATEWAY", "PAYMENT GATEWAY")
  c_disc = _pick("DISCOUNT_PAYMENT_AMOUNT", "DISCOUNT PAYMENT AMOUNT", "DISCOUNT_PAYMENT", "DISCOUNT PAYMENT")
  c_rate = _pick("BANK_COMMISSION_RATE_PCT", "BANK COMMISSION RATE %", "BANK COMMISSION RATE PCT", "BANK COMMISSION RATE%")

  # Build required cols even if missing
  if c_date is None: out["TXN_DATE"] = pd.NaT
  else: out["TXN_DATE"] = pd.to_datetime(out[c_date], errors="coerce")

  if c_gateway is None: out["GATEWAY"] = ""
  else: out["GATEWAY"] = out[c_gateway].astype(str)

  if c_disc is None: out["DISCOUNT_PAYMENT_AMOUNT"] = pd.NA
  else: out["DISCOUNT_PAYMENT_AMOUNT"] = pd.to_numeric(out[c_disc], errors="coerce")

  if c_rate is None: out["BANK_COMMISSION_RATE_PCT"] = pd.NA
  else: out["BANK_COMMISSION_RATE_PCT"] = pd.to_numeric(out[c_rate], errors="coerce")

  out["SOURCE_FILE"] = str(source_file or "")

  # Filter gateways (case-insensitive, trim)
  g = out["GATEWAY"].astype(str).str.strip().str.lower()
  keep = g.isin(["frimi", "lanka qr", "lankaqr", "lanka_qr"])
  out = out[keep].copy()

  # Revenue formula (exactly as requested)
  out["REVENUE"] = (
    pd.to_numeric(out["DISCOUNT_PAYMENT_AMOUNT"], errors="coerce").fillna(0)
    - pd.to_numeric(out["BANK_COMMISSION_RATE_PCT"], errors="coerce").fillna(0)
  )

  return out[[
    "TXN_DATE","DISCOUNT_PAYMENT_AMOUNT","BANK_COMMISSION_RATE_PCT","GATEWAY","REVENUE","SOURCE_FILE"
  ]]

def calc_hnb_ipg_revenue_dashboard(commission_df: pd.DataFrame) -> tuple[pd.DataFrame, float, dict]:
  """
  Input: normalized commission rows with TXN_DATE + REVENUE
  Output:
    daily_df columns: DATE (string label), REVENUE (float)
      - Fri/Sat/Sun consecutive days combined into one row with "YYYY-MM-DD to YYYY-MM-DD"
      - Others as "YYYY-MM-DD"
    total_rev: float
    info: dict
  """
  if commission_df is None or commission_df.empty:
    daily_df = pd.DataFrame(columns=["DATE", "REVENUE"])
    return daily_df, 0.0, {"filtered_rows": 0, "daily_rows": 0}

  df = commission_df.copy()
  df["TXN_DATE"] = pd.to_datetime(df["TXN_DATE"], errors="coerce")
  df = df[df["TXN_DATE"].notna()].copy()

  df["REVENUE"] = pd.to_numeric(df["REVENUE"], errors="coerce").fillna(0)

  # Daily totals
# Daily totals (explicitly name the date column)
  daily = (
    df.assign(DATE=df["TXN_DATE"].dt.date)
      .groupby("DATE", as_index=False)["REVENUE"]
      .sum()
  )

  # daily["DATE"] is python date objects

  # Weekend grouping (Fri/Sat/Sun consecutive)
  daily = daily.sort_values("DATE").reset_index(drop=True)

  rows = []
  i = 0
  while i < len(daily):
    d0 = daily.loc[i, "DATE"]
    r0 = float(daily.loc[i, "REVENUE"])

    # weekday(): Mon=0 ... Sun=6, so Fri=4 Sat=5 Sun=6
    if d0.weekday() == 4 and i + 2 < len(daily):
      d1 = daily.loc[i + 1, "DATE"]
      d2 = daily.loc[i + 2, "DATE"]
      if d1 == (d0 + timedelta(days=1)) and d2 == (d0 + timedelta(days=2)):
        r = r0 + float(daily.loc[i + 1, "REVENUE"]) + float(daily.loc[i + 2, "REVENUE"])
        rows.append({
          "DATE": f"{d0.strftime('%Y-%m-%d')} to {d2.strftime('%Y-%m-%d')}",
          "REVENUE": round(r, 4),
        })
        i += 3
        continue

    rows.append({"DATE": d0.strftime("%Y-%m-%d"), "REVENUE": round(r0, 4)})
    i += 1

  out_df = pd.DataFrame(rows, columns=["DATE", "REVENUE"])
  total_rev = round(float(out_df["REVENUE"].sum()) if not out_df.empty else 0.0, 4)

  _ipg_matched = df[["TXN_DATE", "REVENUE"]].copy() if not df.empty else pd.DataFrame(columns=["TXN_DATE", "REVENUE"])
  if not _ipg_matched.empty:
    _ipg_matched["match_key"] = _ipg_matched["TXN_DATE"].astype(str).str[:10]
    _ipg_matched["TXN_DATE"] = pd.to_datetime(_ipg_matched["TXN_DATE"], errors="coerce").dt.date
  else:
    _ipg_matched["match_key"] = pd.Series(dtype=str)

  info = {
    "filtered_rows": int(len(df)),
    "daily_rows": int(len(out_df)),
    "matched_rows": _ipg_matched[["TXN_DATE", "match_key", "REVENUE"]].copy() if not _ipg_matched.empty else pd.DataFrame(columns=["TXN_DATE", "match_key", "REVENUE"]),
    "excluded_rows": pd.DataFrame(columns=["TXN_DATE", "match_key", "REVENUE"]),
  }
  return out_df, total_rev, info


# =============================================================================
# ✅ HNB IPG USD-USD (Revenue) — DB Carry-Forward + 4 Separate Exports (NEW)
#    - Uses existing per-mode DB tables: open_portal_ipg_hnb_usd_usd / open_bank_ipg_hnb_usd_usd
#    - Stores normalized revenue rows in raw_json/raw_cols
#    - Replaces (overwrites) stored unreconciled set after each run (clean carry-forward)
# =============================================================================

import hashlib

def _sha1(s: str) -> str:
  return hashlib.sha1((s or "").encode("utf-8")).hexdigest()

def _dt_to_yyyy_mm_dd(v) -> str:
  if v is None or (isinstance(v, float) and pd.isna(v)):
    return ""
  try:
    d = pd.to_datetime(v, errors="coerce")
    if pd.isna(d):
      return ""
    return d.strftime("%Y-%m-%d")
  except Exception:
    return ""

def _load_json_safe(s: str) -> dict:
  if not s:
    return {}
  try:
    return json.loads(s)
  except Exception:
    return {}

def _ensure_hnb_usd_usd_tables(conn):
  """
  Uses your db.ensure_mode_tables() to guarantee tables exist.
  """
  import db
  # channel=ipg, bank=hnb_usd_usd (already allowed in your db.py)
  pt, bt = db.ensure_mode_tables(conn, "ipg", "hnb_usd_usd")
  return pt, bt

def db_load_open_hnb_ipg_usd_usd_revenue(conn, user_id: int) -> tuple[pd.DataFrame, pd.DataFrame]:
  """
  Load carry-forward unreconciled (portal + bank) from DB and return:
    portal_df columns: PORTAL_DATE, MERCHANT, SEGMENT_ID, SEGMENT, REVENUE, SOURCE_FILE
    bank_df columns:   BANK_DATE, PARTICULARS, SEGMENT_ID, SEGMENT, CREDIT, SOURCE_FILE
  """
  pt, bt = _ensure_hnb_usd_usd_tables(conn)

  # We stored normalized rows in raw_json (not the original upload columns).
  prows = conn.execute(
    f"SELECT raw_json FROM {pt} WHERE user_id=? ORDER BY inserted_at ASC, id ASC",
    (int(user_id),)
  ).fetchall()

  brows = conn.execute(
    f"SELECT raw_json FROM {bt} WHERE user_id=? ORDER BY inserted_at ASC, id ASC",
    (int(user_id),)
  ).fetchall()

  # --- portal
  portal_records = []
  for r in prows:
    payload = _load_json_safe(r["raw_json"])
    if payload:
      portal_records.append(payload)

  portal_df = pd.DataFrame(portal_records) if portal_records else pd.DataFrame(
    columns=["PORTAL_DATE","MERCHANT","SEGMENT_ID","SEGMENT","REVENUE","SOURCE_FILE"]
  )

  if not portal_df.empty:
    portal_df["PORTAL_DATE"] = pd.to_datetime(portal_df.get("PORTAL_DATE"), errors="coerce")
    portal_df["REVENUE"] = pd.to_numeric(portal_df.get("REVENUE"), errors="coerce")
    portal_df["MERCHANT"] = portal_df.get("MERCHANT","").astype(str)
    portal_df["SEGMENT_ID"] = portal_df.get("SEGMENT_ID","").astype(str)
    portal_df["SEGMENT"] = portal_df.get("SEGMENT","").astype(str)
    portal_df["SOURCE_FILE"] = portal_df.get("SOURCE_FILE","").astype(str)
    portal_df = portal_df[["PORTAL_DATE","MERCHANT","SEGMENT_ID","SEGMENT","REVENUE","SOURCE_FILE"]]
  else:
    portal_df = pd.DataFrame(columns=["PORTAL_DATE","MERCHANT","SEGMENT_ID","SEGMENT","REVENUE","SOURCE_FILE"])

  # --- bank
  bank_records = []
  for r in brows:
    payload = _load_json_safe(r["raw_json"])
    if payload:
      bank_records.append(payload)

  bank_df = pd.DataFrame(bank_records) if bank_records else pd.DataFrame(
    columns=["BANK_DATE","PARTICULARS","SEGMENT_ID","SEGMENT","CREDIT","SOURCE_FILE"]
  )

  if not bank_df.empty:
    bank_df["BANK_DATE"] = pd.to_datetime(bank_df.get("BANK_DATE"), errors="coerce")
    bank_df["CREDIT"] = pd.to_numeric(bank_df.get("CREDIT"), errors="coerce")
    bank_df["PARTICULARS"] = bank_df.get("PARTICULARS","").astype(str)
    bank_df["SEGMENT_ID"] = bank_df.get("SEGMENT_ID","").astype(str)
    bank_df["SEGMENT"] = bank_df.get("SEGMENT","").astype(str)
    bank_df["SOURCE_FILE"] = bank_df.get("SOURCE_FILE","").astype(str)
    bank_df = bank_df[["BANK_DATE","PARTICULARS","SEGMENT_ID","SEGMENT","CREDIT","SOURCE_FILE"]]
  else:
    bank_df = pd.DataFrame(columns=["BANK_DATE","PARTICULARS","SEGMENT_ID","SEGMENT","CREDIT","SOURCE_FILE"])

  return portal_df, bank_df

def db_replace_open_hnb_ipg_usd_usd_revenue(
  conn,
  user_id: int,
  unreconciled_portal_df: pd.DataFrame,
  unreconciled_bank_df: pd.DataFrame,
  run_id: Optional[int] = None,
):

  """
  Overwrite carry-forward tables for (ipg, hnb_usd_usd) for this user.
  This is the cleanest + safest way for your revenue mode (not 1-to-1 match_key).
  """
  pt, bt = _ensure_hnb_usd_usd_tables(conn)

  # clear existing carry-forward
  conn.execute(f"DELETE FROM {pt} WHERE user_id=?", (int(user_id),))
  conn.execute(f"DELETE FROM {bt} WHERE user_id=?", (int(user_id),))

  up = unreconciled_portal_df if unreconciled_portal_df is not None else pd.DataFrame()
  ub = unreconciled_bank_df if unreconciled_bank_df is not None else pd.DataFrame()

  # ---- insert portal unreconciled
  if not up.empty:
    # normalize expected cols
    up2 = up.copy()
    up2["PORTAL_DATE"] = pd.to_datetime(up2.get("PORTAL_DATE"), errors="coerce")
    up2["REVENUE"] = pd.to_numeric(up2.get("REVENUE"), errors="coerce")

    rows = []
    for i, r in up2.reset_index(drop=True).iterrows():
      payload = {
        "PORTAL_DATE": _dt_to_yyyy_mm_dd(r.get("PORTAL_DATE")),
        "MERCHANT": str(r.get("MERCHANT","") or ""),
        "SEGMENT_ID": str(r.get("SEGMENT_ID","") or ""),
        "SEGMENT": str(r.get("SEGMENT","") or ""),
        "REVENUE": float(r.get("REVENUE")) if pd.notna(r.get("REVENUE")) else None,
        "SOURCE_FILE": str(r.get("SOURCE_FILE","") or ""),
      }
      raw_cols = ["PORTAL_DATE","MERCHANT","SEGMENT_ID","SEGMENT","REVENUE","SOURCE_FILE"]
      raw_json = json.dumps(payload, default=str)
      mk = _sha1(raw_json + f"|P|{i}")

      # Store into generic per-mode table columns (schema unchanged)
      # mid   := SEGMENT_ID
      # tid   := MERCHANT (for trace)
      # amount:= REVENUE
      rows.append((
       int(user_id),
        int(run_id) if run_id else None,
        mk,
        payload["SEGMENT_ID"],# mid
        payload["MERCHANT"],  # tid
        payload["MERCHANT"],  # card_raw (for readability)
        "",                   # card_first4
        "",                   # card_last4
        payload["REVENUE"],   # amount
        payload["SOURCE_FILE"],
        json.dumps(raw_cols),
        raw_json,
      ))

    conn.executemany(
      f"""INSERT INTO {pt}(
            user_id, run_id, match_key, mid, tid, card_raw, card_first4, card_last4,
            amount, source_file, raw_cols, raw_json
          ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?)""",
      rows
    )

  # ---- insert bank unreconciled
  if not ub.empty:
    ub2 = ub.copy()
    ub2["BANK_DATE"] = pd.to_datetime(ub2.get("BANK_DATE"), errors="coerce")
    ub2["CREDIT"] = pd.to_numeric(ub2.get("BANK_CREDIT", ub2.get("CREDIT")), errors="coerce")

    rows = []
    for i, r in ub2.reset_index(drop=True).iterrows():
      # allow either column name CREDIT or BANK_CREDIT (your unreconciled_bank_df uses BANK_CREDIT)
      credit_val = r.get("BANK_CREDIT", r.get("CREDIT"))
      payload = {
        "BANK_DATE": _dt_to_yyyy_mm_dd(r.get("BANK_DATE")),
        "PARTICULARS": str(r.get("PARTICULARS", r.get("BANK_PARTICULARS","")) or ""),
        "SEGMENT_ID": str(r.get("SEGMENT_ID","") or ""),
        "SEGMENT": str(r.get("SEGMENT","") or ""),
        "CREDIT": float(credit_val) if pd.notna(credit_val) else None,
        "SOURCE_FILE": str(r.get("SOURCE_FILE","") or ""),
      }
      raw_cols = ["BANK_DATE","PARTICULARS","SEGMENT_ID","SEGMENT","CREDIT","SOURCE_FILE"]
      raw_json = json.dumps(payload, default=str)
      mk = _sha1(raw_json + f"|B|{i}")

      # merchantid := SEGMENT_ID
      # card_masked:= PARTICULARS (for trace)
      # amount     := CREDIT
      rows.append((
       int(user_id),
        int(run_id) if run_id else None,
        mk,
        payload["SEGMENT_ID"],              # merchantid
        "",                                 # tid
        payload["PARTICULARS"],             # card_masked
        "",                                 # card_first4
        "",                                 # card_last4
        payload["CREDIT"],                  # amount
        payload["SOURCE_FILE"],
        json.dumps(raw_cols),
        raw_json,
      ))

    conn.executemany(
      f"""INSERT INTO {bt}(
            user_id, run_id, match_key, merchantid, tid, card_masked, card_first4, card_last4,
            amount, source_file, raw_cols, raw_json
          ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?)""",
      rows
    )

def reconcile_hnb_ipg_usd_usd_revenue_with_carryforward(
  conn,
  portal_today: pd.DataFrame,
  bank_today: pd.DataFrame,
  *,
  user_id: int,
  run_id: Optional[int] = None,
  tol: float = 0.01
):

  """
  1) Load previous unreconciled from DB
  2) Append today's prepped data
  3) Run YOUR EXISTING reconcile_hnb_ipg_usd_revenue() (unchanged)
  4) Save remaining unreconciled back into DB for next day carry-forward
  Returns: (reconciled_df, unreconciled_bank_df, unreconciled_portal_df, stats)
  """
  open_portal, open_bank = db_load_open_hnb_ipg_usd_usd_revenue(conn, user_id)

  portal_today = portal_today if portal_today is not None else pd.DataFrame()
  bank_today = bank_today if bank_today is not None else pd.DataFrame()

  portal_all = pd.concat([open_portal, portal_today], ignore_index=True) if not open_portal.empty else portal_today.copy()
  bank_all = pd.concat([open_bank, bank_today], ignore_index=True) if not open_bank.empty else bank_today.copy()

  reconciled_df, unreconciled_bank_df, unreconciled_portal_df = reconcile_hnb_ipg_usd_revenue(
    portal_all,
    bank_all,
    tol=tol
  )

  # Save carry-forward (overwrite)

  if run_id is not None:
      _snapshot_hnb_usd_usd_carry_in(conn, user_id=user_id, run_id=run_id)

      db_replace_open_hnb_ipg_usd_usd_revenue(
        conn,
        user_id,
        unreconciled_portal_df,
        unreconciled_bank_df,
        run_id=run_id
      )

  stats = {
    "carry_in_portal": int(len(open_portal)) if open_portal is not None else 0,
    "carry_in_bank": int(len(open_bank)) if open_bank is not None else 0,
    "today_portal": int(len(portal_today)) if portal_today is not None else 0,
    "today_bank": int(len(bank_today)) if bank_today is not None else 0,
    "reconciled_rows": int(len(reconciled_df)) if reconciled_df is not None else 0,
    "unreconciled_portal_rows": int(len(unreconciled_portal_df)) if unreconciled_portal_df is not None else 0,
    "unreconciled_bank_rows": int(len(unreconciled_bank_df)) if unreconciled_bank_df is not None else 0,
  }

  return reconciled_df, unreconciled_bank_df, unreconciled_portal_df, stats

def _rebuild_raw_frame(df: pd.DataFrame, *, add_source_file: bool = True) -> pd.DataFrame:
  """
  Convert raw_cols/raw_json snapshot back into the original uploaded table:
    - Each key in raw_json becomes a column
    - Column order matches raw_cols exactly
    - raw_cols/raw_json DO NOT appear in output
    - Optionally adds source_file as the only extra column
  """
  if df is None or df.empty:
    return pd.DataFrame()

  if "raw_json" not in df.columns or "raw_cols" not in df.columns:
    return pd.DataFrame()

  # 1) Determine original upload column order from first non-empty raw_cols
  upload_cols = None
  for x in df["raw_cols"].tolist():
    if x is None or (isinstance(x, float) and pd.isna(x)):
      continue
    try:
      cols = json.loads(x) if isinstance(x, str) else x
      if isinstance(cols, list) and cols:
        upload_cols = [str(c) for c in cols]
        break
    except Exception:
      continue
  if not upload_cols:
    return pd.DataFrame()

  # 2) Expand raw_json into row dicts
  rows = []
  for x in df["raw_json"].tolist():
    if x is None or (isinstance(x, float) and pd.isna(x)):
      rows.append({})
      continue
    if isinstance(x, dict):
      rows.append(x)
      continue
    s = str(x).strip()
    if not s:
      rows.append({})
      continue
    try:
      rows.append(json.loads(s))
    except Exception:
      rows.append({})

  out = pd.DataFrame(rows)

  # 3) Force EXACT upload cols + order
  for c in upload_cols:
    if c not in out.columns:
      out[c] = None
  out = out[upload_cols]

  # 4) ONLY optional extra col
  if add_source_file:
    out["source_file"] = df.get("source_file", "").astype(str).values

  return out



def export_seylan_justpay_gmv_recon_report(
    *,
    reconciled_df: pd.DataFrame,
    unreconciled_portal_df: pd.DataFrame,
    unreconciled_bank_df: pd.DataFrame,
    out_path: str
) -> None:

    def _expand_raw(unrec_df: pd.DataFrame) -> pd.DataFrame:
        if unrec_df is None or unrec_df.empty:
            return pd.DataFrame()

        # if raw_json missing, just return as-is (minus internal columns)
        if "raw_json" not in unrec_df.columns:
            return unrec_df.drop(columns=[c for c in ["raw_cols", "raw_json"] if c in unrec_df.columns], errors="ignore")

        rows = []
        for _, r in unrec_df.iterrows():
            try:
                d = json.loads(r.get("raw_json") or "{}")
            except Exception:
                d = {}
            d["source_file"] = r.get("source_file", "")
            rows.append(d)

        out = pd.DataFrame(rows)

        # order columns based on raw_cols if possible
        raw_cols = None
        if "raw_cols" in unrec_df.columns:
            try:
                raw_cols = json.loads((unrec_df["raw_cols"].dropna().iloc[0]) or "[]")
            except Exception:
                raw_cols = None

        if raw_cols:
            ordered = [c for c in raw_cols if c in out.columns]
            if "source_file" in out.columns and "source_file" not in ordered:
                ordered.append("source_file")
            extras = [c for c in out.columns if c not in ordered]
            out = out[ordered + extras]
        else:
            cols = [c for c in out.columns if c != "source_file"]
            if "source_file" in out.columns:
                cols.append("source_file")
            out = out[cols]

        return out

    up_raw = _expand_raw(unreconciled_portal_df)
    ub_raw = _expand_raw(unreconciled_bank_df)

    # ✅ THIS is what you were missing
    with pd.ExcelWriter(out_path, engine="openpyxl") as w:
        (reconciled_df if reconciled_df is not None else pd.DataFrame()).to_excel(
            w, index=False, sheet_name="RECONCILED"
        )
        up_raw.to_excel(w, index=False, sheet_name="UNRECONCILED_PORTAL")
        ub_raw.to_excel(w, index=False, sheet_name="UNRECONCILED_BANK")

def export_seylan_revenue_report(
  daily_df: pd.DataFrame,
  total_revenue: float,
  info: Optional[dict] = None,
  *,
  out_path: str,
):
  """
  Mirrors the Commercial/JustPay Revenue export style:
    - Summary sheet (single row)
    - Daily_Revenue sheet (DATE, REVENUE)

  Parameters:
    daily_df: DataFrame with columns ["DATE", "REVENUE"]
    total_revenue: float
    info: optional dict with stats (ex: excluded rows count, etc.)
  """

  daily = daily_df.copy() if daily_df is not None else pd.DataFrame(columns=["DATE", "REVENUE"])
  if not daily.empty:
    # Normalize
    if "DATE" in daily.columns:
      daily["DATE"] = pd.to_datetime(daily["DATE"], errors="coerce").dt.date
    if "REVENUE" in daily.columns:
      daily["REVENUE"] = pd.to_numeric(daily["REVENUE"], errors="coerce").fillna(0.0).round(4)

    daily = daily[["DATE", "REVENUE"]].copy()

  info = info or {}

  summary_row = {
    "TOTAL_REVENUE": float(round(float(total_revenue or 0.0) + 1e-9, 2)),
  }

  # Keep optional info keys (same pattern as your JustPay export)
  for k in [
    "excluded_by_unreconciled_gmv",
    "included_commission_rows",
    "commission_rows_in",
    "commission_rows_after_exclusion",
    "revenue_formula",
    "exclusion_rule",
    "note",
  ]:
    if k in info:
      summary_row[k.upper()] = info[k]

  summary = pd.DataFrame([summary_row])

  with pd.ExcelWriter(out_path, engine="openpyxl") as w:
    summary.to_excel(w, index=False, sheet_name="Summary")
    daily.to_excel(w, index=False, sheet_name="Daily_Revenue")


def export_hnb_ipg_usd_usd_revenue_reports_separate(
  reconciled_df: pd.DataFrame,
  unreconciled_bank_df: pd.DataFrame,
  unreconciled_portal_df: pd.DataFrame,
  *,
  out_reconciled_path: str,
  out_unreconciled_bank_path: str,
  out_unreconciled_portal_path: str,
  out_summary_path: str,
):
  """
  ✅ Creates exactly 4 separate excel files (each contains exactly 1 sheet)
  ✅ Adds suggestion columns to Unreconciled_Portal (weekly + row-level)
  """
  rec = reconciled_df if reconciled_df is not None else pd.DataFrame()
  ub = unreconciled_bank_df if unreconciled_bank_df is not None else pd.DataFrame()
  up = unreconciled_portal_df if unreconciled_portal_df is not None else pd.DataFrame()

  # ✅ ADD SUGGESTIONS (does not reconcile)
  if not up.empty and not ub.empty:
    up = add_weekly_possible_bank_matches_to_unreconciled_portal(
      up, ub, tol=0.01, max_abs_diff=50.0
    )
    up = add_row_level_possible_bank_matches_to_unreconciled_portal(
      up, ub, tol=0.01, max_abs_diff=50.0
    )

  def _sumcol(df, col):
    if df is None or df.empty or col not in df.columns:
      return 0.0
    return float(pd.to_numeric(df[col], errors="coerce").fillna(0).sum())

  summary = pd.DataFrame([{
    "RECONCILED_BANK_ROWS": len(rec),
    "UNRECONCILED_BANK_ROWS": len(ub),
    "UNRECONCILED_PORTAL_ROWS": len(up),
    "RECONCILED_BANK_TOTAL": _sumcol(rec, "BANK_CREDIT"),
    "UNRECONCILED_BANK_TOTAL": _sumcol(ub, "BANK_CREDIT"),
    "UNRECONCILED_PORTAL_TOTAL_REVENUE": _sumcol(up, "REVENUE"),
  }])

  with pd.ExcelWriter(out_unreconciled_portal_path, engine="openpyxl") as w:
    up.to_excel(w, index=False, sheet_name="Unreconciled_Portal")

  with pd.ExcelWriter(out_unreconciled_bank_path, engine="openpyxl") as w:
    ub.to_excel(w, index=False, sheet_name="Unreconciled_Bank")

  with pd.ExcelWriter(out_summary_path, engine="openpyxl") as w:
    summary.to_excel(w, index=False, sheet_name="Summary")

  with pd.ExcelWriter(out_reconciled_path, engine="openpyxl") as w:
    rec.to_excel(w, index=False, sheet_name="Reconciled")

  return summary

def _ensure_hnb_usd_usd_history_table(conn):
  conn.execute(
    """
    CREATE TABLE IF NOT EXISTS hnb_usd_usd_revenue_cf_history (
      id BIGINT PRIMARY KEY AUTO_INCREMENT,
      user_id BIGINT NOT NULL,
      run_id BIGINT NOT NULL,
      side TEXT NOT NULL,
      raw_json TEXT NOT NULL,
      created_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP
    )
    """
  )


def _snapshot_hnb_usd_usd_carry_in(conn, *, user_id: int, run_id: int):
  _ensure_hnb_usd_usd_history_table(conn)
  pt, bt = _ensure_hnb_usd_usd_tables(conn)

  prows = conn.execute(
    f"SELECT raw_json FROM {pt} WHERE user_id=?",
    (int(user_id),)
  ).fetchall()

  brows = conn.execute(
    f"SELECT raw_json FROM {bt} WHERE user_id=?",
    (int(user_id),)
  ).fetchall()

  if prows:
    conn.executemany(
      "INSERT INTO hnb_usd_usd_revenue_cf_history(user_id, run_id, side, raw_json) VALUES (?,?,?,?)",
      [(user_id, run_id, "portal", r["raw_json"]) for r in prows if r["raw_json"]]
    )

  if brows:
    conn.executemany(
      "INSERT INTO hnb_usd_usd_revenue_cf_history(user_id, run_id, side, raw_json) VALUES (?,?,?,?)",
      [(user_id, run_id, "bank", r["raw_json"]) for r in brows if r["raw_json"]]
    )


def clear_hnb_ipg_usd_usd_revenue_state(conn, *, user_id: int):
  pt, bt = _ensure_hnb_usd_usd_tables(conn)
  conn.execute(f"DELETE FROM {pt} WHERE user_id=?", (int(user_id),))
  conn.execute(f"DELETE FROM {bt} WHERE user_id=?", (int(user_id),))
  conn.execute("DELETE FROM hnb_usd_usd_revenue_cf_history WHERE user_id=?", (int(user_id),))


def undo_hnb_ipg_usd_usd_revenue_run(conn, *, user_id: int, run_id: int):
  _ensure_hnb_usd_usd_history_table(conn)
  pt, bt = _ensure_hnb_usd_usd_tables(conn)

  snap_p = conn.execute(
    "SELECT raw_json FROM hnb_usd_usd_revenue_cf_history WHERE user_id=? AND run_id=? AND side='portal'",
    (int(user_id), int(run_id))
  ).fetchall()

  snap_b = conn.execute(
    "SELECT raw_json FROM hnb_usd_usd_revenue_cf_history WHERE user_id=? AND run_id=? AND side='bank'",
    (int(user_id), int(run_id))
  ).fetchall()

  conn.execute(f"DELETE FROM {pt} WHERE user_id=?", (int(user_id),))
  conn.execute(f"DELETE FROM {bt} WHERE user_id=?", (int(user_id),))

  for rows, table, side in [
    (snap_p, pt, "portal"),
    (snap_b, bt, "bank"),
  ]:
    for i, r in enumerate(rows):
      payload = json.loads(r["raw_json"])
      mk = _sha1(r["raw_json"] + f"|RESTORE|{side}|{i}")
      if side == "portal":
        conn.execute(
          f"""INSERT INTO {table}(
               user_id, run_id, match_key, mid, tid, card_raw,
               card_first4, card_last4, amount, source_file,
               raw_cols, raw_json
             ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?)""",
          (
            user_id, None, mk,
            payload.get("SEGMENT_ID",""),
            payload.get("MERCHANT",""),
            payload.get("MERCHANT",""),
            "", "",
            payload.get("REVENUE"),
            payload.get("SOURCE_FILE",""),
            json.dumps(list(payload.keys())),
            r["raw_json"],
          )
        )
      else:
        conn.execute(
          f"""INSERT INTO {table}(
               user_id, run_id, match_key, merchantid, tid, card_masked,
               card_first4, card_last4, amount, source_file,
               raw_cols, raw_json
             ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?)""",
          (
            user_id, None, mk,
            payload.get("SEGMENT_ID",""),
            "",
            payload.get("PARTICULARS",""),
            "", "",
            payload.get("CREDIT"),
            payload.get("SOURCE_FILE",""),
            json.dumps(list(payload.keys())),
            r["raw_json"],
          )
        )

  conn.execute(
    "DELETE FROM hnb_usd_usd_revenue_cf_history WHERE user_id=? AND run_id=?",
    (int(user_id), int(run_id))
  )
