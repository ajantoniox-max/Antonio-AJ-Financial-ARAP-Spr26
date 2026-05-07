#!/usr/bin/env python3
"""
Bank Reconciliation Pattern Matching Engine  v8.0
==================================================
Scoring weights  : Amount 52.5% | Date 42.5% | Text 5%
Match categories : complete | fuzzy | no-match
Database         : Azure PostgreSQL (schema v8.1)
Authentication   : Azure Entra ID (JWT bearer token)
Output           : Single XLSX report — summary + no-matches + fuzzy + complete

Pass architecture (generic — no institution-specific terminology):
  Pass 1 : Unique exact amount  — amount appears once in each file → auto-match
  Pass 2 : Duplicate exact amt  — exact amount but duplicates exist → disambiguate by date + text
  Pass 3 : Batch aggregation    — multiple GL rows sum to one bank row
  Pass 4 : Near-amount composite— within dollar tolerance → composite score
  Pass 5 : Full composite       — remaining rows, globally optimal assignment (Hungarian)
  Collect: All remaining rows   → mismatch_results
"""

# ============================================================
# SECTION 1 — IMPORTS
# ============================================================
import os
from dotenv import load_dotenv
load_dotenv()
import re
import uuid
import math
import json
import logging
import itertools
from datetime import datetime, date, timedelta
from functools import wraps
from typing import Optional, List, Dict, Tuple, Any

import pandas as pd
import numpy as np
import psycopg2
from psycopg2.extras import execute_values, RealDictCursor, Json
import dateutil.parser as _dateutil
from rapidfuzz import fuzz
from scipy.optimize import linear_sum_assignment
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from flask import Flask, request, jsonify, send_file
import jwt
import io

# ── Optional: live public-holiday calendar ────────────────────
# Install with:  pip install holidays
# When installed, business-day calculations exclude public holidays
# in addition to weekends.  Without it, only weekends are excluded
# and a warning is logged at startup.
try:
    import holidays as _holidays_lib
    _HOLIDAYS_AVAILABLE = True
except ImportError:
    _holidays_lib = None
    _HOLIDAYS_AVAILABLE = False

# ============================================================
# SECTION 2 — LOGGING
# ============================================================
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s  %(levelname)-8s  %(message)s',
    datefmt='%Y-%m-%d %H:%M:%S',
)
log = logging.getLogger('bank_rec')

if _HOLIDAYS_AVAILABLE:
    log.info('Holiday-aware business day calculation ENABLED (pip install holidays OK).')
else:
    log.warning(
        'Holiday-aware business day calculation DISABLED — '
        '`holidays` library not installed.  Weekend exclusion still applies. '
        'Run:  pip install holidays'
    )


# ============================================================
# SECTION 3 — CONFIGURATION
# Reads all tunable parameters from system_config at batch start.
# Python constants below are fallback defaults only.
# ============================================================
_CFG_DEFAULTS = {
    'AMOUNT_WEIGHT':               0.525,
    'DATE_WEIGHT':                 0.425,
    'TEXT_WEIGHT':                 0.05,
    'AMOUNT_ROUNDING_THRESHOLD':   1.00,
    'AMOUNT_SOFT_FLAG_THRESHOLD':  100.00,
    'AMOUNT_HARD_FLAG_THRESHOLD':  1000.00,
    'COMPLETE_MATCH_MAX_DAYS':     5,
    'FUZZY_MATCH_MAX_DAYS':        14,
    'GL_AFTER_BANK_MAX_DAYS':      5,    # business days (soft-zone limit for GL-after-bank)
    'DATE_SOFT_FLAG_DAYS':         5,
    'DATE_HARD_FLAG_DAYS':         10,
    'ENABLE_TIERED_DATE_WINDOW':   False,
    'DATE_TIER1_AMOUNT':           10_000.00,
    'DATE_TIER2_AMOUNT':           100_000.00,
    'DATE_TIER1_MAX_DAYS':         7,
    'DATE_TIER2_MAX_DAYS':         10,
    'FUZZY_MIN_SCORE':             85.0,
    'BATCH_MAX_GL_ENTRIES':        10,
    'BATCH_MAX_DATE_SPAN_DAYS':   7,   # max calendar-day spread across GL entries in one batch
    'STAGING_RETENTION_DAYS':      365,   # hard constraint — 1 year minimum, no exceptions
    'MATCH_RETENTION_DAYS':        365,
    'ML_RETENTION_DAYS':           365,
    'ML_TRAINING_THRESHOLD':       500,
    # Holiday calendar — ISO 3166-1 alpha-2 country code used when
    # the `holidays` library is installed.  Set to '' to disable.
    'HOLIDAY_COUNTRY':             'US',
    # Optional subdivision (state/province) code, e.g. 'NY' for New York.
    # Leave blank to use national holidays only.
    'HOLIDAY_SUBDIVISION':         '',
}


class Config:
    """Loads system_config from the database; falls back to _CFG_DEFAULTS."""

    def __init__(self, conn):
        self._values: Dict[str, Any] = dict(_CFG_DEFAULTS)
        self._load(conn)

    def _load(self, conn):
        try:
            with conn.cursor(cursor_factory=RealDictCursor) as cur:
                cur.execute("SELECT config_key, config_value, data_type FROM system_config")
                for row in cur.fetchall():
                    k, v, t = row['config_key'], row['config_value'], row['data_type']
                    try:
                        if t == 'float':
                            self._values[k] = float(v)
                        elif t == 'int':
                            self._values[k] = int(v)
                        elif t == 'boolean':
                            self._values[k] = v.lower() in ('true', '1', 'yes')
                        else:
                            self._values[k] = v
                    except (ValueError, TypeError):
                        log.warning('Config parse error for key=%s value=%s', k, v)
        except Exception as e:
            log.error('Failed to load system_config — using defaults: %s', e)

    def f(self, key: str) -> float:
        return float(self._values.get(key, _CFG_DEFAULTS.get(key, 0.0)))

    def i(self, key: str) -> int:
        return int(self._values.get(key, _CFG_DEFAULTS.get(key, 0)))

    def b(self, key: str) -> bool:
        return bool(self._values.get(key, _CFG_DEFAULTS.get(key, False)))


# ============================================================
# SECTION 4 — DATABASE
# ============================================================

def get_db_connection():
    """Returns a psycopg2 connection using environment variables."""
    return psycopg2.connect(
        host=os.environ.get('DB_HOST', 'localhost'),
        port=int(os.environ.get('DB_PORT', 5432)),
        dbname=os.environ.get('DB_NAME', 'bank_rec'),
        user=os.environ.get('DB_USER', 'postgres'),
        password=os.environ.get('DB_PASSWORD', ''),
        sslmode=os.environ.get('DB_SSL_MODE', 'require'),
        connect_timeout=10,
    )


def call_register_batch(conn, batch_id: str, azure_oid: str,
                        bank_filename: str, gl_filename: str):
    """Calls sp_register_batch to create the batch record and purge schedule."""
    with conn.cursor() as cur:
        cur.execute(
            "CALL sp_register_batch(%s, %s, %s, %s)",
            (batch_id, azure_oid, bank_filename, gl_filename)
        )
    conn.commit()


def insert_bank_staging(conn, batch_id: str, rows: List[dict]) -> List[int]:
    """Bulk-inserts bank rows into bank_staging. Returns list of inserted ids."""
    if not rows:
        return []
    sql = """
        INSERT INTO bank_staging
          (batch_id, row_number, transaction_date, amount, currency,
           account_name, account_number, debit_credit, description,
           transaction_reference, transaction_detail, bank_reference,
           raw_data, validation_status, validation_notes)
        VALUES %s
        RETURNING id
    """
    data = [(
        batch_id,
        r['row_number'], r['transaction_date'], r['amount'],
        r.get('currency', 'USD'), r.get('account_name'), r.get('account_number'),
        r.get('debit_credit'), r.get('description'),
        r.get('transaction_reference'), r.get('transaction_detail'),
        r.get('bank_reference'),
        Json(r.get('raw_data', {})),
        r['validation_status'], r.get('validation_notes'),
    ) for r in rows]
    with conn.cursor() as cur:
        results = execute_values(cur, sql, data, fetch=True)
    conn.commit()
    return [row[0] for row in results]


def insert_gl_staging(conn, batch_id: str, rows: List[dict]) -> List[int]:
    """Bulk-inserts GL rows into gl_staging. Returns list of inserted ids."""
    if not rows:
        return []
    sql = """
        INSERT INTO gl_staging
          (batch_id, row_number, transaction_date, tran_type,
           document_number, document_reference, description,
           account, sub_account, amount, debit_credit,
           raw_data, validation_status, validation_notes)
        VALUES %s
        RETURNING id
    """
    data = [(
        batch_id,
        r['row_number'], r['transaction_date'], r.get('tran_type'),
        r.get('document_number'), r.get('document_reference'),
        r.get('description'), r.get('account'), r.get('sub_account'),
        r['amount'], r.get('debit_credit'),
        Json(r.get('raw_data', {})),
        r['validation_status'], r.get('validation_notes'),
    ) for r in rows]
    with conn.cursor() as cur:
        results = execute_values(cur, sql, data, fetch=True)
    conn.commit()
    return [row[0] for row in results]


def insert_match_results(conn, batch_id: str, matches: List[dict]):
    """Bulk-inserts matched pairs into match_results."""
    if not matches:
        return
    sql = """
        INSERT INTO match_results
          (batch_id, bank_staging_id, gl_staging_id,
           is_batch_match, batch_gl_staging_ids, batch_gl_row_count,
           match_pass, match_category, composite_score,
           amount_score, date_score, text_score,
           bank_amount, gl_amount, amount_diff, amount_flag,
           bank_date, gl_date, days_diff, date_flag,
           bank_description, gl_description,
           bank_reference, gl_reference,
           gl_document_number, gl_tran_type)
        VALUES %s
    """
    data = [(
        batch_id,
        m['bank_staging_id'], m['gl_staging_id'],
        m.get('is_batch_match', False),
        m.get('batch_gl_staging_ids'),
        m.get('batch_gl_row_count'),
        m['match_pass'], m['match_category'],
        m['composite_score'], m['amount_score'],
        m['date_score'], m['text_score'],
        m['bank_amount'], m['gl_amount'],
        m['amount_diff'], m['amount_flag'],
        m.get('bank_date'), m.get('gl_date'),
        m.get('days_diff'), m['date_flag'],
        m.get('bank_description'), m.get('gl_description'),
        m.get('bank_reference'), m.get('gl_reference'),
        m.get('gl_document_number'), m.get('gl_tran_type'),
    ) for m in matches]
    with conn.cursor() as cur:
        execute_values(cur, sql, data)
    conn.commit()


def insert_mismatch_results(conn, batch_id: str, mismatches: List[dict]):
    """Bulk-inserts unmatched transactions into mismatch_results."""
    if not mismatches:
        return
    sql = """
        INSERT INTO mismatch_results
          (batch_id, source, staging_id,
           transaction_date, amount, description, reference,
           document_number, tran_type, reason, closest_candidate_detail)
        VALUES %s
    """
    data = [(
        batch_id,
        m['source'], m.get('staging_id'),
        m.get('transaction_date'), m.get('amount'),
        m.get('description'), m.get('reference'),
        m.get('document_number'), m.get('tran_type'),
        m.get('reason'), m.get('closest_candidate_detail'),
    ) for m in mismatches]
    with conn.cursor() as cur:
        execute_values(cur, sql, data)
    conn.commit()


def update_batch_summary(conn, batch_id: str, summary: dict):
    """Updates import_batches with final reconciliation statistics."""
    with conn.cursor() as cur:
        cur.execute("""
            UPDATE import_batches SET
                lifecycle_status        = %s,
                processing_end_ts       = NOW(),
                total_bank_rows         = %s,
                total_gl_rows           = %s,
                total_complete_matches  = %s,
                total_fuzzy_matches     = %s,
                total_mismatches        = %s,
                reconciliation_rate     = %s,
                updated_at              = NOW()
            WHERE batch_id = %s
        """, (
            'completed',
            summary['total_bank'], summary['total_gl'],
            summary['complete'], summary['fuzzy'],
            summary['mismatches'],
            summary['reconciliation_rate'],
            batch_id,
        ))
    conn.commit()


def extract_and_store_ml_features(conn, batch_id: str,
                                   matches: List[dict], mismatches: List[dict],
                                   ml_days: int):
    """Extracts feature vectors and inserts into ml_training_samples."""
    samples = []
    expires = datetime.utcnow() + timedelta(days=ml_days)

    for m in matches:
        samples.append((
            batch_id,
            m.get('match_id'), None, 'match',
            m.get('bank_amount'), m.get('gl_amount'), m.get('amount_diff'),
            m.get('days_diff'),
            m.get('amount_score'), m.get('date_score'),
            m.get('text_score'), m.get('composite_score'),
            m.get('amount_flag'), m.get('date_flag'),
            m.get('is_batch_match', False), m.get('match_pass'),
            m['match_category'],
            None, expires,
        ))

    for mm in mismatches:
        label = 'mismatch_bank' if mm['source'] == 'bank' else 'mismatch_gl'
        samples.append((
            batch_id,
            None, mm.get('mismatch_id'), 'mismatch',
            mm.get('amount'), None, None,
            None, None, None, None, None,
            None, None, False, None,
            label,
            None, expires,
        ))

    if not samples:
        return

    sql = """
        INSERT INTO ml_training_samples
          (batch_id, match_id, mismatch_id, sample_type,
           bank_amount, gl_amount, amount_diff, days_diff,
           amount_score, date_score, text_score, composite_score,
           amount_flag, date_flag, is_batch_match, match_pass,
           outcome_label, training_run_id, expires_at)
        VALUES %s
    """
    with conn.cursor() as cur:
        execute_values(cur, sql, samples)

    with conn.cursor() as cur:
        cur.execute("""
            UPDATE import_batches
               SET ml_extraction_status = 'completed', updated_at = NOW()
             WHERE batch_id = %s
        """, (batch_id,))
    conn.commit()
    log.info('ML extraction: %d samples stored for batch %s', len(samples), batch_id)


# ============================================================
# SECTION 5 — UNIVERSAL DATE PARSER
# Handles every common date format without corrupting ordinal
# or natural-language dates. Returns a Python date or None.
# ============================================================

_EXPLICIT_FMTS = (
    '%Y-%m-%d', '%m/%d/%Y', '%m-%d-%Y', '%m/%d/%y',
    '%d/%m/%Y', '%d-%m-%Y', '%d-%b-%Y', '%d %b %Y',
    '%b %d, %Y', '%B %d, %Y', '%B %d %Y',
    '%Y%m%d', '%m%d%Y',
)


def parse_date_flexible(value) -> Optional[date]:
    """
    Parses virtually any date string into a Python date.

    Handles special formats:
      - MDDYYYY  (7-digit, no leading zero on month)  e.g. 7012025  → 2025-07-01
      - MMDDYYYY (8-digit)                            e.g. 07012025 → 2025-07-01
      - YYYYMMDD (8-digit compact ISO)                e.g. 20250701 → 2025-07-01
      - ISO 8601  YYYY-MM-DD
      - US slash  MM/DD/YYYY or M/D/YY
      - EU slash  DD/MM/YYYY
      - Natural   "Jul 1, 2025"  "1st January 2025"
      - Ordinals handled by dateutil (NOT stripped via regex)
    """
    if value is None:
        return None
    if isinstance(value, (date, datetime)):
        return value.date() if isinstance(value, datetime) else value
    if isinstance(value, float) and math.isnan(value):
        return None

    s = str(value).strip()
    if not s or s.lower() in ('nan', 'none', 'nat', 'null', ''):
        return None

    # ── ISO fast path (most common in GL extracts) ───────────────
    try:
        return date.fromisoformat(s[:10])
    except ValueError:
        pass

    # ── Pure-numeric strings: MDDYYYY / MMDDYYYY / YYYYMMDD ─────
    digits_only = re.sub(r'[^\d]', '', s)
    if len(digits_only) in (6, 7, 8):
        if len(digits_only) == 6:
            # MDYYYY — single-digit month AND single-digit day, no leading zeros
            # e.g. 812025 → Aug 1, 2025  (user omitted leading zero on day)
            try:
                m = int(digits_only[0])
                d = int(digits_only[1])
                y = int(digits_only[2:])
                if 1 <= m <= 12 and 1 <= d <= 31 and 1900 <= y <= 2100:
                    return date(y, m, d)
            except ValueError:
                pass
            # Also try MMDDYY (2-digit year, 6 digits)
            try:
                return datetime.strptime(digits_only, '%m%d%y').date()
            except ValueError:
                pass
        if len(digits_only) == 7:
            # MDDYYYY — single-digit month
            try:
                m, d, y = int(digits_only[0]), int(digits_only[1:3]), int(digits_only[3:])
                return date(y, m, d)
            except ValueError:
                pass
        if len(digits_only) == 8:
            # Try MMDDYYYY
            try:
                return datetime.strptime(digits_only, '%m%d%Y').date()
            except ValueError:
                pass
            # Try YYYYMMDD
            try:
                return datetime.strptime(digits_only, '%Y%m%d').date()
            except ValueError:
                pass
            # Try DDMMYYYY
            try:
                return datetime.strptime(digits_only, '%d%m%Y').date()
            except ValueError:
                pass

    # ── dateutil catch-all (handles ordinals, month names, etc.) ─
    try:
        return _dateutil.parse(s, dayfirst=False).date()
    except (ValueError, OverflowError, TypeError):
        pass

    # ── Explicit format list final fallback ──────────────────────
    for fmt in _EXPLICIT_FMTS:
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue

    log.debug('parse_date_flexible: could not parse "%s"', s)
    return None


# ============================================================
# SECTION 6 — SCORING ENGINE
# ============================================================

def score_amount(bank_amt: float, gl_amt: float,
                 cfg: Config) -> Tuple[float, str]:
    """
    Returns (score 0-100, amount_flag).
    Flag values: none | rounding | soft | hard
    Score is based on absolute dollar difference — not percentage —
    so it behaves correctly across the full range of transaction sizes.
    """
    diff = abs(bank_amt - gl_amt)

    if diff == 0.0:
        return 100.0, 'none'

    rnd = cfg.f('AMOUNT_ROUNDING_THRESHOLD')   # default $1.00
    sft = cfg.f('AMOUNT_SOFT_FLAG_THRESHOLD')  # default $100.00
    hrd = cfg.f('AMOUNT_HARD_FLAG_THRESHOLD')  # default $1,000.00

    if diff < rnd:
        # Rounding artifact — linear from 99 down to 97
        score = 99.0 - ((diff / rnd) * 2.0)
        return round(score, 2), 'rounding'

    if diff < sft:
        # Soft flag — linear from 97 down to 80
        score = 97.0 - ((diff - rnd) / (sft - rnd)) * 17.0
        return round(score, 2), 'soft'

    if diff < hrd:
        # Hard flag — linear from 79 down to 40
        score = 79.0 - ((diff - sft) / (hrd - sft)) * 39.0
        return round(max(0.0, score), 2), 'hard'

    # Beyond hard threshold — approaches 0 asymptotically
    score = max(0.0, 40.0 - math.log1p(diff - hrd) * 5.0)
    return round(score, 2), 'hard'


# ── Holiday-date cache: {(country, subdivision, year): [date, ...]} ──
# Built lazily so we never call the holidays library more than once per
# country/year combination across an entire batch run.
_HOLIDAY_CACHE: Dict[tuple, list] = {}


def _get_public_holidays(d_min: date, d_max: date,
                          country: str, subdivision: str) -> list:
    """
    Returns a list of public holiday date objects covering every calendar
    year between d_min and d_max (inclusive).  Results are cached so the
    holidays library is called at most once per (country, subdivision, year).

    Returns an empty list when:
      - country is blank or None
      - the `holidays` library is not installed
      - the country / subdivision code is unrecognised
    """
    if not _HOLIDAYS_AVAILABLE or not country:
        return []

    years = range(d_min.year, d_max.year + 1)
    all_dates: list = []

    for year in years:
        cache_key = (country.upper(), subdivision.upper() if subdivision else '', year)
        if cache_key not in _HOLIDAY_CACHE:
            try:
                kwargs: dict = {'years': year}
                if subdivision:
                    kwargs['subdiv'] = subdivision
                h = _holidays_lib.country_holidays(country.upper(), **kwargs)
                _HOLIDAY_CACHE[cache_key] = list(h.keys())
            except Exception as exc:
                log.warning('Holiday lookup failed for %s/%s %d: %s',
                            country, subdivision, year, exc)
                _HOLIDAY_CACHE[cache_key] = []
        all_dates.extend(_HOLIDAY_CACHE[cache_key])

    return all_dates


def _business_days_diff(start_date: date, end_date: date,
                         country: str = 'US', subdivision: str = '') -> int:
    """
    Returns the signed business-day count from start_date to end_date.
    Positive = end is after start; negative = end is before start.

    Excludes:
      • Saturdays and Sundays (always)
      • Public holidays for `country` / `subdivision` when the `holidays`
        library is installed (pip install holidays).

    When the holidays library is not installed, only weekends are excluded
    and a one-time warning is emitted at engine startup (see import block).

    Uses numpy.busday_count which counts from start (inclusive) to
    end (exclusive):  Fri → Mon = 1,  Mon → Mon = 1,  same day = 0.

    Examples (US calendar, 2025):
      Fri Jul 25 → Mon Jul 28  = 1 business day   (weekend only)
      Wed Jul 16 → Sat Jul 19  = 3 business days  (Sat is endpoint, excluded)
      Thu Jul 3  → Mon Jul 7   = 1 business day   (Fri Jul 4 = Independence Day)
    """
    if start_date is None or end_date is None:
        return 0

    d_min = min(start_date, end_date)
    d_max = max(start_date, end_date)
    public_holidays = _get_public_holidays(d_min, d_max, country, subdivision)

    return int(np.busday_count(start_date, end_date, holidays=public_holidays))


def _complete_match_days(bank_amt: float, cfg: Config) -> int:
    """
    Returns the complete-match date window (days) for a transaction.
    Uses tiered windows when ENABLE_TIERED_DATE_WINDOW = true.
    """
    if not cfg.b('ENABLE_TIERED_DATE_WINDOW'):
        return cfg.i('COMPLETE_MATCH_MAX_DAYS')

    amt = abs(bank_amt)
    if amt >= cfg.f('DATE_TIER2_AMOUNT'):
        return cfg.i('DATE_TIER2_MAX_DAYS')
    if amt >= cfg.f('DATE_TIER1_AMOUNT'):
        return cfg.i('DATE_TIER1_MAX_DAYS')
    return cfg.i('COMPLETE_MATCH_MAX_DAYS')


def score_date(bank_date: Optional[date], gl_date: Optional[date],
               bank_amt: float, cfg: Config) -> Tuple[float, str, int]:
    """
    Returns (score 0-100, date_flag, days_diff).
    days_diff is signed: negative = GL before bank (normal / expected),
                         positive = GL after bank (abnormal).
    Flag values: none | soft | hard
    """
    if bank_date is None or gl_date is None:
        return 60.0, 'soft', 0   # unknown date → neutral with soft flag

    days_diff = (gl_date - bank_date).days   # negative = GL before bank

    complete_max = _complete_match_days(bank_amt, cfg)
    fuzzy_max    = cfg.i('FUZZY_MATCH_MAX_DAYS')        # 14
    gl_after_max = cfg.i('GL_AFTER_BANK_MAX_DAYS')      # 5 business days (soft-zone limit)
    soft_days    = cfg.i('DATE_SOFT_FLAG_DAYS')         # 5
    hard_days    = cfg.i('DATE_HARD_FLAG_DAYS')         # 10

    # ── GL before bank (normal direction) ────────────────────────
    if days_diff <= 0:
        abs_diff = abs(days_diff)

        if abs_diff <= complete_max:
            return 100.0, 'none', days_diff

        # Beyond complete window: soft flag zone
        soft_boundary = complete_max + soft_days
        if abs_diff <= soft_boundary:
            decay = (abs_diff - complete_max) / soft_days
            score = 100.0 - decay * 20.0
            return round(score, 2), 'soft', days_diff

        # Hard flag zone up to fuzzy_max
        if abs_diff <= fuzzy_max:
            decay = (abs_diff - soft_boundary) / max(1, fuzzy_max - soft_boundary)
            score = 80.0 - decay * 45.0
            return round(max(0.0, score), 2), 'hard', days_diff

        # Beyond fuzzy_max → no-match territory
        return 0.0, 'hard', days_diff

    # ── GL after bank (abnormal direction) — scored in BUSINESS DAYS ─
    # A Friday bank date with a Monday GL date is 3 calendar days but
    # only 1 business day — the weekend gap does not represent processing
    # delay.  All thresholds in this branch are in business days.
    # The calendar days_diff value is preserved for display in the report.
    biz_diff = _business_days_diff(
        bank_date, gl_date,
        country=cfg._values.get('HOLIDAY_COUNTRY', 'US'),
        subdivision=cfg._values.get('HOLIDAY_SUBDIVISION', ''),
    )  # always ≥ 0 here; excludes weekends + public holidays when available

    # 0–2 business days: normal weekend / holiday posting buffer.
    # Flag = NONE so that exact-amount pairs can classify as COMPLETE.
    # Example: Fri bank → Mon GL = 1 business day → COMPLETE with $0 diff.
    if biz_diff <= 2:
        return 100.0, 'none', days_diff

    # 3–GL_AFTER_BANK_MAX_DAYS business days: soft flag.
    # Unusual but plausible (e.g. mid-week GL delay, Saturday posting).
    if biz_diff <= gl_after_max:         # gl_after_max now = business days (default 5)
        decay = (biz_diff - 2) / max(1, gl_after_max - 2)
        score = 95.0 - decay * 20.0      # 95 → 75 across the soft zone
        return round(score, 2), 'soft', days_diff

    # Beyond soft zone up to ~10 business days: hard flag.
    hard_biz_max = gl_after_max + 5      # e.g. 5 + 5 = 10 business days
    if biz_diff <= hard_biz_max:
        decay = (biz_diff - gl_after_max) / max(1, hard_biz_max - gl_after_max)
        score = 75.0 - decay * 50.0      # 75 → 25 across the hard zone
        return round(max(0.0, score), 2), 'hard', days_diff

    # Beyond hard zone — score=0 ensures the pair fails the composite
    # score gate in classify_match() regardless of amount or text.
    return 0.0, 'hard', days_diff


def score_text(bank_desc: Any, gl_desc: Any,
               bank_ref: Any, gl_ref: Any,
               gl_doc_num: Any) -> float:
    """
    Returns a 0-100 score for the text component.
    Weights within the 10% bucket:
      Description      : 40%
      Document reference: 40%
      Document number   : 20%
    Missing fields contribute a neutral 50 to their portion
    (blank data should not penalise the score).
    """
    def clean(v: Any) -> str:
        s = str(v).strip() if v is not None else ''
        return '' if s.lower() in ('nan', 'none', 'nat', '') else s

    bd = clean(bank_desc)
    gd = clean(gl_desc)
    br = clean(bank_ref)
    gr = clean(gl_ref)
    gn = clean(gl_doc_num)

    # Description similarity — neutral 75 when missing (not penalised)
    desc_score = fuzz.token_sort_ratio(bd, gd) if bd and gd else 75.0

    # Reference similarity — neutral 75 when missing (not penalised)
    if br and gr:
        ref_score = max(
            fuzz.token_sort_ratio(br, gr),
            fuzz.partial_ratio(br, gr),
        )
    elif br and gn:
        ref_score = max(
            fuzz.token_sort_ratio(br, gn),
            fuzz.partial_ratio(br, gn),
        )
    else:
        ref_score = 75.0

    # Document number similarity — only compare bank_ref to GL doc_num when no GL
    # doc_reference exists.  If we already matched via ref_score (br↔gr), comparing
    # a reference string like "ACH-BENE-20250715" against a numeric doc number "10005"
    # is meaningless and unfairly drags the text score down.
    if br and gn and not gr:
        doc_score = fuzz.partial_ratio(br, gn)
    else:
        doc_score = 75.0

    # Weights: reference is the primary transaction identifier (60 %),
    # description is secondary (20 %), doc number is supplemental (20 %).
    composite = desc_score * 0.20 + ref_score * 0.60 + doc_score * 0.20
    return round(min(100.0, composite), 2)


def composite_score(a_score: float, d_score: float,
                    t_score: float, cfg: Config) -> float:
    """Computes the weighted composite score (0-100)."""
    return round(
        a_score * cfg.f('AMOUNT_WEIGHT') +
        d_score * cfg.f('DATE_WEIGHT') +
        t_score * cfg.f('TEXT_WEIGHT'),
        2
    )


def classify_match(amount_diff: float, days_diff: int,
                   amount_flag: str, date_flag: str,
                   comp: float, cfg: Config) -> Optional[str]:
    """
    Returns 'complete', 'fuzzy', or None (no-match).

    Independent hard gates:
      - Dollar difference > AMOUNT_HARD_FLAG_THRESHOLD → no-match
      - |days_diff| > FUZZY_MATCH_MAX_DAYS calendar days (GL before bank) → no-match
      - GL-after-bank: enforced via business-day scoring in score_date().
        Pairs beyond the business-day soft zone receive date_score = 0,
        which drives composite below FUZZY_MIN_SCORE and rejects them here.
      - composite < FUZZY_MIN_SCORE → no-match
    """
    hrd       = cfg.f('AMOUNT_HARD_FLAG_THRESHOLD')
    fuzzy_max = cfg.i('FUZZY_MATCH_MAX_DAYS')
    min_score = cfg.f('FUZZY_MIN_SCORE')

    # ── Independent hard gates ────────────────────────────────────
    if amount_diff > hrd:
        return None

    if days_diff <= 0 and abs(days_diff) > fuzzy_max:
        return None

    # GL-after-bank gate: no explicit calendar check here.
    # score_date() uses business days for the abnormal direction.
    # Pairs that exceed the business-day window score 0 on date →
    # composite drops below FUZZY_MIN_SCORE → rejected by gate below.

    if comp < min_score:
        return None

    # ── Classification ───────────────────────────────────────────
    if amount_flag == 'none' and date_flag == 'none':
        return 'complete'

    return 'fuzzy'


def _build_match_record(bank_row: pd.Series, gl_row: pd.Series,
                        pass_num: int, cfg: Config,
                        force_match: bool = False) -> Optional[dict]:
    """
    Scores a bank-GL pair and returns a match record dict,
    or None if the pair does not qualify.

    force_match=True is used by Pass 1 (unique exact amounts) where
    we match regardless of the classification outcome.
    """
    b_amt = float(bank_row.get('amount', 0.0) or 0.0)
    g_amt = float(gl_row.get('amount', 0.0) or 0.0)

    a_score, a_flag = score_amount(b_amt, g_amt, cfg)
    d_score, d_flag, days_diff = score_date(
        bank_row.get('transaction_date'),
        gl_row.get('transaction_date'),
        b_amt, cfg,
    )
    t_score = score_text(
        bank_row.get('description'), gl_row.get('description'),
        bank_row.get('transaction_reference'), gl_row.get('document_reference'),
        gl_row.get('document_number'),
    )
    comp = composite_score(a_score, d_score, t_score, cfg)
    a_diff = round(abs(b_amt - g_amt), 2)

    category = classify_match(a_diff, days_diff, a_flag, d_flag, comp, cfg)

    # Pass 1 unique-exact: always treat as fuzzy minimum if classification fails
    if force_match and category is None:
        category = 'fuzzy'

    if category is None:
        return None

    return {
        'bank_staging_id':   int(bank_row.get('staging_id', 0)),
        'gl_staging_id':     int(gl_row.get('staging_id', 0)),
        'is_batch_match':    False,
        'batch_gl_staging_ids': None,
        'batch_gl_row_count': None,
        'match_pass':        pass_num,
        'match_category':    category,
        'composite_score':   comp,
        'amount_score':      a_score,
        'date_score':        d_score,
        'text_score':        t_score,
        'bank_amount':       b_amt,
        'gl_amount':         g_amt,
        'amount_diff':       a_diff,
        'amount_flag':       a_flag,
        'bank_date':         bank_row.get('transaction_date'),
        'gl_date':           gl_row.get('transaction_date'),
        'days_diff':         days_diff,
        'date_flag':         d_flag,
        'bank_description':  str(bank_row.get('description') or ''),
        'gl_description':    str(gl_row.get('description') or ''),
        'bank_reference':    str(bank_row.get('transaction_reference') or ''),
        'gl_reference':      str(gl_row.get('document_reference') or ''),
        'gl_document_number': str(gl_row.get('document_number') or ''),
        'gl_tran_type':      str(gl_row.get('tran_type') or ''),
        # Display helpers
        'bank_row_number':   int(bank_row.get('row_number', 0)),
        'gl_row_number':     int(gl_row.get('row_number', 0)),
    }


# ============================================================
# SECTION 7 — FILE LOADING & VALIDATION
# ============================================================

# Required columns after internal renaming
_BANK_REQUIRED = {'amount', 'transaction_date'}
# GL required: amount OR (debit_amount OR credit_amount) is checked at load time
_GL_REQUIRED   = {'transaction_date'}

# Canonical column name mappings (source name → internal name)
_BANK_COL_MAP = {
    'amount':                   'amount',
    'ccy':                      'currency',
    'account name':             'account_name',
    'account number':           'account_number',
    'credit or debit':          'debit_credit',
    'debit or credit':          'debit_credit',
    'date':                     'transaction_date',
    'transaction description':  'description',
    'description':              'description',
    'transaction reference':    'transaction_reference',
    'reference':                'transaction_reference',
    'transaction detail':       'transaction_detail',
    'bank reference':           'bank_reference',
}

_GL_COL_MAP = {
    # ── Date ─────────────────────────────────────────────────
    'date':                     'transaction_date',
    'trans date':               'transaction_date',
    'transaction date':         'transaction_date',
    # ── Transaction type ─────────────────────────────────────
    'tran type':                'tran_type',
    'transaction type':         'tran_type',
    'type':                     'tran_type',
    # ── Document number ──────────────────────────────────────
    'document number':          'document_number',
    'doc number':               'document_number',
    'number':                   'document_number',
    # ── Document reference ───────────────────────────────────
    'document reference':       'document_reference',
    'doc reference':            'document_reference',
    'reference':                'document_reference',
    # ── Description ──────────────────────────────────────────
    'description':              'description',
    # ── Account ──────────────────────────────────────────────
    'account':                  'account',
    'sub-account':              'sub_account',
    'sub account':              'sub_account',
    # ── Amount: single-column format ─────────────────────────
    'amount':                   'amount',
    # ── Amount: split DEBITS / CREDITS format (real client GL)
    # Both are mapped; load_gl_file() reconciles them into a
    # single signed 'amount' field and derives debit_credit.
    'debits':                   'debit_amount',
    'debit':                    'debit_amount',
    'credits':                  'credit_amount',
    'credit':                   'credit_amount',
    # ── D/C indicator ────────────────────────────────────────
    'debit or credit':          'debit_credit',
    'credit or debit':          'debit_credit',
    'd/c':                      'debit_credit',
}


def _s(val: Any) -> Optional[str]:
    """
    Safe string conversion: returns None for NaN, None, empty, or null-like values.
    Prevents 'nan' strings from being stored in the database when pandas reads
    empty cells from Excel files without keep_default_na=False.
    """
    if val is None:
        return None
    if isinstance(val, float) and math.isnan(val):
        return None
    s = str(val).strip()
    return None if s.lower() in ('nan', 'none', 'nat', 'null', '') else s


def _sanitize_for_json(d: dict) -> dict:
    """
    Recursively replaces float NaN and non-finite values with None in a dict so
    that json.dumps() (called by psycopg2's Json()) produces valid JSON.
    PostgreSQL rejects the bare token NaN that Python's json module emits for
    float('nan'), so this must be applied to raw_data before insert.
    """
    out = {}
    for k, v in d.items():
        if isinstance(v, float) and (math.isnan(v) or math.isinf(v)):
            out[k] = None
        elif isinstance(v, dict):
            out[k] = _sanitize_for_json(v)
        else:
            out[k] = v
    return out


def _normalise_dc(val: Any) -> Optional[str]:
    """Normalises debit/credit value to single char 'D' or 'C'."""
    if val is None:
        return None
    s = str(val).strip().upper()
    if s in ('D', 'DEBIT', 'DR'):
        return 'D'
    if s in ('C', 'CREDIT', 'CR'):
        return 'C'
    return None


def load_bank_file(filepath: str) -> Tuple[List[dict], List[str]]:
    """
    Loads a bank statement CSV and returns (rows, errors).
    Each row is a dict with internal field names.
    Rows that fail parsing are marked invalid and still returned for staging.
    """
    df = pd.read_csv(filepath, dtype=str, keep_default_na=False)
    df.columns = [c.strip() for c in df.columns]

    # Map columns case-insensitively
    col_map = {c: _BANK_COL_MAP[c.lower()]
               for c in df.columns if c.lower() in _BANK_COL_MAP}
    df = df.rename(columns=col_map)

    # Validate required columns
    missing = _BANK_REQUIRED - set(df.columns)
    if missing:
        raise ValueError(f"Bank file missing required columns: {missing}")

    rows   = []
    errors = []
    for i, raw in enumerate(df.to_dict(orient='records'), 1):
        row = {'row_number': i, 'raw_data': _sanitize_for_json(raw),
               'validation_status': 'valid', 'validation_notes': None,
               'currency': 'USD'}
        notes = []

        # ── Amount ───────────────────────────────────────────────────────────
        amt_raw = str(raw.get('amount', '') or '').replace(',', '').strip()
        if amt_raw and amt_raw.lower() not in ('nan', 'none', ''):
            try:
                row['amount'] = float(amt_raw)
            except (ValueError, TypeError):
                row['amount'] = None
                notes.append(
                    f"Column 'AMOUNT' contains a non-numeric value ({amt_raw!r}) — "
                    "check for currency symbols ($), commas, or text in that cell"
                )
        else:
            row['amount'] = None
            notes.append(
                "Column 'AMOUNT' is empty or missing — "
                "every bank transaction must have a dollar amount; "
                "verify the bank statement CSV export is complete"
            )

        # ── Transaction date ─────────────────────────────────────────────────
        raw_date_val = raw.get('transaction_date') or raw.get('date')
        row['transaction_date'] = parse_date_flexible(raw_date_val)
        if row['transaction_date'] is None:
            if raw_date_val and str(raw_date_val).strip() not in ('', 'nan', 'None'):
                notes.append(
                    f"Column 'DATE' value ({str(raw_date_val).strip()!r}) could not be "
                    "parsed as a valid date — the bank statement uses MDDYYYY format "
                    "(e.g. 3312026 = March 31 2026); check for extra characters or "
                    "non-date text in that cell"
                )
            else:
                notes.append(
                    "Column 'DATE' is empty or missing — "
                    "a transaction date is required for matching; "
                    "verify the bank statement CSV was exported with the date column included"
                )

        # ── Mark invalid if critical field is absent ─────────────────────────
        if row['amount'] is None or row['transaction_date'] is None:
            row['validation_status'] = 'invalid'
            row['validation_notes']  = '; '.join(notes)
            errors.append(f"Bank Row {i}: {row['validation_notes']}")

        row['description']            = _s(raw.get('description'))
        row['transaction_reference']  = _s(raw.get('transaction_reference'))
        row['transaction_detail']     = _s(raw.get('transaction_detail'))
        row['bank_reference']         = _s(raw.get('bank_reference'))
        row['account_name']           = _s(raw.get('account_name'))
        row['account_number']         = _s(raw.get('account_number'))
        row['debit_credit']           = _normalise_dc(raw.get('debit_credit'))
        row['currency']               = str(raw.get('currency', 'USD') or 'USD').strip() or 'USD'

        # ── Sign normalisation ────────────────────────────────────────────────
        # Bank statements commonly use a single signed AMOUNT column
        # (positive = deposit/credit-to-account, negative = withdrawal/debit-to-account).
        # When the file has no explicit DEBIT_CREDIT column, derive direction
        # from the sign and store the absolute value so the matching engine
        # compares apples-to-apples with the GL's always-positive amounts.
        if row['debit_credit'] is None and row.get('amount') is not None:
            if row['amount'] < 0:
                row['amount']       = abs(row['amount'])
                row['debit_credit'] = 'C'   # outgoing from bank = GL credit
            elif row['amount'] > 0:
                row['debit_credit'] = 'D'   # incoming to bank = GL debit

        rows.append(row)
    return rows, errors


def _strip_col_annotation(name: str) -> str:
    """
    Normalises an Excel column header to a plain lowercase string.
    Removes newlines, parenthetical annotations, and Unicode markers so that
    headers like 'Document Reference\n(★ Required for matching)' reduce to
    'document reference' for reliable lookup in the column maps.
    """
    import re
    # Everything from the first newline, '(', '★', '✓', or '*' onwards is annotation
    cleaned = re.sub(r'[\n\r\(★✓\*].*', '', str(name), flags=re.DOTALL)
    return cleaned.strip().lower()


def _read_gl_dataframe(filepath: str) -> pd.DataFrame:
    """
    Reads a GL file (CSV or XLSX) into a DataFrame.

    Header detection handles two patterns:
      • Standard single-header row: must contain 'date' AND ('amount' OR 'debits'
        OR 'credits').  This covers the standardised Excel template and plain CSVs.
      • Split two-row header (real client GL export): the system exports a row of
        abbreviated titles (TRANS, TRAN, DOCUMENT …) followed by a row of full
        column names (DATE, TYPE, NUMBER, REFERENCE, DESCRIPTION, ACCOUNT, DEBITS,
        CREDITS).  The second row is detected as the real header because it
        contains 'date' and an amount-related keyword.

    For Excel files, all data is read as strings first (header=None,
    dtype=str, keep_default_na=False) so that:
      • Empty cells arrive as '' rather than float NaN.
      • Numbers stored as text are never silently retyped.
    """
    ext = os.path.splitext(filepath)[1].lower()

    # Keywords that signal an amount column in whichever format the GL uses
    _AMOUNT_KEYWORDS = {'amount', 'debits', 'credits', 'debit', 'credit'}
    _DATE_KEYWORDS   = {'date', 'trans date', 'transaction date'}

    if ext in ('.xlsx', '.xls'):
        raw = pd.read_excel(filepath, header=None, dtype=str, keep_default_na=False)
        header_row = 0
        for idx, row in raw.iterrows():
            cells = [_strip_col_annotation(v) for v in row
                     if str(v).strip() not in ('', 'nan')]
            has_date   = any(c in _DATE_KEYWORDS   for c in cells)
            has_amount = any(c in _AMOUNT_KEYWORDS for c in cells)
            if has_date and has_amount:
                header_row = idx
                break
        df = pd.read_excel(filepath, header=header_row, dtype=str,
                           keep_default_na=False)
    else:
        df = pd.read_csv(filepath, dtype=str, keep_default_na=False)

    return df


# Keywords in the first non-empty cell of a row that mark it as a summary /
# metadata row that must be skipped before matching (e.g. "BEGINNING BALANCE:
# Cash USBank Concentration" or "ENDING BALANCE", "TOTAL", "NET CHANGE").
_GL_SKIP_KEYWORDS = (
    'beginning balance', 'ending balance', 'total', 'net change',
    'net activity', 'subtotal', 'grand total',
)


def load_gl_file(filepath: str) -> Tuple[List[dict], List[str]]:
    """
    Loads a GL extract (CSV or XLSX) and returns (rows, errors).

    Supports two GL amount formats:
      1. Single 'AMOUNT' column  — used by the standardised Excel template.
      2. Split 'DEBITS' / 'CREDITS' columns — used by the real client GL export.
         DEBITS (positive) → debit_credit = 'D'.
         CREDITS (negative stored by client system) → debit_credit = 'C'.
         In both cases the engine stores abs(value) as the matchable amount.

    Metadata rows (BEGINNING BALANCE, ENDING BALANCE, TOTAL, etc.) are
    detected and silently skipped before row-level processing begins.

    All validation warnings identify the specific column and the exact cell
    value that caused the problem so the accountant knows precisely where to
    look in the source file.
    """
    df = _read_gl_dataframe(filepath)

    # ── 1. Normalise column names ────────────────────────────────────────────
    df.columns = [_strip_col_annotation(c) if _strip_col_annotation(c) else f'_col_{i}'
                  for i, c in enumerate(df.columns)]

    # ── 2. Drop completely blank rows (section-break spacers) ────────────────
    df = df.dropna(how='all').reset_index(drop=True)
    df = df[df.apply(lambda r: any(str(v).strip() not in ('', 'nan') for v in r),
                     axis=1)].reset_index(drop=True)

    # ── 3. Map recognised column names to internal names ────────────────────
    col_map = {c: _GL_COL_MAP[c] for c in df.columns if c in _GL_COL_MAP}
    df = df.rename(columns=col_map)

    # ── 4. Check required columns after mapping ──────────────────────────────
    missing = _GL_REQUIRED - set(df.columns)
    if missing:
        raise ValueError(
            f"GL file is missing required column(s): {missing}. "
            f"Expected a column that maps to: {', '.join(sorted(missing))}. "
            f"Columns found after mapping: {list(df.columns)}"
        )

    # ── 5. Detect amount-column format (single vs split) ─────────────────────
    has_single_amount = 'amount' in df.columns
    has_debit_col     = 'debit_amount'  in df.columns
    has_credit_col    = 'credit_amount' in df.columns
    has_split_amount  = has_debit_col or has_credit_col

    if not has_single_amount and not has_split_amount:
        raise ValueError(
            "GL file has no recognisable amount column. "
            "Expected one of: 'AMOUNT', 'DEBITS', 'CREDITS'. "
            f"Columns found: {list(df.columns)}"
        )

    rows   = []
    errors = []

    for i, raw in enumerate(df.to_dict(orient='records'), 1):

        # ── 5a. Skip metadata / summary rows ────────────────────────────────
        # These rows (BEGINNING BALANCE, ENDING BALANCE, TOTAL, etc.) are
        # produced by GL export systems as visual dividers and must not be
        # treated as real transactions.
        first_val = str(list(raw.values())[0] if raw else '').strip().lower()
        if any(kw in first_val for kw in _GL_SKIP_KEYWORDS):
            log.debug('GL row %d skipped — metadata row: %r', i, first_val[:80])
            continue

        row = {'row_number': i, 'raw_data': _sanitize_for_json(raw),
               'validation_status': 'valid', 'validation_notes': None}
        notes = []

        # ── 5b. Parse amount ─────────────────────────────────────────────────
        if has_split_amount:
            # ── DEBITS / CREDITS format (real client GL export) ──────────────
            # The client system stores debits as positive numbers in the DEBITS
            # column and credits as negative numbers in the CREDITS column.
            # We always store abs(value) for matching; debit_credit is derived
            # from which column held the value.
            d_raw = str(raw.get('debit_amount',  '') or '').replace(',', '').strip()
            c_raw = str(raw.get('credit_amount', '') or '').replace(',', '').strip()

            d_valid = d_raw and d_raw.lower() not in ('nan', 'none', '')
            c_valid = c_raw and c_raw.lower() not in ('nan', 'none', '')

            if d_valid:
                try:
                    row['amount']       = abs(float(d_raw))
                    row['debit_credit'] = 'D'
                except (ValueError, TypeError):
                    row['amount'] = None
                    notes.append(
                        f"Column 'DEBITS' contains a non-numeric value ({d_raw!r}) — "
                        "check for text, currency symbols, or formatting issues in that cell"
                    )
            elif c_valid:
                try:
                    row['amount']       = abs(float(c_raw))
                    row['debit_credit'] = 'C'
                except (ValueError, TypeError):
                    row['amount'] = None
                    notes.append(
                        f"Column 'CREDITS' contains a non-numeric value ({c_raw!r}) — "
                        "check for text, currency symbols, or formatting issues in that cell"
                    )
            else:
                # Both DEBITS and CREDITS are empty for this row
                row['amount'] = None
                notes.append(
                    "Columns 'DEBITS' and 'CREDITS' are both empty — "
                    "this row has no matchable amount; verify the GL export "
                    "is complete and the row is not a header or summary line"
                )
        else:
            # ── Single AMOUNT column format ───────────────────────────────────
            amt_raw = str(raw.get('amount', '') or '').replace(',', '').strip()
            if amt_raw and amt_raw.lower() not in ('nan', 'none', ''):
                try:
                    row['amount'] = abs(float(amt_raw))
                except (ValueError, TypeError):
                    row['amount'] = None
                    notes.append(
                        f"Column 'AMOUNT' contains a non-numeric value ({amt_raw!r}) — "
                        "check for currency symbols ($, £), commas, text labels, "
                        "or accidental spaces in that cell"
                    )
            else:
                row['amount'] = None
                notes.append(
                    "Column 'AMOUNT' is empty or missing for this row — "
                    "verify the GL export includes amount data and that no "
                    "rows were accidentally left blank"
                )

        # ── 5c. Parse transaction date ────────────────────────────────────────
        raw_date_val = raw.get('transaction_date') or raw.get('date')
        row['transaction_date'] = parse_date_flexible(raw_date_val)
        if row['transaction_date'] is None:
            if raw_date_val and str(raw_date_val).strip() not in ('', 'nan', 'None'):
                notes.append(
                    f"Column 'DATE' value ({str(raw_date_val).strip()!r}) could not be "
                    "parsed as a valid date — accepted formats include "
                    "YYYY-MM-DD, MM/DD/YYYY, M/D/YYYY, and MDDYYYY; "
                    "check for typos or non-date text in that cell"
                )
            else:
                notes.append(
                    "Column 'DATE' is empty or missing — "
                    "a transaction date is required for matching; "
                    "verify the GL export includes a date for every row"
                )

        # ── 5d. Mark row invalid if either critical field is absent ──────────
        if row['amount'] is None or row['transaction_date'] is None:
            row['validation_status'] = 'invalid'
            row['validation_notes']  = '; '.join(notes)
            errors.append(f"GL Row {i}: {row['validation_notes']}")

        # ── 5e. Optional informational fields ────────────────────────────────
        # These do not cause row invalidation if missing; they reduce text-score
        # accuracy but the engine applies a neutral score (75) in that case.
        row['tran_type']          = _s(raw.get('tran_type'))
        row['document_number']    = _s(raw.get('document_number'))
        row['document_reference'] = _s(raw.get('document_reference'))
        row['description']        = _s(raw.get('description'))
        row['account']            = _s(raw.get('account'))
        row['sub_account']        = _s(raw.get('sub_account'))

        # For split-format files the debit_credit was already set above.
        # For single-amount files respect any explicit D/C indicator present.
        if not has_split_amount:
            row['debit_credit'] = _normalise_dc(raw.get('debit_credit'))

        # ── 5f. Warn on missing optional matching fields (non-fatal) ─────────
        if row['validation_status'] == 'valid':
            if not row.get('document_reference') and not row.get('document_number'):
                log.debug(
                    "GL Row %d: both 'DOCUMENT REFERENCE' and 'DOCUMENT NUMBER' are "
                    "empty — text scoring will rely on description only; matching "
                    "accuracy may be reduced for this row", i
                )

        rows.append(row)

    return rows, errors


def _to_df(rows: List[dict]) -> pd.DataFrame:
    """Converts a list of row dicts to a DataFrame, dropping invalid rows."""
    valid = [r for r in rows if r['validation_status'] == 'valid']
    if not valid:
        return pd.DataFrame()
    df = pd.DataFrame(valid)
    df['amount'] = pd.to_numeric(df['amount'], errors='coerce')
    return df.dropna(subset=['amount']).reset_index(drop=True)


# ============================================================
# SECTION 8 — MATCHING ENGINE
# ============================================================

def _remaining(df: pd.DataFrame, matched: set) -> pd.DataFrame:
    return df[~df['staging_id'].isin(matched)].copy()


# ── Pass 1: Unique exact amount ──────────────────────────────

def run_pass1_unique_exact(bank_df, gl_df, matched_bank, matched_gl, cfg):
    """
    Matches transactions where the dollar amount appears exactly once
    in each file. These are matched unconditionally — a unique exact
    amount is near-certain evidence of the same transaction.
    Category is still determined by scoring (complete or fuzzy).
    """
    b_rem = _remaining(bank_df, matched_bank)
    g_rem = _remaining(gl_df, matched_gl)

    bank_counts = b_rem['amount'].value_counts()
    gl_counts   = g_rem['amount'].value_counts()

    unique_bank = set(bank_counts[bank_counts == 1].index)
    unique_gl   = set(gl_counts[gl_counts == 1].index)
    unique_both = unique_bank & unique_gl

    results = []
    for amt in unique_both:
        bank_row = b_rem[b_rem['amount'] == amt].iloc[0]
        gl_row   = g_rem[g_rem['amount'] == amt].iloc[0]

        rec = _build_match_record(bank_row, gl_row, 1, cfg, force_match=True)
        if rec:
            results.append(rec)
            matched_bank.add(bank_row['staging_id'])
            matched_gl.add(gl_row['staging_id'])

    log.info('Pass 1 (unique exact): %d matches', len(results))
    return results


# ── Pass 2: Duplicate exact amount — disambiguation ──────────

def run_pass2_duplicate_exact(bank_df, gl_df, matched_bank, matched_gl, cfg):
    """
    Handles exact-amount duplicates. Builds a score matrix for each
    duplicate-amount group and uses the Hungarian algorithm to find
    the globally optimal date+text disambiguation.
    """
    b_rem = _remaining(bank_df, matched_bank)
    g_rem = _remaining(gl_df, matched_gl)

    common_amts = set(b_rem['amount'].values) & set(g_rem['amount'].values)
    results = []

    for amt in common_amts:
        b_grp = b_rem[b_rem['amount'] == amt]
        g_grp = g_rem[g_rem['amount'] == amt]

        if b_grp.empty or g_grp.empty:
            continue

        N, M = len(b_grp), len(g_grp)
        score_mat = np.zeros((N, M))

        b_list = list(b_grp.iterrows())
        g_list = list(g_grp.iterrows())

        for i, (_, br) in enumerate(b_list):
            for j, (_, gr) in enumerate(g_list):
                a_s, _ = score_amount(float(br['amount']), float(gr['amount']), cfg)
                d_s, _, _ = score_date(br.get('transaction_date'),
                                        gr.get('transaction_date'),
                                        float(br['amount']), cfg)
                t_s = score_text(br.get('description'), gr.get('description'),
                                  br.get('transaction_reference'),
                                  gr.get('document_reference'),
                                  gr.get('document_number'))
                score_mat[i, j] = composite_score(a_s, d_s, t_s, cfg)

        row_ind, col_ind = linear_sum_assignment(-score_mat)

        # Detect ambiguous groups — compare the total score of the optimal assignment
        # against the total score of the next-best assignment (all other permutations).
        # Using matrix range (max - min) is unreliable when text weight is low (5%):
        # even a clear reference number match only shifts scores ~0.25 points, which
        # would always fall below a 5.0 threshold and incorrectly flag every duplicate
        # group as ambiguous.  Instead we compute the optimal total vs the best
        # alternative total — a meaningful gap means the assignment is well-supported.
        optimal_total = sum(score_mat[r, c] for r, c in zip(row_ind, col_ind))
        best_alt_total = 0.0
        if N > 1 and M > 1:
            for perm in itertools.permutations(range(M), N):
                if tuple(perm[r] for r in row_ind) == tuple(col_ind):
                    continue
                alt_total = sum(
                    score_mat[r, perm[r]]
                    for r in range(N)
                    if perm[r] < M
                )
                if alt_total > best_alt_total:
                    best_alt_total = alt_total
        # If the gap between optimal and best alternative is < 2.0 points, the
        # assignment is genuinely uncertain and should be flagged for review.
        ambiguous = N > 1 and M > 1 and (optimal_total - best_alt_total) < 2.0

        for r, c in zip(row_ind, col_ind):
            _, br = b_list[r]
            _, gr = g_list[c]
            rec = _build_match_record(br, gr, 2, cfg)
            if rec:
                if ambiguous:
                    rec['gl_description'] = (
                        '⚠ IDENTIFIED DUPLICATE: INVESTIGATE TO CONFIRM. '
                        + str(rec.get('gl_description', ''))
                    )
                    # Only downgrade to fuzzy if the match did not independently
                    # earn COMPLETE status (exact amount + date within window).
                    # If the outcome IS complete, preserve that classification —
                    # the duplicate note already signals the accountant to verify
                    # the specific bank-to-GL assignment.
                    if rec.get('match_category') != 'complete':
                        rec['match_category'] = 'fuzzy'
                results.append(rec)
                matched_bank.add(br['staging_id'])
                matched_gl.add(gr['staging_id'])

    log.info('Pass 2 (duplicate exact): %d matches', len(results))
    return results


# ── Pass 3: Batch / aggregation ──────────────────────────────

def run_pass3_batch(bank_df, gl_df, matched_bank, matched_gl, cfg):
    """
    Finds groups of GL entries whose amounts sum to a single bank entry.

    Strategy 1 (fast): Group GL entries by document_reference.
                       If a group's total matches a bank entry, match them.
    Strategy 2 (search): For bank entries still unmatched, search for
                         GL combinations within date window that sum to
                         the bank amount (up to BATCH_MAX_GL_ENTRIES).
    """
    b_rem = _remaining(bank_df, matched_bank)
    g_rem = _remaining(gl_df, matched_gl)

    max_entries = cfg.i('BATCH_MAX_GL_ENTRIES')
    fuzzy_max   = cfg.i('FUZZY_MATCH_MAX_DAYS')
    rnd_thresh  = cfg.f('AMOUNT_ROUNDING_THRESHOLD')

    results       = []
    batch_matched_bank = set()
    batch_matched_gl   = set()

    # ── Strategy 1: reference-based grouping ─────────────────────
    if 'document_reference' in g_rem.columns:
        ref_col = g_rem['document_reference'].fillna('')
        grouped = g_rem[ref_col != ''].groupby(ref_col)

        for ref, gl_grp in grouped:
            if len(gl_grp) < 2:
                continue

            grp_sum  = float(gl_grp['amount'].sum())
            grp_ids  = list(gl_grp['staging_id'])
            grp_dates = gl_grp['transaction_date'].dropna()
            grp_min_date = grp_dates.min() if not grp_dates.empty else None
            grp_max_date = grp_dates.max() if not grp_dates.empty else None

            for bi, bank_row in b_rem[~b_rem['staging_id'].isin(batch_matched_bank)].iterrows():
                if abs(float(bank_row['amount']) - grp_sum) > rnd_thresh:
                    continue

                # Reference similarity check
                b_ref = str(bank_row.get('transaction_reference') or '').strip()
                ref_sim = fuzz.partial_ratio(b_ref, ref) if b_ref else 40

                # Date window check (use GL group date range)
                b_date = bank_row.get('transaction_date')
                if b_date and grp_min_date:
                    earliest_days = abs((grp_min_date - b_date).days)
                    if earliest_days > fuzzy_max:
                        continue

                # Score the batch match
                a_score = 100.0 if abs(float(bank_row['amount']) - grp_sum) < rnd_thresh else 95.0
                a_flag  = 'none' if a_score == 100.0 else 'rounding'

                # Use the earliest GL date for date scoring
                rep_gl_date = grp_min_date
                d_score, d_flag, days_diff = score_date(
                    b_date, rep_gl_date, float(bank_row['amount']), cfg
                )
                t_score  = min(100.0, float(ref_sim))
                comp     = composite_score(a_score, d_score, t_score, cfg)
                a_diff   = abs(float(bank_row['amount']) - grp_sum)
                category = classify_match(a_diff, days_diff, a_flag, d_flag, comp, cfg)

                if category:
                    # Build representative GL row from first member of group
                    rep_gl = gl_grp.iloc[0]
                    rec = {
                        'bank_staging_id':      int(bank_row['staging_id']),
                        'gl_staging_id':        int(rep_gl['staging_id']),
                        'is_batch_match':       True,
                        'batch_gl_staging_ids': grp_ids,
                        'batch_gl_row_count':   len(gl_grp),
                        'match_pass':           3,
                        'match_category':       category,
                        'composite_score':      comp,
                        'amount_score':         a_score,
                        'date_score':           d_score,
                        'text_score':           t_score,
                        'bank_amount':          float(bank_row['amount']),
                        'gl_amount':            round(grp_sum, 2),
                        'amount_diff':          round(a_diff, 2),
                        'amount_flag':          a_flag,
                        'bank_date':            b_date,
                        'gl_date':              rep_gl_date,
                        'days_diff':            days_diff,
                        'date_flag':            d_flag,
                        'bank_description':     str(bank_row.get('description') or ''),
                        'gl_description':       f"[{len(gl_grp)} GL entries] " + str(rep_gl.get('description') or ''),
                        'bank_reference':       str(bank_row.get('transaction_reference') or ''),
                        'gl_reference':         str(ref),
                        'gl_document_number':   str(rep_gl.get('document_number') or ''),
                        'gl_tran_type':         str(rep_gl.get('tran_type') or ''),
                        # Carry individual GL rows for output grouping
                        '_batch_gl_rows':       gl_grp.to_dict(orient='records'),
                        'bank_row_number':      int(bank_row.get('row_number', 0)),
                    }
                    results.append(rec)
                    batch_matched_bank.add(bank_row['staging_id'])
                    batch_matched_gl.update(grp_ids)
                    break  # bank row matched — move on

    matched_bank.update(batch_matched_bank)
    matched_gl.update(batch_matched_gl)

    # ── Strategy 2: sum-search for remaining ─────────────────────
    b_rem2 = _remaining(bank_df, matched_bank)
    g_rem2 = _remaining(gl_df, matched_gl)

    s2_bank = set()
    s2_gl   = set()

    # Maximum number of valid combinations to evaluate per bank row before
    # committing to the best one found so far. Higher = more accurate but slower.
    _S2_MAX_VALID_COMBOS = 30
    _s2_span_limit = cfg.i('BATCH_MAX_DATE_SPAN_DAYS')

    for bi, bank_row in b_rem2.iterrows():
        b_amt  = float(bank_row['amount'])
        b_date = bank_row.get('transaction_date')

        # FIX 1: exclude GL entries already claimed by earlier bank rows in this
        # strategy pass — prevents the same GL row from being double-booked into
        # two different batch matches.
        available_gl = g_rem2[~g_rem2['staging_id'].isin(s2_gl)]

        # Filter GL candidates: within date window, amount <= bank amount
        if b_date:
            candidates = available_gl[
                available_gl['transaction_date'].apply(
                    lambda d: d is not None and abs((d - b_date).days) <= fuzzy_max
                )
            ]
        else:
            candidates = available_gl.copy()

        candidates = candidates[candidates['amount'].apply(
            lambda a: 0 < float(a) <= b_amt + rnd_thresh
        )]

        if len(candidates) < 2:
            continue

        # FIX 2: sort candidates by date proximity to the bank date so that
        # combinations of closely-dated GL entries are explored before
        # widely-spread ones. This is the primary driver of combo quality.
        if b_date:
            candidates = candidates.copy()
            candidates['_abs_days'] = candidates['transaction_date'].apply(
                lambda d: abs((d - b_date).days) if d is not None else 999
            )
            candidates = candidates.sort_values('_abs_days').drop(columns=['_abs_days'])

        # Limit candidate pool size for performance
        candidates = candidates.head(max_entries * 3)

        # FIX 3: evaluate ALL valid combinations up to _S2_MAX_VALID_COMBOS and
        # pick the one with the highest composite score, rather than blindly
        # accepting the first combination that happens to sum correctly.
        best_rec   = None
        best_comp  = -1.0
        valid_found = 0

        for size in range(2, min(max_entries + 1, len(candidates) + 1)):
            if best_comp >= 100.0:   # perfect score — no need to keep searching
                break
            if valid_found >= _S2_MAX_VALID_COMBOS:
                break
            for combo in itertools.combinations(candidates.itertuples(index=False), size):
                combo_sum = sum(float(r.amount) for r in combo)
                if abs(combo_sum - b_amt) <= rnd_thresh:
                    # ── Date-span guard: reject combinations where GL entries
                    # are spread across too many calendar days.  Prevents
                    # coincidental sums across unrelated transactions from
                    # being accepted as a legitimate batch.
                    combo_dates_raw = [r.transaction_date for r in combo
                                       if r.transaction_date is not None]
                    if len(combo_dates_raw) >= 2:
                        span = (max(combo_dates_raw) - min(combo_dates_raw)).days
                        if span > _s2_span_limit:
                            continue   # spread too wide — skip this combination

                    valid_found += 1

                    combo_ids   = [int(r.staging_id) for r in combo]
                    combo_dates = combo_dates_raw
                    rep_date    = min(combo_dates) if combo_dates else None
                    a_diff      = abs(b_amt - combo_sum)
                    a_score     = 100.0 if a_diff < rnd_thresh else 97.0
                    a_flag      = 'none' if a_score == 100.0 else 'rounding'
                    d_score, d_flag, days_diff = score_date(b_date, rep_date, b_amt, cfg)

                    desc_parts = [str(r.description or '') for r in combo if r.description]
                    t_score    = score_text(
                        bank_row.get('description'), ' | '.join(desc_parts),
                        bank_row.get('transaction_reference'), None, None,
                    )
                    comp     = composite_score(a_score, d_score, t_score, cfg)
                    category = classify_match(a_diff, days_diff, a_flag, d_flag, comp, cfg)

                    if category and comp > best_comp:
                        best_comp = comp
                        rep = combo[0]
                        best_rec = {
                            'bank_staging_id':      int(bank_row['staging_id']),
                            'gl_staging_id':        int(rep.staging_id),
                            'is_batch_match':       True,
                            'batch_gl_staging_ids': combo_ids,
                            'batch_gl_row_count':   size,
                            'match_pass':           3,
                            'match_category':       category,
                            'composite_score':      comp,
                            'amount_score':         a_score,
                            'date_score':           d_score,
                            'text_score':           t_score,
                            'bank_amount':          b_amt,
                            'gl_amount':            round(combo_sum, 2),
                            'amount_diff':          round(a_diff, 2),
                            'amount_flag':          a_flag,
                            'bank_date':            b_date,
                            'gl_date':              rep_date,
                            'days_diff':            days_diff,
                            'date_flag':            d_flag,
                            'bank_description':     str(bank_row.get('description') or ''),
                            'gl_description':       f"[{size} GL entries] " + ' | '.join(desc_parts[:2]),
                            'bank_reference':       str(bank_row.get('transaction_reference') or ''),
                            'gl_reference':         '',
                            'gl_document_number':   str(getattr(rep, 'document_number', '') or ''),
                            'gl_tran_type':         str(getattr(rep, 'tran_type', '') or ''),
                            '_batch_gl_rows':       [r._asdict() for r in combo],
                            'bank_row_number':      int(bank_row.get('row_number', 0)),
                        }

                    if valid_found >= _S2_MAX_VALID_COMBOS:
                        break

        if best_rec:
            results.append(best_rec)
            s2_bank.add(bank_row['staging_id'])
            s2_gl.update(best_rec['batch_gl_staging_ids'])

    matched_bank.update(s2_bank)
    matched_gl.update(s2_gl)

    log.info('Pass 3 (batch aggregation): %d matches', len(results))
    return results


# ── Pass 4: Near-amount composite ────────────────────────────

def _build_score_matrix_composite(b_rem: pd.DataFrame,
                                   g_rem: pd.DataFrame,
                                   cfg: Config) -> np.ndarray:
    """Vectorised NxM composite score matrix (amount+date+text)."""
    N, M = len(b_rem), len(g_rem)
    mat = np.zeros((N, M))
    for i, (_, br) in enumerate(b_rem.iterrows()):
        for j, (_, gr) in enumerate(g_rem.iterrows()):
            a_s, _ = score_amount(float(br['amount']), float(gr['amount']), cfg)
            d_s, _, _ = score_date(br.get('transaction_date'),
                                    gr.get('transaction_date'),
                                    float(br['amount']), cfg)
            t_s = score_text(br.get('description'), gr.get('description'),
                              br.get('transaction_reference'),
                              gr.get('document_reference'),
                              gr.get('document_number'))
            mat[i, j] = composite_score(a_s, d_s, t_s, cfg)
    return mat


def run_pass4_near_amount(bank_df, gl_df, matched_bank, matched_gl, cfg):
    """
    Near-amount composite matching. Filters to pairs within the dollar
    tolerance window, then uses Hungarian algorithm for optimal assignment.
    """
    b_rem = _remaining(bank_df, matched_bank)
    g_rem = _remaining(gl_df, matched_gl)

    if b_rem.empty or g_rem.empty:
        return []

    hrd = cfg.f('AMOUNT_HARD_FLAG_THRESHOLD')

    # Filter: only consider GL rows where dollar diff <= hard threshold
    results = []
    processed_bank = set()
    processed_gl   = set()

    # Group by approximate amount for efficiency
    for _, br in b_rem.iterrows():
        b_amt = float(br['amount'])
        # Only GL rows within hard dollar threshold
        nearby_gl = g_rem[
            ~g_rem['staging_id'].isin(processed_gl) &
            g_rem['amount'].apply(lambda a: abs(float(a) - b_amt) <= hrd)
        ]
        if nearby_gl.empty:
            continue

        best_score = -1.0
        best_rec   = None
        best_gi    = None

        for _, gr in nearby_gl.iterrows():
            a_s, a_f = score_amount(b_amt, float(gr['amount']), cfg)
            d_s, d_f, dd = score_date(br.get('transaction_date'),
                                       gr.get('transaction_date'),
                                       b_amt, cfg)
            t_s  = score_text(br.get('description'), gr.get('description'),
                               br.get('transaction_reference'),
                               gr.get('document_reference'),
                               gr.get('document_number'))
            comp = composite_score(a_s, d_s, t_s, cfg)
            a_diff = abs(b_amt - float(gr['amount']))
            cat  = classify_match(a_diff, dd, a_f, d_f, comp, cfg)

            if cat and comp > best_score:
                best_score = comp
                best_gi    = gr['staging_id']
                best_rec   = {
                    'bank_staging_id':    int(br['staging_id']),
                    'gl_staging_id':      int(gr['staging_id']),
                    'is_batch_match':     False,
                    'batch_gl_staging_ids': None,
                    'batch_gl_row_count': None,
                    'match_pass':         4,
                    'match_category':     cat,
                    'composite_score':    comp,
                    'amount_score':       a_s,
                    'date_score':         d_s,
                    'text_score':         t_s,
                    'bank_amount':        b_amt,
                    'gl_amount':          float(gr['amount']),
                    'amount_diff':        round(a_diff, 2),
                    'amount_flag':        a_f,
                    'bank_date':          br.get('transaction_date'),
                    'gl_date':            gr.get('transaction_date'),
                    'days_diff':          dd,
                    'date_flag':          d_f,
                    'bank_description':   str(br.get('description') or ''),
                    'gl_description':     str(gr.get('description') or ''),
                    'bank_reference':     str(br.get('transaction_reference') or ''),
                    'gl_reference':       str(gr.get('document_reference') or ''),
                    'gl_document_number': str(gr.get('document_number') or ''),
                    'gl_tran_type':       str(gr.get('tran_type') or ''),
                    'bank_row_number':    int(br.get('row_number', 0)),
                    'gl_row_number':      int(gr.get('row_number', 0)),
                }

        if best_rec:
            results.append(best_rec)
            processed_bank.add(br['staging_id'])
            processed_gl.add(best_gi)

    matched_bank.update(processed_bank)
    matched_gl.update(processed_gl)
    log.info('Pass 4 (near-amount): %d matches', len(results))
    return results


# ── Pass 5: Full composite with Hungarian algorithm ──────────

def run_pass5_full_composite(bank_df, gl_df, matched_bank, matched_gl, cfg):
    """
    Full composite matching for all remaining unmatched transactions.
    Builds the complete NxM score matrix and finds the globally
    optimal one-to-one assignment via the Hungarian algorithm.
    """
    b_rem = _remaining(bank_df, matched_bank)
    g_rem = _remaining(gl_df, matched_gl)

    if b_rem.empty or g_rem.empty:
        return []

    score_mat = _build_score_matrix_composite(b_rem, g_rem, cfg)
    row_ind, col_ind = linear_sum_assignment(-score_mat)

    b_list = list(b_rem.iterrows())
    g_list = list(g_rem.iterrows())

    results = []
    for r, c in zip(row_ind, col_ind):
        _, br = b_list[r]
        _, gr = g_list[c]
        rec = _build_match_record(br, gr, 5, cfg)
        if rec:
            results.append(rec)
            matched_bank.add(br['staging_id'])
            matched_gl.add(gr['staging_id'])

    log.info('Pass 5 (full composite): %d matches', len(results))
    return results


# ── Collect unmatched ─────────────────────────────────────────

def collect_unmatched(bank_df, gl_df, matched_bank, matched_gl,
                      all_matches: List[dict]) -> List[dict]:
    """
    Collects all unmatched transactions into mismatch records.
    Provides a closest-candidate note for each unmatched row.
    """
    b_rem = _remaining(bank_df, matched_bank)
    g_rem = _remaining(gl_df, matched_gl)

    mismatches = []

    def _closest_note(row_amt, row_date, candidates: pd.DataFrame,
                      source_label: str) -> str:
        if candidates.empty:
            return 'No candidate found in the opposing file.'
        cand = candidates.copy()
        cand['_diff'] = cand['amount'].apply(lambda a: abs(float(a) - float(row_amt)))
        cand = cand.sort_values('_diff')
        best = cand.iloc[0]
        diff = abs(float(best['amount']) - float(row_amt))
        d_str = str(best.get('transaction_date') or 'unknown date')
        if row_date and best.get('transaction_date'):
            days = abs((best['transaction_date'] - row_date).days)
            date_note = f', {days} day(s) apart'
        else:
            date_note = ''
        return (f'Closest {source_label} candidate: '
                f'${best["amount"]:,.2f} on {d_str} - '
                f'${diff:,.2f} difference{date_note}')

    for _, row in b_rem.iterrows():
        note = _closest_note(row['amount'], row.get('transaction_date'),
                             g_rem, 'GL')
        mismatches.append({
            'source':           'bank',
            'staging_id':       int(row['staging_id']),
            'transaction_date': row.get('transaction_date'),
            'amount':           float(row['amount']),
            'description':      str(row.get('description') or ''),
            'reference':        str(row.get('transaction_reference') or ''),
            'document_number':  None,
            'tran_type':        None,
            'reason':           'No matching GL entry found.',
            'closest_candidate_detail': note,
        })

    for _, row in g_rem.iterrows():
        note = _closest_note(row['amount'], row.get('transaction_date'),
                             b_rem, 'Bank')
        mismatches.append({
            'source':           'gl',
            'staging_id':       int(row['staging_id']),
            'transaction_date': row.get('transaction_date'),
            'amount':           float(row['amount']),
            'description':      str(row.get('description') or ''),
            'reference':        str(row.get('document_reference') or ''),
            'document_number':  str(row.get('document_number') or ''),
            'tran_type':        str(row.get('tran_type') or ''),
            'reason':           'No matching bank entry found.',
            'closest_candidate_detail': note,
        })

    log.info('Unmatched: %d bank-only, %d GL-only',
             sum(1 for m in mismatches if m['source'] == 'bank'),
             sum(1 for m in mismatches if m['source'] == 'gl'))
    return mismatches


# ============================================================
# SECTION 9 — XLSX OUTPUT GENERATOR
# ============================================================

# Colour palette
_C = {
    'navy':       '1F3864',
    'gold':       'BF9000',
    'white':      'FFFFFF',
    'light_blue': 'DCE6F1',
    'green':      'E2EFDA',
    'yellow':     'FFF2CC',
    'red_light':  'FCE4D6',
    'orange':     'F4B942',
    'gray':       'D9D9D9',
    'batch_hdr':  'BDD7EE',
    'batch_row':  'DDEBF7',
    'complete':   'E2EFDA',
    'fuzzy':      'FFF2CC',
    'no_match':   'FCE4D6',
    'section_hdr':'2E75B6',
    # Group-band colors — used in the sub-header row above column names
    'bank_grp':   '2E75B6',   # medium blue  — BANK TRANSACTION band
    'gl_grp':     '548235',   # medium green — GL ENTRY band
    'score_grp':  '767171',   # warm gray    — SCORES & FLAGS band
}


def _sf(hex_c):
    return PatternFill('solid', start_color=hex_c, fgColor=hex_c)


def _brd():
    s = Side(style='thin', color='BFBFBF')
    return Border(left=s, right=s, top=s, bottom=s)


def _fnt(size=10, bold=False, color='000000', italic=False):
    return Font(name='Arial', size=size, bold=bold, color=color, italic=italic)


def _aln(h='left', v='center', wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)


def _write_summary_box(ws, bank_file: str, gl_file: str,
                        batch_id: str, summary: dict):
    """Writes the summary statistics block at the top of the sheet."""
    ws.sheet_view.showGridLines = False

    # Title
    ws.merge_cells('A1:J1')
    c = ws['A1']
    c.value     = 'BANK RECONCILIATION REPORT'
    c.font      = Font(name='Arial', size=16, bold=True, color=_C['white'])
    c.fill      = _sf(_C['navy'])
    c.alignment = _aln('center', 'center')
    ws.row_dimensions[1].height = 32

    # ── File info rows — compact, left half of sheet (cols A-J) ──
    ws.merge_cells('A2:F2')
    ws['A2'].value = f'Bank File:  {bank_file}'
    ws['A2'].font  = _fnt(10, bold=True)
    ws['A2'].fill  = _sf(_C['light_blue'])

    ws.merge_cells('G2:J2')
    ws['G2'].value = f'Run Date:  {datetime.utcnow().strftime("%Y-%m-%d %H:%M UTC")}'
    ws['G2'].font  = _fnt(9)
    ws['G2'].fill  = _sf(_C['light_blue'])

    ws.merge_cells('A3:F3')
    ws['A3'].value = f'GL File:  {gl_file}'
    ws['A3'].font  = _fnt(10, bold=True)
    ws['A3'].fill  = _sf(_C['light_blue'])

    ws.merge_cells('G3:J3')
    ws['G3'].value = f'Batch ID:  {batch_id}'
    ws['G3'].font  = _fnt(9, italic=True)
    ws['G3'].fill  = _sf(_C['light_blue'])

    # Blank separator
    ws.row_dimensions[4].height = 6

    # ── Row 5: Five stat tiles — 2 cols each (cols A–J) ──
    stats = [
        ('Bank Transactions',  summary['total_bank'],  1, 2,  _C['light_blue']),
        ('GL Transactions',    summary['total_gl'],    3, 4,  _C['light_blue']),
        ('Complete Matches',   summary['complete'],    5, 6,  _C['green']),
        ('Fuzzy Matches',      summary['fuzzy'],       7, 8,  _C['yellow']),
        ('No Matches',         summary['mismatches'],  9, 10, _C['red_light']),
    ]
    for label, val, sc, ec, fill in stats:
        ws.merge_cells(start_row=5, start_column=sc, end_row=5, end_column=ec)
        cell = ws.cell(row=5, column=sc)
        cell.value     = f'{label}\n{val}'
        cell.font      = Font(name='Arial', size=10, bold=True)
        cell.fill      = _sf(fill)
        cell.alignment = _aln('center', 'center', wrap=True)
        cell.border    = _brd()
    ws.row_dimensions[5].height = 32

    # ── Row 6: Three-tile rate bar ────────────────────────────────────────────
    total_txns    = summary['total_bank'] + summary['total_gl']
    matched       = summary.get('matched_txns',     (summary['complete'] + summary['fuzzy']) * 2)
    comp_matched  = summary.get('complete_matched', summary['complete'] * 2)
    rec_rate      = round((matched      / total_txns * 100), 1) if total_txns else 0.0
    complete_rate = round((comp_matched / total_txns * 100), 1) if total_txns else 0.0

    # Tile 1 (A6:D6) — Overall Rec. Rate
    ws.merge_cells('A6:D6')
    ws['A6'].value     = f'Rec. Rate  (Complete + Fuzzy)\n{rec_rate}%'
    ws['A6'].font      = Font(name='Arial', size=11, bold=True)
    ws['A6'].fill      = _sf(_C['green'])
    ws['A6'].alignment = _aln('center', 'center', wrap=True)
    ws['A6'].border    = _brd()

    # Tile 2 (E6:G6) — Complete Match Rate
    ws.merge_cells('E6:G6')
    ws['E6'].value     = f'Complete Match Rate\n{complete_rate}%'
    ws['E6'].font      = Font(name='Arial', size=11, bold=True)
    ws['E6'].fill      = _sf(_C['green'])
    ws['E6'].alignment = _aln('center', 'center', wrap=True)
    ws['E6'].border    = _brd()

    # Tile 3 (H6:J6) — Complete → Bank % / GL %
    n_complete        = summary.get('complete', 0)
    complete_matched  = summary.get('complete_matched', n_complete)
    # matched_gl_complete = total GL rows (not match records) covered by complete matches;
    # equals n_complete for plain 1:1 pairs, higher when batch matches are present.
    matched_gl_complete = complete_matched - n_complete
    total_bank_local  = summary.get('total_bank', 0)
    total_gl_local    = summary.get('total_gl', 0)
    bank_cov = round(n_complete           / total_bank_local * 100, 1) if total_bank_local else 0.0
    gl_cov   = round(matched_gl_complete  / total_gl_local   * 100, 1) if total_gl_local   else 0.0
    ws.merge_cells('H6:J6')
    ws['H6'].value     = f'Complete Matches\nBank: {bank_cov}%   |   GL: {gl_cov}%'
    ws['H6'].font      = Font(name='Arial', size=10, bold=True)
    ws['H6'].fill      = _sf('D6EAD3')   # slightly lighter green to distinguish
    ws['H6'].alignment = _aln('center', 'center', wrap=True)
    ws['H6'].border    = _brd()

    ws.row_dimensions[6].height = 32

    # ── Row 7: Debit / Credit period totals (2 cols each, cols A–J) ──
    bc = summary.get('bank_credits_total')
    bd = summary.get('bank_debits_total')
    gd = summary.get('gl_debits_total')
    gc = summary.get('gl_credits_total')

    if all(v is not None for v in (bc, bd, gd, gc)):
        # Four tiles spread evenly across cols 1-10: 2 + 3 + 3 + 2
        # "Credits (In)"  = positive bank statement amounts = D in GL (asset increase) = bd
        # "Debits (Out)"  = negative bank statement amounts = C in GL (asset decrease) = bc
        dc_tiles = [
            (1,  2,  'BANK Credits (In)',   bd, '2E75B6',   _C['white']),
            (3,  5,  'BANK Debits (Out)',   bc, '595959',   _C['white']),
            (6,  8,  'GL Debit Entries',    gd, '548235',   _C['white']),
            (9,  10, 'GL Credit Entries',   gc, _C['navy'], _C['white']),
        ]
        for start, end, label, val, fill, txt in dc_tiles:
            ws.merge_cells(start_row=7, start_column=start,
                           end_row=7, end_column=end)
            cell = ws.cell(row=7, column=start)
            cell.value     = f'{label}\n{("" if val >= 0 else "-")}${abs(val):,.2f}'
            cell.font      = Font(name='Arial', size=9, bold=True, color=txt)
            cell.fill      = _sf(fill)
            cell.alignment = _aln('center', 'center', wrap=True)
            cell.border    = _brd()
        ws.row_dimensions[7].height = 26

        ws.row_dimensions[8].height = 6
        ws.row_dimensions[9].height = 6
        return 10   # first data row

    # Fallback when totals not available
    ws.row_dimensions[7].height = 6
    ws.row_dimensions[8].height = 6
    return 9   # first data row


_MATCH_COLS = [
    ('Type',              12),
    ('Pass',               6),
    ('Bank Date',         12),
    ('Bank Amount',       14),
    ('Bank Description',  28),
    ('Bank Reference',    20),
    ('GL Date',           12),
    ('GL Amount',         14),
    ('GL Description',    28),
    ('GL Doc Reference',  20),
    ('GL Doc Number',     14),
    ('GL Tran Type',      12),
    ('$ Difference',      13),
    ('Days Diff  (neg = GL early,  pos = GL late)', 18),
    ('Amt Score',         10),
    ('Date Score',        10),
    ('Text Score',        10),
    ('Overall Score',     12),
    ('Amt Flag',          10),
    ('Date Flag',         10),
]

# Fuzzy section columns — $ Difference and Days Diff promoted to 2nd and 3rd
# so reviewers immediately see the variance without scrolling right.
_FUZZY_MATCH_COLS = [
    ('Type',              12),
    ('$ Difference',      13),
    ('Days Diff  (neg = GL early,  pos = GL late)', 18),
    ('Pass',               6),
    ('Bank Date',         12),
    ('Bank Amount',       14),
    ('Bank Description',  28),
    ('Bank Reference',    20),
    ('GL Date',           12),
    ('GL Amount',         14),
    ('GL Description',    28),
    ('GL Doc Reference',  20),
    ('GL Doc Number',     14),
    ('GL Tran Type',      12),
    ('Amt Score',         10),
    ('Date Score',        10),
    ('Text Score',        10),
    ('Overall Score',     12),
    ('Amt Flag',          10),
    ('Date Flag',         10),
    # Column 21 — plain-English investigation directive generated by
    # _investigation_note(), driven by if/else on amount_flag / date_flag.
    ('Investigate — Column(s) to Review', 130),
]

_MISMATCH_COLS = [
    ('Source',            10),
    ('Date',              12),
    ('Amount',            14),
    ('Description',       32),
    ('Reference / Doc Ref',22),
    ('Doc Number',        14),
    ('Tran Type',         12),
    ('Reason',            35),
    ('Closest Candidate', 55),
    # Column 10 — investigation directive generated by _nomatch_investigation_note()
    ('Investigate — Action Required',    130),
]


def _section_header(ws, row: int, title: str, ncols: int, fill_hex: str):
    ws.merge_cells(start_row=row, start_column=1,
                   end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1, value=title)
    c.font      = Font(name='Arial', size=12, bold=True, color=_C['white'])
    c.fill      = _sf(fill_hex)
    c.alignment = _aln('center', 'center')
    ws.row_dimensions[row].height = 22
    return row + 1


def _col_header_row(ws, row: int, cols: List[Tuple]):
    for ci, (hdr, _) in enumerate(cols, 1):
        c = ws.cell(row=row, column=ci, value=hdr)
        c.font      = _fnt(9, bold=True, color=_C['white'])
        c.fill      = _sf(_C['navy'])
        c.alignment = _aln('center', 'center', wrap=True)
        c.border    = _brd()
    ws.row_dimensions[row].height = 30
    return row + 1


def _group_band_row(ws, row: int, groups: list) -> int:
    """
    Emits a single color-band row that labels groups of columns.
    `groups` is a list of (start_col, end_col, label, hex_color) tuples.
    Columns not covered by any group are left blank/navy.
    """
    for start, end, label, color in groups:
        if start < end:
            ws.merge_cells(start_row=row, start_column=start,
                           end_row=row, end_column=end)
        c = ws.cell(row=row, column=start, value=label)
        c.font      = _fnt(8, bold=True, color=_C['white'])
        c.fill      = _sf(color)
        c.alignment = _aln('center', 'center')
        c.border    = _brd()
    ws.row_dimensions[row].height = 13
    return row + 1


def _investigation_note(m: dict) -> str:
    """
    Builds a plain-English investigation directive for FUZZY match rows using
    an if/else chain on the amount_flag and date_flag fields.

    The goal is to tell the accountant exactly which column to inspect and
    what the specific discrepancy is — not just that a flag fired.

    Decision tree
    ─────────────
    Amount flag:
      'hard'     → AMOUNT column: difference exceeds $1,000 hard threshold
      'soft'     → AMOUNT column: difference $100 – $999.99
      'rounding' → AMOUNT column: rounding difference < $100

    Date flag:
      'hard'     → DATE column: GL-before-bank > 10 days  OR  GL-after-bank > 5 biz days
      'soft'     → DATE column: within soft-flag zone (5–9 days GL-before, or 1–5 biz GL-after)

    When both flags are non-none the message addresses both columns.
    When neither flag is set the match passed all hard gates but scored below
    COMPLETE — the composite score is reported with a generic review note.
    """
    a_flag   = (m.get('amount_flag') or 'none').lower()
    d_flag   = (m.get('date_flag')   or 'none').lower()
    a_diff   = m.get('amount_diff')  or 0
    days     = m.get('days_diff')    or 0
    comp     = m.get('composite_score') or 0

    parts = []

    # ── Amount diagnosis ──────────────────────────────────────────────────────
    if a_flag == 'hard':
        parts.append(
            f"AMOUNT column — difference of ${abs(a_diff):,.2f} exceeds the "
            f"$1,000 hard threshold; verify both files record the correct figure "
            f"and check for partial payments or split entries"
        )
    elif a_flag == 'soft':
        parts.append(
            f"AMOUNT column — difference of ${abs(a_diff):,.2f}; check the GL "
            f"'DEBITS'/'CREDITS' column and the bank 'AMOUNT' column for a "
            f"rounding adjustment, bank fee, or data-entry error"
        )
    elif a_flag == 'rounding':
        parts.append(
            f"AMOUNT column — minor rounding difference of ${abs(a_diff):,.2f}; "
            f"confirm whether the GL was intentionally rounded or if a penny "
            f"adjustment is needed"
        )

    # ── Date diagnosis ────────────────────────────────────────────────────────
    if d_flag == 'hard':
        if days > 0:
            parts.append(
                f"DATE column — GL is {days} calendar day(s) AFTER the bank date "
                f"(exceeds GL-after-bank business-day limit); verify the GL entry was "
                f"not posted in the wrong accounting period"
            )
        else:
            parts.append(
                f"DATE column — GL is {abs(days)} calendar day(s) BEFORE the bank "
                f"date (hard flag zone >10 days); verify the GL 'DATE' column is "
                f"correct and the transaction has not been backdated"
            )
    elif d_flag == 'soft':
        if days > 0:
            parts.append(
                f"DATE column — GL is {days} calendar day(s) AFTER the bank date "
                f"(soft flag); acceptable clearing lag but confirm the transaction "
                f"will not appear in a different bank statement period"
            )
        else:
            parts.append(
                f"DATE column — GL is {abs(days)} calendar day(s) BEFORE the bank "
                f"date (soft flag); verify GL 'DATE' column — normal for pre-posted "
                f"entries but confirm the period is correct"
            )

    # ── Fallback when both flags are clear ────────────────────────────────────
    if not parts:
        parts.append(
            f"COMPOSITE SCORE {comp:.1f}% below COMPLETE threshold — amount and "
            f"date are within acceptable ranges but text/reference similarity "
            f"reduced the score; confirm this is the correct GL match"
        )

    if len(parts) == 1:
        return parts[0]
    return "\n".join(f"({i + 1}) {p}" for i, p in enumerate(parts))


def _nomatch_investigation_note(mm: dict) -> str:
    """
    Builds an investigation directive for NO-MATCH rows (bank-only or GL-only).

    Uses an if/else chain on the source and closest-candidate detail to direct
    the accountant to the specific field and action required.
    """
    source  = (mm.get('source') or 'bank').lower()
    closest = mm.get('closest_candidate_detail') or ''
    amt     = mm.get('amount') or 0

    if source == 'bank':
        if closest:
            return (
                f"BANK-ONLY — Check GL 'DEBITS'/'CREDITS' column: no GL entry "
                f"matches this bank transaction.  Possible causes: GL not yet "
                f"posted, entered in wrong account, or amount/date mismatch beyond "
                f"matching thresholds.\n"
                f"{closest}"
            )
        else:
            return (
                f"BANK-ONLY — No GL entry found for ${amt:,.2f}.\n"
                f"Check GL 'DEBITS'/'CREDITS' column — this transaction may be "
                f"unrecorded, pending posting, or filed under a different account code."
            )
    else:   # gl
        if closest:
            return (
                f"GL-ONLY — Check bank 'AMOUNT' and 'DATE' columns: no bank "
                f"transaction matches this GL entry.  Possible causes: uncleared "
                f"check, wire not yet received, or entry posted in the wrong period.\n"
                f"{closest}"
            )
        else:
            return (
                f"GL-ONLY — No bank entry found for ${amt:,.2f}.\n"
                f"Check bank 'AMOUNT' and 'DATE' columns — this GL entry may "
                f"represent an uncleared item, a timing difference, or a "
                f"transaction that will appear on next month's statement."
            )


def _match_row_values(m: dict) -> List:
    def _d(dt): return dt if dt else ''   # pass raw date object — Excel formats via number_format
    return [
        m['match_category'].upper(),
        m['match_pass'],
        _d(m.get('bank_date')),
        m.get('bank_amount'),
        m.get('bank_description', ''),
        m.get('bank_reference', ''),
        _d(m.get('gl_date')),
        m.get('gl_amount'),
        m.get('gl_description', ''),
        m.get('gl_reference', ''),
        m.get('gl_document_number', ''),
        m.get('gl_tran_type', ''),
        m.get('amount_diff'),
        m.get('days_diff'),
        m.get('amount_score'),
        m.get('date_score'),
        m.get('text_score'),
        m.get('composite_score'),
        m.get('amount_flag', '').upper(),
        m.get('date_flag', '').upper(),
    ]


def _fuzzy_match_row_values(m: dict) -> List:
    """Row value order matching _FUZZY_MATCH_COLS — $ Diff and Days Diff are cols 2-3.
    Col 21 is the plain-English investigation directive from _investigation_note()."""
    def _d(dt): return dt if dt else ''   # pass raw date object — Excel formats via number_format
    return [
        m['match_category'].upper(),
        m.get('amount_diff'),
        m.get('days_diff'),
        m['match_pass'],
        _d(m.get('bank_date')),
        m.get('bank_amount'),
        m.get('bank_description', ''),
        m.get('bank_reference', ''),
        _d(m.get('gl_date')),
        m.get('gl_amount'),
        m.get('gl_description', ''),
        m.get('gl_reference', ''),
        m.get('gl_document_number', ''),
        m.get('gl_tran_type', ''),
        m.get('amount_score'),
        m.get('date_score'),
        m.get('text_score'),
        m.get('composite_score'),
        m.get('amount_flag', '').upper(),
        m.get('date_flag', '').upper(),
        _investigation_note(m),              # col 21 — if/else investigation directive
    ]


def _write_match_row(ws, row: int, values: List, fill_hex: str,
                     bold=False, fuzzy_layout=False):
    for ci, val in enumerate(values, 1):
        c = ws.cell(row=row, column=ci, value=val)
        c.font      = _fnt(10, bold=bold)
        c.fill      = _sf(fill_hex)
        c.border    = _brd()
        # Date objects are formatted universally regardless of column position —
        # this handles both standard rows and batch GL sub-rows correctly.
        if isinstance(val, date):
            c.number_format = 'YYYY-MM-DD'
            c.alignment     = _aln('center')
        elif fuzzy_layout:
            # Fuzzy layout: cols 2-3 are $ Diff / Days Diff, cols 6/10 are amounts
            # col 21 is the investigation directive — wrap + bold dark-orange text
            if ci == 21:
                c.alignment = _aln('left', wrap=True)
                c.font = _fnt(10, bold=True, color='7B2C00')
            elif ci in (2, 6, 10):    # money columns
                c.number_format = '$#,##0.00;($#,##0.00);$0.00'
                c.alignment = _aln('right')
            elif ci in (3, 15, 16, 17, 18):  # days diff + score columns
                c.alignment = _aln('center')
            else:
                c.alignment = _aln('left', wrap=False)
        else:
            if ci in (4, 8, 13):   # money columns
                c.number_format = '$#,##0.00'
                c.alignment = _aln('right')
            elif ci in (14, 15, 16, 17, 18):  # score/day columns
                c.alignment = _aln('center')
            else:
                c.alignment = _aln('left', wrap=False)
    if fuzzy_layout:
        # Dynamic height: base 44pt per line so the note is readable without clicking.
        # n_lines counts explicit newlines inserted by _investigation_note() for
        # dual-flag rows; single-flag rows have no newline so n_lines=1.
        inv_text = values[-1] if values else ''
        n_lines  = 1 + (inv_text.count('\n') if isinstance(inv_text, str) else 0)
        ws.row_dimensions[row].height = max(44, n_lines * 36)
    else:
        ws.row_dimensions[row].height = 16
    return row + 1


def generate_output_xlsx(bank_file: str, gl_file: str, batch_id: str,
                          matches: List[dict], mismatches: List[dict],
                          summary: dict) -> bytes:
    """
    Generates the single-sheet XLSX reconciliation report.

    Layout:
      [Summary box]
      ─── NO MATCHES ───────────── (Bank-Only first, then GL-Only)
      ─── FUZZY MATCHES ─────────── (sorted by score ascending)
      ─── COMPLETE MATCHES ──────── (batch matches visually grouped)
    """
    wb = Workbook()
    ws = wb.active
    ws.title = 'Reconciliation Report'

    # Set column widths: take the maximum width for each column position across
    # ALL section layouts so that wide columns in any section are never
    # overridden by a narrower definition in another (e.g. Closest Candidate = 80,
    # Days Diff in fuzzy layout = 18).
    _max_widths: dict = {}
    for ci, (_, w) in enumerate(_MATCH_COLS, 1):
        _max_widths[ci] = max(_max_widths.get(ci, 0), w)
    for ci, (_, w) in enumerate(_FUZZY_MATCH_COLS, 1):
        _max_widths[ci] = max(_max_widths.get(ci, 0), w)
    for ci, (_, w) in enumerate(_MISMATCH_COLS, 1):
        _max_widths[ci] = max(_max_widths.get(ci, 0), w)
    for ci, w in _max_widths.items():
        ws.column_dimensions[get_column_letter(ci)].width = w

    row = _write_summary_box(ws, bank_file, gl_file, batch_id, summary)

    ncols_match    = len(_MATCH_COLS)
    ncols_mismatch = len(_MISMATCH_COLS)

    # ── SECTION 1: NO MATCHES ─────────────────────────────────────
    row = _section_header(ws, row, '⚠  NO MATCHES  —  Transactions Requiring Investigation',
                          ncols_match, _C['red_light'].replace('FCE4D6', 'C00000'))

    bank_only = [m for m in mismatches if m['source'] == 'bank']
    gl_only   = [m for m in mismatches if m['source'] == 'gl']

    if bank_only:
        # Sub-header for bank-only
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols_mismatch)
        c = ws.cell(row=row, column=1, value='Bank-Only Transactions  (found in bank file — no GL entry)')
        c.font = _fnt(10, bold=True); c.fill = _sf(_C['red_light']); c.alignment = _aln('left')
        ws.row_dimensions[row].height = 16; row += 1
        row = _col_header_row(ws, row, _MISMATCH_COLS)
        for mm in bank_only:
            inv_note = _nomatch_investigation_note(mm)
            vals = [
                'BANK', mm.get('transaction_date'), mm.get('amount'),
                mm.get('description', ''), mm.get('reference', ''),
                mm.get('document_number', ''), mm.get('tran_type', ''),
                mm.get('reason', ''), mm.get('closest_candidate_detail', ''),
                inv_note,   # col 10 — if/else action directive
            ]
            for ci, val in enumerate(vals, 1):
                c = ws.cell(row=row, column=ci, value=val)
                c.font = _fnt(10); c.fill = _sf(_C['red_light']); c.border = _brd()
                c.alignment = _aln('left', wrap=(ci in (9, 10)))
                if ci == 2:  c.number_format = 'YYYY-MM-DD'; c.alignment = _aln('center')
                if ci == 3:  c.number_format = '$#,##0.00';  c.alignment = _aln('right')
                if ci == 10: c.font = _fnt(10, bold=True, color='7B2C00')
            n_lines = 1 + inv_note.count('\n')
            ws.row_dimensions[row].height = max(44, n_lines * 36)
            row += 1

    if gl_only:
        ws.row_dimensions[row].height = 6; row += 1
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols_mismatch)
        c = ws.cell(row=row, column=1, value='GL-Only Transactions  (found in GL — no bank entry)')
        c.font = _fnt(10, bold=True); c.fill = _sf(_C['red_light']); c.alignment = _aln('left')
        ws.row_dimensions[row].height = 16; row += 1
        row = _col_header_row(ws, row, _MISMATCH_COLS)
        for mm in gl_only:
            inv_note = _nomatch_investigation_note(mm)
            vals = [
                'GL', mm.get('transaction_date'), mm.get('amount'),
                mm.get('description', ''), mm.get('reference', ''),
                mm.get('document_number', ''), mm.get('tran_type', ''),
                mm.get('reason', ''), mm.get('closest_candidate_detail', ''),
                inv_note,   # col 10 — if/else action directive
            ]
            for ci, val in enumerate(vals, 1):
                c = ws.cell(row=row, column=ci, value=val)
                c.font = _fnt(10); c.fill = _sf(_C['red_light']); c.border = _brd()
                c.alignment = _aln('left', wrap=(ci in (9, 10)))
                if ci == 2:  c.number_format = 'YYYY-MM-DD'; c.alignment = _aln('center')
                if ci == 3:  c.number_format = '$#,##0.00';  c.alignment = _aln('right')
                if ci == 10: c.font = _fnt(10, bold=True, color='7B2C00')
            n_lines = 1 + inv_note.count('\n')
            ws.row_dimensions[row].height = max(44, n_lines * 36)
            row += 1

    if not bank_only and not gl_only:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols_match)
        ws.cell(row=row, column=1, value='✓  All transactions matched — no mismatches found')
        ws.cell(row=row, column=1).font = _fnt(10, italic=True)
        ws.row_dimensions[row].height = 16; row += 1

    # Separator
    ws.row_dimensions[row].height = 10; row += 1

    # ── SECTION 2: FUZZY MATCHES ──────────────────────────────────
    fuzzy = sorted([m for m in matches if m['match_category'] == 'fuzzy'],
                   key=lambda x: x['composite_score'])   # lowest score first

    row = _section_header(ws, row,
                          f'~  FUZZY MATCHES  ({len(fuzzy)} pairs) — Review Required',
                          ncols_match, _C['gold'])
    # Fuzzy layout: [meta: 1-4] [BANK: 5-8] [GL: 9-14] [SCORES: 15-20]
    row = _group_band_row(ws, row, [
        (1,  4,  '',                    _C['navy']),
        (5,  8,  'BANK TRANSACTION',   _C['bank_grp']),
        (9,  14, 'GL ENTRY',           _C['gl_grp']),
        (15, 20, 'SCORES & FLAGS',     _C['score_grp']),
    ])
    row = _col_header_row(ws, row, _FUZZY_MATCH_COLS)

    for m in fuzzy:
        if m.get('is_batch_match'):
            # Parent bank row — use fuzzy layout ($ Diff and Days Diff in cols 2-3)
            row = _write_match_row(ws, row, _fuzzy_match_row_values(m),
                                   _C['batch_hdr'], bold=True, fuzzy_layout=True)
            # Child GL rows — fuzzy layout has 4 meta cols (Type,$Diff,DaysDiff,Pass)
            # then 4 bank cols before GL data starts at col 9.  Use 8 leading blanks
            # so GL date/amount land on the correct GL Date (col 9) / GL Amount (col 10)
            # columns rather than the Bank Description / Bank Reference columns.
            for gl_r in m.get('_batch_gl_rows', []):
                child_vals = ['  └─ GL', '', '', '',              # cols 1-4: Type,$Diff,DaysDiff,Pass
                              '', '', '', '',                       # cols 5-8: BankDate,BankAmt,BankDesc,BankRef
                              gl_r.get('transaction_date'),        # col 9:  GL Date
                              gl_r.get('amount'),                   # col 10: GL Amount
                              str(gl_r.get('description') or ''),          # col 11: GL Description
                              str(gl_r.get('document_reference') or ''),   # col 12: GL Doc Reference
                              str(gl_r.get('document_number') or ''),      # col 13: GL Doc Number
                              str(gl_r.get('tran_type') or ''),            # col 14: GL Tran Type
                              '', '', '', '', '', '', '']           # cols 15-21: scores + investigation
                row = _write_match_row(ws, row, child_vals, _C['batch_row'],
                                       fuzzy_layout=True)
        else:
            row = _write_match_row(ws, row, _fuzzy_match_row_values(m),
                                   _C['yellow'], fuzzy_layout=True)

    if not fuzzy:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols_match)
        ws.cell(row=row, column=1, value='✓  No fuzzy matches — all matched pairs are complete')
        ws.cell(row=row, column=1).font = _fnt(10, italic=True)
        ws.row_dimensions[row].height = 16; row += 1

    ws.row_dimensions[row].height = 10; row += 1

    # ── SECTION 3: COMPLETE MATCHES ───────────────────────────────
    complete = [m for m in matches if m['match_category'] == 'complete']

    row = _section_header(ws, row,
                          f'✓  COMPLETE MATCHES  ({len(complete)} pairs)',
                          ncols_match, '375623')
    # Complete layout: [meta: 1-2] [BANK: 3-6] [GL: 7-12] [variance: 13-14] [SCORES: 15-20]
    row = _group_band_row(ws, row, [
        (1,  2,  '',                    _C['navy']),
        (3,  6,  'BANK TRANSACTION',   _C['bank_grp']),
        (7,  12, 'GL ENTRY',           _C['gl_grp']),
        (13, 14, '',                   _C['navy']),
        (15, 20, 'SCORES & FLAGS',     _C['score_grp']),
    ])
    row = _col_header_row(ws, row, _MATCH_COLS)

    for m in complete:
        if m.get('is_batch_match'):
            row = _write_match_row(ws, row, _match_row_values(m), _C['batch_hdr'], bold=True)
            for gl_r in m.get('_batch_gl_rows', []):
                child_vals = ['  └─ GL', '', '', '',
                              '', '', gl_r.get('transaction_date'),
                              gl_r.get('amount'),
                              str(gl_r.get('description') or ''),
                              str(gl_r.get('document_reference') or ''),
                              str(gl_r.get('document_number') or ''),
                              str(gl_r.get('tran_type') or ''),
                              '', '', '', '', '', '', '', '']
                row = _write_match_row(ws, row, child_vals, _C['batch_row'])
        else:
            row = _write_match_row(ws, row, _match_row_values(m), _C['complete'])

    if not complete:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols_match)
        ws.cell(row=row, column=1, value='No complete matches found in this batch.')
        ws.cell(row=row, column=1).font = _fnt(10, italic=True)
        ws.row_dimensions[row].height = 16

    ws.freeze_panes = 'A9'   # freeze summary box while scrolling data

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()


# ============================================================
# SECTION 10 — MAIN RECONCILIATION ORCHESTRATOR
# ============================================================

def run_reconciliation(batch_id: str, azure_oid: str,
                        bank_filepath: str, gl_filepath: str,
                        bank_original_name: str = '',
                        gl_original_name: str = '') -> dict:
    """
    End-to-end reconciliation pipeline for one batch.

    Returns a summary dict with counts, rates, and the XLSX bytes.
    Raises on fatal errors (bad files, DB failure).
    """
    conn = get_db_connection()
    try:
        cfg = Config(conn)
        # Use the original uploaded filename for display; fall back to path basename
        bank_filename = bank_original_name or os.path.basename(bank_filepath)
        gl_filename   = gl_original_name   or os.path.basename(gl_filepath)

        log.info('Starting batch %s — bank: %s  gl: %s',
                 batch_id, bank_filename, gl_filename)

        # ── 1. Register batch in DB ───────────────────────────────
        call_register_batch(conn, batch_id, azure_oid, bank_filename, gl_filename)
        with conn.cursor() as cur:
            cur.execute("""
                UPDATE import_batches
                   SET lifecycle_status = 'processing', processing_start_ts = NOW()
                 WHERE batch_id = %s
            """, (batch_id,))
        conn.commit()

        # ── 2. Load and stage files ───────────────────────────────
        bank_rows, bank_errs = load_bank_file(bank_filepath)
        gl_rows,   gl_errs   = load_gl_file(gl_filepath)

        if bank_errs:
            log.warning('Bank file parse issues: %s', bank_errs)
        if gl_errs:
            log.warning('GL file parse issues: %s', gl_errs)

        bank_ids = insert_bank_staging(conn, batch_id, bank_rows)
        gl_ids   = insert_gl_staging(conn, batch_id, gl_rows)

        # Attach staging ids back to rows
        for row, sid in zip(bank_rows, bank_ids):
            row['staging_id'] = sid
        for row, sid in zip(gl_rows, gl_ids):
            row['staging_id'] = sid

        # ── 3. Build DataFrames of valid rows ─────────────────────
        bank_df = _to_df(bank_rows)
        gl_df   = _to_df(gl_rows)

        if bank_df.empty or gl_df.empty:
            raise ValueError('No valid rows found after parsing. '
                             'Check that Amount and Date columns are populated.')

        # ── 4. Run matching passes ────────────────────────────────
        matched_bank: set = set()
        matched_gl:   set = set()
        all_matches:  List[dict] = []

        all_matches += run_pass1_unique_exact(bank_df, gl_df, matched_bank, matched_gl, cfg)
        all_matches += run_pass2_duplicate_exact(bank_df, gl_df, matched_bank, matched_gl, cfg)
        all_matches += run_pass3_batch(bank_df, gl_df, matched_bank, matched_gl, cfg)
        all_matches += run_pass4_near_amount(bank_df, gl_df, matched_bank, matched_gl, cfg)
        all_matches += run_pass5_full_composite(bank_df, gl_df, matched_bank, matched_gl, cfg)

        mismatches = collect_unmatched(bank_df, gl_df, matched_bank, matched_gl, all_matches)

        # ── 5. Write results to DB ────────────────────────────────
        insert_match_results(conn, batch_id, all_matches)
        insert_mismatch_results(conn, batch_id, mismatches)

        # ── 6. Compute summary statistics ────────────────────────
        n_complete   = sum(1 for m in all_matches if m['match_category'] == 'complete')
        n_fuzzy      = sum(1 for m in all_matches if m['match_category'] == 'fuzzy')
        n_mismatch   = len(mismatches)
        total_bank   = len(bank_df)
        total_gl     = len(gl_df)
        total_txns   = total_bank + total_gl

        # Count actual GL rows consumed per match — batch matches contribute
        # batch_gl_row_count GL rows each, not just 1. Without this correction
        # the rate is understated whenever batch matches are present.
        matched_gl_complete = sum(
            (m.get('batch_gl_row_count') or 1)
            for m in all_matches if m['match_category'] == 'complete'
        )
        matched_gl_fuzzy = sum(
            (m.get('batch_gl_row_count') or 1)
            for m in all_matches if m['match_category'] == 'fuzzy'
        )
        matched_gl_rows  = matched_gl_complete + matched_gl_fuzzy
        matched_txns     = (n_complete + n_fuzzy) + matched_gl_rows   # bank + GL sides
        complete_matched = n_complete + matched_gl_complete

        rec_rate     = round(matched_txns / total_txns * 100, 2) if total_txns else 0.0

        # ── Debit / Credit totals for the summary box ─────────────
        # bank_df: 'debit_credit' is normalised 'D'/'C'/'Credit'/'Debit'
        # We use _normalise_dc output stored in the df column.
        bank_credits_total = float(
            bank_df.loc[bank_df['debit_credit'] == 'C', 'amount'].sum()
        )
        bank_debits_total  = float(
            bank_df.loc[bank_df['debit_credit'] == 'D', 'amount'].sum()
        )
        gl_debits_total    = float(
            gl_df.loc[gl_df['debit_credit'] == 'D', 'amount'].sum()
        )
        gl_credits_total   = float(
            gl_df.loc[gl_df['debit_credit'] == 'C', 'amount'].sum()
        )

        # Coverage: what % of each file's transactions are accounted for by
        # complete matches only (independent of fuzzy).  Shown in summary box.
        # Bank side: n_complete bank rows (each match = 1 bank row).
        # GL side: matched_gl_complete GL rows (batch matches contribute > 1 each).
        bank_complete_pct = round(n_complete          / total_bank * 100, 1) if total_bank else 0.0
        gl_complete_pct   = round(matched_gl_complete / total_gl   * 100, 1) if total_gl   else 0.0

        summary = {
            'total_bank': total_bank, 'total_gl': total_gl,
            'complete': n_complete, 'fuzzy': n_fuzzy,
            'mismatches': n_mismatch,
            'reconciliation_rate': rec_rate,
            # Extra fields used by the XLSX generator for accurate rate display
            'matched_txns':         matched_txns,
            'complete_matched':     complete_matched,
            # Complete-match coverage percentages — shown in summary box tile 3
            'bank_complete_pct':    bank_complete_pct,
            'gl_complete_pct':      gl_complete_pct,
            # Debit / Credit period totals — displayed in summary box
            'bank_credits_total':   round(bank_credits_total, 2),
            'bank_debits_total':    round(bank_debits_total,  2),
            'gl_debits_total':      round(gl_debits_total,    2),
            'gl_credits_total':     round(gl_credits_total,   2),
        }

        update_batch_summary(conn, batch_id, summary)

        # ── 7. ML feature extraction ──────────────────────────────
        ml_days = cfg.i('ML_RETENTION_DAYS')
        extract_and_store_ml_features(conn, batch_id, all_matches, mismatches, ml_days)

        # ── 8. Generate XLSX output ───────────────────────────────
        xlsx_bytes = generate_output_xlsx(
            bank_filename, gl_filename, batch_id,
            all_matches, mismatches, summary,
        )

        log.info('Batch %s complete — %d complete, %d fuzzy, %d mismatches | rate %.1f%%',
                 batch_id, n_complete, n_fuzzy, n_mismatch, rec_rate)

        return {**summary, 'batch_id': batch_id, 'xlsx_bytes': xlsx_bytes}

    except Exception as e:
        log.error('Batch %s failed: %s', batch_id, e, exc_info=True)
        try:
            with conn.cursor() as cur:
                cur.execute("""
                    UPDATE import_batches
                       SET lifecycle_status = 'failed', updated_at = NOW()
                     WHERE batch_id = %s
                """, (batch_id,))
            conn.commit()
        except Exception:
            pass
        raise
    finally:
        conn.close()


# ============================================================
# SECTION 11 — FLASK API
# ============================================================

app = Flask(__name__)


def require_auth(f):
    """Auth disabled for development/testing — always passes with a dummy OID."""
    @wraps(f)
    def decorated(*args, **kwargs):
        request.azure_oid = 'dev-test-user'
        return f(*args, **kwargs)
    return decorated


@app.route('/api/health', methods=['GET'])
def health():
    return jsonify({'status': 'ok', 'service': 'bank-rec-engine-v8'})


@app.route('/api/reconcile', methods=['POST'])
@require_auth
def reconcile():
    """
    Accepts a multipart POST with:
      bank_file : CSV bank statement
      gl_file   : CSV GL extract

    Returns JSON with batch_id, summary statistics, and a download URL.
    The XLSX report is available at GET /api/batches/<batch_id>/output
    """
    if 'bank_file' not in request.files or 'gl_file' not in request.files:
        return jsonify({'error': 'Both bank_file and gl_file are required'}), 400

    bank_file = request.files['bank_file']
    gl_file   = request.files['gl_file']

    # Validate extensions — bank must be CSV; GL accepts CSV or Excel
    _CSV_EXTS  = ('.csv',)
    _GL_EXTS   = ('.csv', '.xlsx', '.xls')

    if not bank_file.filename.lower().endswith(_CSV_EXTS):
        return jsonify({'error': 'bank_file must be a CSV file'}), 400
    if not any(gl_file.filename.lower().endswith(e) for e in _GL_EXTS):
        return jsonify({'error': 'gl_file must be a CSV or Excel (.xlsx) file'}), 400

    # Save uploads to temp location, preserving the GL file's original extension
    batch_id   = str(uuid.uuid4())
    upload_dir = os.environ.get('UPLOAD_DIR', '/tmp/bank_rec_uploads')
    os.makedirs(upload_dir, exist_ok=True)

    gl_ext    = os.path.splitext(gl_file.filename)[1].lower() or '.csv'
    bank_path = os.path.join(upload_dir, f'{batch_id}_bank.csv')
    gl_path   = os.path.join(upload_dir, f'{batch_id}_gl{gl_ext}')
    bank_file.save(bank_path)
    gl_file.save(gl_path)

    try:
        result = run_reconciliation(
            batch_id=batch_id,
            azure_oid=request.azure_oid,
            bank_filepath=bank_path,
            gl_filepath=gl_path,
            bank_original_name=bank_file.filename,
            gl_original_name=gl_file.filename,
        )

        # Return the XLSX file directly
        xlsx_buf = io.BytesIO(result.pop('xlsx_bytes'))
        xlsx_buf.seek(0)
        return send_file(
            xlsx_buf,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name=f'reconciliation_{batch_id[:8]}.xlsx',
        )

    except ValueError as e:
        return jsonify({'error': str(e)}), 422
    except Exception as e:
        log.error('Reconcile endpoint error: %s', e, exc_info=True)
        return jsonify({'error': 'Internal processing error. Check server logs.'}), 500
    finally:
        # Clean up uploaded files (data is now in DB staging)
        for path in (bank_path, gl_path):
            try:
                os.remove(path)
            except OSError:
                pass


@app.route('/api/batches/<batch_id>/output', methods=['GET'])
@require_auth
def download_output(batch_id: str):
    """Downloads the XLSX reconciliation report for a completed batch."""
    upload_dir = os.environ.get('UPLOAD_DIR', '/tmp/bank_rec_uploads')
    xlsx_path  = os.path.join(upload_dir, f'{batch_id}_output.xlsx')

    if not os.path.exists(xlsx_path):
        return jsonify({'error': 'Output file not found. '
                                 'Batch may not be complete or file may have expired.'}), 404

    return send_file(
        xlsx_path,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name=f'reconciliation_{batch_id[:8]}.xlsx',
    )


@app.route('/api/batches', methods=['GET'])
@require_auth
def list_batches():
    """Returns all batches for the authenticated user."""
    try:
        conn = get_db_connection()
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute("""
                SELECT batch_id, bank_filename, gl_filename,
                       upload_ts, lifecycle_status,
                       total_bank_rows, total_gl_rows,
                       total_complete_matches, total_fuzzy_matches,
                       total_mismatches, reconciliation_rate
                  FROM import_batches
                 WHERE created_by_azure_oid = %s
                 ORDER BY upload_ts DESC
                 LIMIT 100
            """, (request.azure_oid,))
            batches = [dict(r) for r in cur.fetchall()]
        conn.close()

        # Serialize dates
        for b in batches:
            if b.get('upload_ts'):
                b['upload_ts'] = b['upload_ts'].isoformat()

        return jsonify({'batches': batches}), 200

    except Exception as e:
        log.error('list_batches error: %s', e)
        return jsonify({'error': 'Failed to retrieve batches'}), 500


# ============================================================
# ENTRY POINT
# ============================================================

if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    debug = os.environ.get('FLASK_DEBUG', 'false').lower() == 'true'
    log.info('Bank Reconciliation Engine v8.0 starting on port %d', port)
    app.run(host='0.0.0.0', port=port, debug=debug)
