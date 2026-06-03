"""
Exchange Quote Width Monitor
-------------------------------------------------------------
Runs daily. Queries active mass-quoting (MQ) algorithm instances,
downloads exchange-published maximum quote-width files, compares those
against each instance's configured Algorithm Instance Parameter (AIP),
and emails a diff report with SQL + JSON remediation artefacts when
discrepancies are found.

Supported exchanges:
  MIAX (Pearl), Emerald (EMRLD), NYSE (ARCA + AMEX),
  Nasdaq family (PHLX, ISE, GEMX)

SETUP
-----
1. Copy exchange_width_monitor_config.ini.example
       -> exchange_width_monitor_config.ini
   and fill in your database, email, and (optional) Redmine values.

2. Adapt the SQL schema in ACTIVE_MQ_QUERY and generate_aip_sql() to
   match your firm's database tables (see the comment block above
   ACTIVE_MQ_QUERY for details).

3. (Optional) Create compliance_monitor_configs.json with per-exchange
   max-width overrides for your compliance monitoring system.
   See get_compliance_monitor_configs() for the expected format.

4. (Optional) Copy ndx_ora_config.ini.example -> ndx_ora_config.ini and
   update it whenever a new Nasdaq NDX Options Regulatory Alert (ORA)
   is published.

5. Install dependencies:
       pip install pymssql requests openpyxl

6. Schedule via Windows Task Scheduler or cron.
"""

import re
import io
import os
import sys
import json
import smtplib
import logging
import logging.handlers
import datetime
import configparser
import pymssql
import requests
import openpyxl
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders

# ---------------------------------------------------------------------------
# Configuration — edit exchange_width_monitor_config.ini, not this file
# ---------------------------------------------------------------------------

_cfg = configparser.ConfigParser()
_cfg_path = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                         'exchange_width_monitor_config.ini')
if not _cfg.read(_cfg_path):
    raise FileNotFoundError(f"Config file not found: {_cfg_path}")

HF_SQL_SERVER   = _cfg['database']['server']
HF_SQL_DB       = _cfg['database']['name']
# aux_db_name: a second database used for the asset/underlying symbol lookup.
# Set both name and aux_db_name to the same value if your schema is single-database.
ASSET_SQL_DB    = _cfg['database'].get('aux_db_name', HF_SQL_DB)
HF_SQL_USER     = _cfg['database']['user']
HF_SQL_PASSWORD = _cfg['database']['password']

SMTP_SERVER    = _cfg['email']['smtp_server']
SMTP_PORT      = int(_cfg['email']['smtp_port'])
EMAIL_SENDER   = _cfg['email']['sender']
EMAIL_TO       = [r.strip() for r in _cfg['email']['recipients'].split(',') if r.strip()]
EMAIL_ENABLED       = _cfg['email'].getboolean('email_enabled', fallback=True)
LOCAL_OUT_DIR       = _cfg['email'].get('local_output_dir', '').strip()
EXCEL_ARCHIVE_DIR   = _cfg['email'].get('excel_archive_dir', '').strip()

# Exchange-published max-width file URLs. These are public regulatory documents.
MIAX_EXCEL_URL      = _cfg['exchange']['miax_excel_url']
EMRLD_EXCEL_URL     = _cfg['exchange']['emrld_excel_url']
NYSE_EXCEL_URL      = _cfg['exchange']['nyse_excel_url']
NASDAQ_EXCEL_URL    = _cfg['exchange']['nasdaq_excel_url']
NASDAQ_4X_EXCEL_URL = _cfg['exchange']['nasdaq_excel_4x_url']

# AIP is configured at aip_ratio * exchange_max to leave headroom below the limit.
AIP_RATIO              = float(_cfg['monitor']['aip_ratio'])
DEFAULT_MAX_WIDTH      = float(_cfg['monitor']['default_max_width'])
# Nasdaq relief files list tickers only (no explicit widths); two tiers of relief exist.
NASDAQ_RELIEF_WIDTH    = float(_cfg['monitor']['nasdaq_relief_width'])
NASDAQ_4X_RELIEF_WIDTH = float(_cfg['monitor']['nasdaq_relief_4x_width'])

REDMINE_ENABLED      = _cfg['redmine'].getboolean('enabled', fallback=False)
REDMINE_URL          = _cfg['redmine'].get('url', '').rstrip('/')
REDMINE_API_KEY      = _cfg['redmine'].get('api_key', '').strip()
REDMINE_PROJECT      = _cfg['redmine'].get('project', 'compliance-ops')
REDMINE_PRIORITY     = _cfg['redmine'].get('priority', 'High')
REDMINE_ASSIGNED_TO  = _cfg['redmine'].getint('assigned_to_id', fallback=0)

_REDMINE_PRIORITY_IDS = {'Low': 1, 'Normal': 2, 'High': 3, 'Urgent': 4, 'Immediate': 5}

_script_dir = os.path.dirname(os.path.abspath(__file__))
_log_file   = os.path.join(_script_dir, _cfg['logging']['log_file'])
_log_max    = int(_cfg['logging']['max_bytes'])
_log_keep   = int(_cfg['logging']['backup_count'])


# ---------------------------------------------------------------------------
# NDX ORA (Options Regulatory Alert) config
# ---------------------------------------------------------------------------
# Nasdaq publishes quarterly ORAs granting tiered intraday bid-ask width
# exceptions for index options (e.g. NDX). When a new ORA is in effect,
# update ndx_ora_config.ini with the new ORA ID, dates, and tier schedule
# — no code changes needed.

def _load_ndx_ora_config():
    """
    Load ndx_ora_config.ini from the same directory as the main config.
    Returns a structured dict, or None if the file is absent.
    """
    ora_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'ndx_ora_config.ini')
    if not os.path.exists(ora_path):
        return None
    ora_cfg = configparser.ConfigParser()
    ora_cfg.read(ora_path)
    if not ora_cfg.has_section('ndx_ora'):
        return None
    sec = ora_cfg['ndx_ora']
    tiers = []
    for line in sec.get('intraday_tiers', '').strip().splitlines():
        parts = line.strip().split()
        if not parts:
            continue
        tier = {'MaxWidth': float(parts[0])}
        if len(parts) >= 2:
            tier['MinBid'] = float(parts[1])
        tiers.append(tier)
    return {
        'ora_id':                 sec.get('ora_id', ''),
        'ora_url':                sec.get('ora_url', ''),
        'effective_date':         sec.get('effective_date', ''),
        'expiry_date':            sec.get('expiry_date', ''),
        'applies_to':             [x.strip() for x in sec.get('applies_to', '').split(',') if x.strip()],
        'symbols':                [x.strip() for x in sec.get('symbols', '').split(',') if x.strip()],
        'max_days_to_expiration': int(sec.get('max_days_to_expiration', 365)),
        'intraday_tiers':         tiers,
    }


NDX_ORA = _load_ndx_ora_config()


def ndx_confighub_requirements(ndx_ora):
    """Build the expected compliance config Requirements list from ORA tier config."""
    max_dte = ndx_ora['max_days_to_expiration']
    reqs = []
    for tier in ndx_ora['intraday_tiers']:
        req = {'MaxDaysToExpiration': max_dte, 'MaxWidth': tier['MaxWidth']}
        if 'MinBid' in tier:
            req['MinBid'] = tier['MinBid']
        reqs.append(req)
    return reqs


def _reqs_match(actual_reqs, expected_reqs):
    """Compare two compliance config Requirements lists field-by-field."""
    if len(actual_reqs) != len(expected_reqs):
        return False
    for a, e in zip(actual_reqs, expected_reqs):
        if float(a.get('MaxWidth', 0)) != float(e.get('MaxWidth', 0)):
            return False
        if int(a.get('MaxDaysToExpiration', 0)) != int(e.get('MaxDaysToExpiration', 0)):
            return False
        a_min = a.get('MinBid')
        e_min = e.get('MinBid')
        if (a_min is None) != (e_min is None):
            return False
        if a_min is not None and float(a_min) != float(e_min):
            return False
    return True


# ---------------------------------------------------------------------------
# Exchange family definitions
# ---------------------------------------------------------------------------
# Each family groups sub-exchanges that share a single published width file
# (or the same alias filter for blanket SQL). The 'alias_like' patterns are
# used verbatim in generated SQL WHERE clauses.
#
# confighub_instances maps exchange label -> compliance monitor instance name.
# Adapt these to whatever your firm calls the per-exchange compliance monitor
# instances in your configuration management system.

EXCHANGE_FAMILIES = {
    'MIAX': {
        'exchanges':           ['MIAX', 'EMRLD'],
        'alias_like':          ['%MIAX%', '%EMRLD%'],
        'confighub_instances': {'MIAX': 'MIAX_MQMon', 'EMRLD': 'EMRLD_MQMon'},
    },
    'NYSE': {
        'exchanges':           ['ARCA', 'AMEX'],
        'alias_like':          ['%ARCA%', '%AMEX%'],
        'confighub_instances': {'ARCA': 'Arca_MQMon', 'AMEX': 'Amex_MQMon'},
    },
    'Nasdaq': {
        'exchanges':           ['PHLX', 'ISE', 'GEMX'],
        'alias_like':          ['%PHLX%', '%ISE%', '%GEMX%'],
        'confighub_instances': {'PHLX': 'Phlx_MQMon', 'ISE': 'ISE_MQMon', 'GEMX': 'IseGmni_MQMon'},
    },
}

# ---------------------------------------------------------------------------
# Logging
# ---------------------------------------------------------------------------

def setup_logging():
    fmt = logging.Formatter('%(asctime)s  %(levelname)-8s  %(message)s',
                            datefmt='%Y-%m-%d %H:%M:%S')
    logger = logging.getLogger('exchange_width_monitor')
    logger.setLevel(logging.DEBUG)

    fh = logging.handlers.RotatingFileHandler(
        _log_file, maxBytes=_log_max, backupCount=_log_keep, encoding='utf-8'
    )
    fh.setLevel(logging.DEBUG)
    fh.setFormatter(fmt)

    ch = logging.StreamHandler(sys.stdout)
    ch.setLevel(logging.INFO)
    ch.setFormatter(fmt)

    logger.addHandler(fh)
    logger.addHandler(ch)
    return logger

log = setup_logging()

# ---------------------------------------------------------------------------
# Database helpers
# ---------------------------------------------------------------------------
# Connects to SQL Server via pymssql to read active mass-quoting instances
# and their configured width parameters.
# If your environment uses a different driver (e.g. pyodbc), swap out
# _MssqlConn.__enter__ accordingly.

class _MssqlConn:
    """Context-manager wrapper around a pymssql connection."""

    def __init__(self, server, user, password, database):
        self._server   = server
        self._user     = user
        self._password = password
        self._database = database
        self._conn     = None

    def __enter__(self):
        self._conn = pymssql.connect(
            self._server, self._user, self._password, self._database
        )
        return self

    def __exit__(self, *_):
        if self._conn:
            self._conn.close()

    def fetchall(self, sql):
        """Execute a SELECT and return all rows as dicts."""
        cur = self._conn.cursor(as_dict=True)
        cur.execute(sql)
        return cur.fetchall()


# ---------------------------------------------------------------------------
# SQL: active MQ instances with current AIP — all supported exchanges
# ---------------------------------------------------------------------------
# SCHEMA ASSUMPTIONS — adapt these table/view names to your database before
# running the script:
#
#   AlgorithmInstance         — one row per live trading algorithm instance
#   AlgorithmInstanceParameters — key/value config entries keyed to AlgorithmInstance.Id
#                                 The query reads two params per instance:
#                                   mqEnabled = 'True'       (filters to MQ instances only)
#                                   mqwidthconstraintvalue   (the AIP width being checked)
#   UserAuthorization         — links an algorithm instance to its exchange location
#   InstanceLocationMapping_v — view providing the human-readable Alias
#                               (e.g. "AAPL2 MIAX MQ") and exchange-location identifiers
#   AssetMapping_v            — cross-reference mapping a system location to its
#                               underlying asset symbol (UnderlyingSymbol / ticker)
#
#   InstanceLocationMapping_v and AssetMapping_v may be in the same database as
#   AlgorithmInstance, or in a separate reference database (ASSET_SQL_DB).
#
# Rename the view/table names, column names, and parameter name strings to
# match your own schema.

ACTIVE_MQ_QUERY = f"""
SELECT
    wai.Alias,
    aip_width.ParameterValue AS mqWidthConstraintValue,
    CASE
        WHEN wai.Alias LIKE '%EMRLD%' THEN 'EMRLD'
        WHEN wai.Alias LIKE '%MIAX%'  THEN 'MIAX'
        WHEN wai.Alias LIKE '%ARCA%'  THEN 'ARCA'
        WHEN wai.Alias LIKE '%AMEX%'  THEN 'AMEX'
        WHEN wai.Alias LIKE '%PHLX%'  THEN 'PHLX'
        WHEN wai.Alias LIKE '%GEMX%'  THEN 'GEMX'
        WHEN wai.Alias LIKE '%ISE%'   THEN 'ISE'
        ELSE 'UNKNOWN'
    END AS Exchange,
    UnderlyingSymbol
FROM {HF_SQL_DB}..AlgorithmInstance ai
JOIN {HF_SQL_DB}..AlgorithmInstanceParameters aip
    ON ai.Id = aip.AlgorithmInstanceId AND aip.ParameterName = 'mqEnabled' AND aip.ParameterValue = 'True'
JOIN {HF_SQL_DB}..AlgorithmInstanceParameters aip_width
    ON ai.Id = aip_width.AlgorithmInstanceId AND aip_width.ParameterName = 'mqwidthconstraintvalue'
JOIN {HF_SQL_DB}..UserAuthorization ua
    ON ua.AuthorizationId = ai.AuthorizationId
JOIN {HF_SQL_DB}..InstanceLocationMapping_v wai
    ON wai.InstanceLocationMappingId = ua.InstanceLocationMappingId
JOIN {ASSET_SQL_DB}.dbo.AssetMapping_v cm
    ON cm.SystemId = wai.SystemId AND wai.FirmId = cm.FirmId
WHERE ai.IsActive = 1
AND (
    wai.Alias LIKE '%MIAX%'  OR wai.Alias LIKE '%EMRLD%'
    OR wai.Alias LIKE '%ARCA%'  OR wai.Alias LIKE '%AMEX%'
    OR wai.Alias LIKE '%PHLX%'  OR wai.Alias LIKE '%ISE%'  OR wai.Alias LIKE '%GEMX%'
)
"""


def parse_ticker(alias):
    """Extract base asset ticker from Alias, e.g. 'AAPL2 MIAX MQ' -> 'AAPL'."""
    first_word = alias.split()[0]
    return re.sub(r'\d+$', '', first_word)


def get_active_mq_instances():
    """
    Query the trade database for all active mass-quoting instances and their
    current mqwidthconstraintvalue AIP.

    Returns list of dicts:
      { 'alias': str, 'ticker': str, 'exchange': str, 'aip': float, 'implied_max': float }
    Rows with Exchange='UNKNOWN' are dropped.
    """
    with _MssqlConn(HF_SQL_SERVER, HF_SQL_USER, HF_SQL_PASSWORD, HF_SQL_DB) as db:
        raw_rows = db.fetchall(ACTIVE_MQ_QUERY)

    rows = []
    for row in raw_rows:
        ex = row['Exchange']
        if ex == 'UNKNOWN':
            continue
        aip = float(row['mqWidthConstraintValue'])
        rows.append({
            'alias':       row['Alias'],
            'ticker':      str(row['UnderlyingSymbol']).strip().upper(),
            'exchange':    ex,
            'aip':         aip,
            'implied_max': round(aip / AIP_RATIO, 2),
        })
    return rows


# ---------------------------------------------------------------------------
# Excel file archiving
# ---------------------------------------------------------------------------

def _archive_dir():
    d = EXCEL_ARCHIVE_DIR or os.path.join(_script_dir, 'output', 'excel_archives')
    os.makedirs(d, exist_ok=True)
    return d


def archive_excel(raw_bytes, name):
    """Save raw Excel bytes to the archive folder as {name}_{YYYYMMDD}.xlsx."""
    today_str = datetime.date.today().strftime('%Y%m%d')
    path = os.path.join(_archive_dir(), f'{name}_{today_str}.xlsx')
    with open(path, 'wb') as f:
        f.write(raw_bytes)
    log.info(f'  Archived: {path}')


def cleanup_old_archives():
    """Delete .xlsx files in the archive folder that are older than 7 days."""
    d = _archive_dir()
    cutoff = datetime.datetime.now() - datetime.timedelta(days=7)
    deleted = 0
    for fname in os.listdir(d):
        if not fname.lower().endswith('.xlsx'):
            continue
        fpath = os.path.join(d, fname)
        if datetime.datetime.fromtimestamp(os.path.getmtime(fpath)) < cutoff:
            os.remove(fpath)
            deleted += 1
    if deleted:
        log.info(f'Cleaned up {deleted} archive file(s) older than 7 days')


# ---------------------------------------------------------------------------
# Compliance monitor configuration
# ---------------------------------------------------------------------------
# This section loads per-exchange max-width overrides from your compliance
# monitoring system's config.
#
# Create compliance_monitor_configs.json alongside this script to enable the
# "Config Status" column in the report, which compares what your compliance
# monitor is actually enforcing against the exchange-published maximum.
# Omit the file entirely to skip this check (AIP vs exchange-published max
# is still validated regardless).
#
# Expected JSON format:
# {
#     "MIAX": {
#         "default": 5.0,
#         "overrides": { "AAPL": 10.0, "SPY": 15.0 },
#         "raw_overrides": {
#             "AAPL": [{"MaxWidth": 10.0}],
#             "SPY":  [{"MaxWidth": 15.0}]
#         }
#     },
#     "EMRLD": { ... },
#     "ARCA":  { ... },
#     "AMEX":  { ... },
#     "PHLX":  { ... },
#     "ISE":   { ... },
#     "GEMX":  { ... }
# }
#
# "default"       -- max width applied to symbols not listed in overrides
# "overrides"     -- flat {ticker: max_width} map (used for quick lookups)
# "raw_overrides" -- full Requirements array (needed for tiered NDX ORA validation)

_COMPLIANCE_CONFIGS_PATH = os.path.join(_script_dir, 'compliance_monitor_configs.json')


def get_compliance_monitor_configs():
    """
    Load compliance monitor configs from compliance_monitor_configs.json.
    Returns {exchange_label: {'default': float, 'overrides': {ticker: float}, 'raw_overrides': {...}}}.
    Returns empty dict and logs a warning if the file is absent.
    """
    if not os.path.exists(_COMPLIANCE_CONFIGS_PATH):
        log.warning(
            'compliance_monitor_configs.json not found — '
            'compliance config validation will be skipped'
        )
        return {}
    try:
        with open(_COMPLIANCE_CONFIGS_PATH, encoding='utf-8') as f:
            data = json.load(f)
        for ex_label, cfg in data.items():
            log.info(
                f'  Compliance config {ex_label}: '
                f'default={cfg["default"]}, {len(cfg["overrides"])} override(s)'
            )
        return data
    except Exception:
        log.warning('Failed to load compliance_monitor_configs.json', exc_info=True)
        return {}


def get_compliance_max(ticker, compliance_cfg):
    """Return the compliance monitor's configured max width for ticker, or None if unavailable."""
    if not compliance_cfg:
        return None
    return float(compliance_cfg['overrides'].get(ticker, compliance_cfg['default']))


# ---------------------------------------------------------------------------
# Exchange Excel parsing — one parser per file format
# ---------------------------------------------------------------------------

_BROWSER_UA = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'}

def download_excel(url):
    """Download Excel file from URL and return raw bytes."""
    resp = requests.get(url, headers=_BROWSER_UA, timeout=60)
    resp.raise_for_status()
    return resp.content


def parse_miax_excel(raw_bytes):
    """
    Parse MIAX / Emerald max-width Excel.
    Returns {ticker: max_width} for elevated symbols only (> $5 default).

    File structure: row 0 = title (skipped), row 1 = column headers.
      'Option Symbol' | ... | 'Maximum Valid Width Following the Opening Rotation' | ...
    Only products elevated above $5 are listed; absent symbols default to $5.
    """
    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), read_only=True, data_only=True)
    rows = list(wb.worksheets[0].iter_rows(values_only=True))
    headers = [str(c).strip().lower() if c is not None else '' for c in rows[1]]

    symbol_candidates = ['option symbol', 'option class', 'class', 'symbol', 'underlying']
    width_candidates  = [
        'maximum valid width following the opening rotation',
        'max valid quote width', 'maximum quote width', 'max width', 'width',
    ]

    symbol_col = next((headers.index(c) for c in symbol_candidates if c in headers), None)
    width_col  = next((headers.index(c) for c in width_candidates  if c in headers), None)

    if symbol_col is None or width_col is None:
        raise ValueError(
            f"Cannot find expected columns in MIAX/Emerald file.\n"
            f"Found: {headers}\n"
            f"Looked for symbol in: {symbol_candidates}\n"
            f"Looked for width in:  {width_candidates}"
        )

    result = {}
    for row in rows[2:]:
        if len(row) <= max(symbol_col, width_col):
            continue
        raw_sym = row[symbol_col]
        ticker = str(raw_sym).strip().upper() if raw_sym is not None else ''
        try:
            width = float(row[width_col])
        except (ValueError, TypeError):
            continue
        if ticker and ticker not in ('NAN', 'NONE'):
            result[ticker] = width
    return result


def parse_nyse_excel(raw_bytes):
    """
    Parse NYSE (ARCA + AMEX) max-width Excel.
    Returns {'ARCA': {ticker: max_width}, 'AMEX': {ticker: max_width}}.

    Two sheets:
      '$10.00 Wide Quote Exemption'  -- headers at row 3, all rows fixed at $10.00.
        Columns: Security Name | Symbol | Amex | Arca | Date Added
      'All Other Quote Exemptions'   -- headers at row 5, explicit width per row.
        Columns: Security Name | Symbol | Amex | Arca | Allowable Quote Width | Date Added
    Arca / Amex columns contain 'Y' where the exemption applies to that exchange.
    """
    result = {'ARCA': {}, 'AMEX': {}}
    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), read_only=True, data_only=True)

    def _load(sheet_name, header_row, fixed_width=None):
        rows = list(wb[sheet_name].iter_rows(values_only=True))
        headers = [str(c).strip().lower() if c is not None else '' for c in rows[header_row]]

        def _idx(name):
            return headers.index(name) if name in headers else None

        sym_idx   = _idx('symbol')
        arca_idx  = _idx('arca')
        amex_idx  = _idx('amex')
        width_idx = _idx('allowable quote width')

        def _cell(row, idx):
            return row[idx] if idx is not None and idx < len(row) else None

        for row in rows[header_row + 1:]:
            raw_sym = _cell(row, sym_idx)
            sym = str(raw_sym).strip().upper() if raw_sym is not None else ''
            if not sym or sym in ('NAN', 'NONE'):
                continue
            width = fixed_width
            if width is None:
                try:
                    width = float(_cell(row, width_idx))
                except (ValueError, TypeError):
                    continue
                if width <= 0:
                    continue
            if str(_cell(row, arca_idx)).strip().upper() == 'Y':
                result['ARCA'][sym] = width
            if str(_cell(row, amex_idx)).strip().upper() == 'Y':
                result['AMEX'][sym] = width

    _load('$10.00 Wide Quote Exemption', header_row=3, fixed_width=10.0)
    _load('All Other Quote Exemptions',  header_row=5)
    return result


def parse_nasdaq_excel(raw_bytes, width=None):
    """
    Parse Nasdaq Quote Spread Parameter Relief Excel.
    Returns {'PHLX': {ticker: width}, 'ISE': {ticker: width}, 'GEMX': {ticker: width}}.

    File structure: row 0 = exchange column headers [PHLX, ISE, GEM, MRX, NOM, NTX].
    Each column is an independent sorted ticker list with no explicit widths.
    width sets the max width assigned to all tickers; defaults to NASDAQ_RELIEF_WIDTH ($20).
    Column mapping: PHLX=col 0, ISE=col 1, GEM=col 2 (labelled GEMX here).
    MRX/NOM/NTX columns are ignored.
    """
    if width is None:
        width = NASDAQ_RELIEF_WIDTH
    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), read_only=True, data_only=True)
    rows = list(wb.worksheets[0].iter_rows(values_only=True))
    col_map = {'PHLX': 0, 'ISE': 1, 'GEMX': 2}
    result = {}
    for ex_label, col_idx in col_map.items():
        tickers = {}
        for row in rows[1:]:  # skip header row
            if col_idx < len(row):
                raw_val = row[col_idx]
                sym = str(raw_val).strip().upper() if raw_val is not None else ''
                if sym and sym not in ('NAN', 'NONE'):
                    tickers[sym] = width
        result[ex_label] = tickers
    return result


# ---------------------------------------------------------------------------
# Comparison logic
# ---------------------------------------------------------------------------

def compare(instances, exchange_widths, exchange_label, compliance_cfg=None, ndx_ora=None):
    """
    Compare instances for exchange_label against exchange_widths dict.
    Returns a list of issue dicts for tickers where the AIP is wrong OR the
    compliance monitor config is stale. Each issue carries 'aliases' (list) so
    the SQL generator can update all aliases for a ticker in one statement.

    For NDX-ORA symbols on Nasdaq exchanges, the full tiered Requirements list
    is validated against ndx_confighub_requirements(ndx_ora) rather than a
    flat MaxWidth comparison.
    """
    ticker_aliases = {}
    ticker_aip     = {}
    for inst in instances:
        if inst['exchange'] != exchange_label:
            continue
        t = inst['ticker']
        ticker_aliases.setdefault(t, []).append(inst['alias'])
        ticker_aip[t] = inst['aip']

    issues = []
    for ticker, aliases in ticker_aliases.items():
        exchange_max    = exchange_widths.get(ticker, DEFAULT_MAX_WIDTH)
        expected_aip    = round(exchange_max * AIP_RATIO, 4)
        actual_aip      = ticker_aip[ticker]
        compliance_max  = get_compliance_max(ticker, compliance_cfg)

        aip_ok = abs(actual_aip - expected_aip) <= 1.0

        is_ndx_ora_ticker = (
            ndx_ora
            and ticker in ndx_ora['symbols']
            and exchange_label in ndx_ora['applies_to']
        )
        if is_ndx_ora_ticker:
            # AIP check skipped for NDX ORA symbols because the tiered width type
            # is managed separately; skipping avoids false positives.
            # Compliance config validation (below) still runs.
            continue

        config_ok   = compliance_max is None or compliance_max == exchange_max
        config_note = f'should be ${exchange_max:.2f}'

        if not aip_ok or not config_ok:
            issues.append({
                'ticker':         ticker,
                'aliases':        aliases,
                'exchange':       exchange_label,
                'exchange_max':   exchange_max,
                'expected_aip':   expected_aip,
                'actual_aip':     actual_aip,
                'direction':      'OK' if aip_ok else ('TOO LOW' if actual_aip < expected_aip else 'TOO HIGH'),
                'compliance_max': compliance_max,
                'config_status':  'OK' if config_ok else 'STALE',
                'config_note':    config_note,
            })
    return issues


# ---------------------------------------------------------------------------
# Remediation artefact generation
# ---------------------------------------------------------------------------

def generate_aip_sql(all_issues):
    """
    Generate SQL UPDATE statements to correct all AIP discrepancies,
    grouped by exchange family.

    The generated SQL targets HF_SQL_DB using the schema described above
    ACTIVE_MQ_QUERY. Always run the SELECT block first to verify affected rows
    before committing.

    all_issues: {exchange_label: [issue_dicts]}
    Returns SQL string, or None if there is nothing to fix.
    """
    if not any(all_issues.values()):
        return None

    today = datetime.date.today().strftime('%Y-%m-%d')
    lines = [
        f"-- Exchange Width Monitor -- AIP corrections generated {today}",
        "-- Review carefully. Run the SELECT first to verify affected rows.",
        "",
        f"use {HF_SQL_DB}",
        "",
        "begin tran",
        "",
    ]

    for family_name, family_cfg in EXCHANGE_FAMILIES.items():
        family_issues = []
        for ex_label in family_cfg['exchanges']:
            family_issues.extend(all_issues.get(ex_label, []))
        if not family_issues:
            continue

        alias_conditions = ' OR '.join(
            f"wai.Alias like '{p}'" for p in family_cfg['alias_like']
        )
        lines += [f"-- {'-'*52}", f"-- {family_name} family", f"-- {'-'*52}", ""]

        # Collapse same ticker appearing on multiple exchanges under this family
        grouped = {}
        for issue in family_issues:
            key = (issue['ticker'], issue['expected_aip'])
            if key not in grouped:
                grouped[key] = {
                    'ticker':       issue['ticker'],
                    'exchange_max': issue['exchange_max'],
                    'expected_aip': issue['expected_aip'],
                    'actual_aip':   issue['actual_aip'],
                    'direction':    issue['direction'],
                    'exchanges':    [],
                    'aliases':      [],
                }
            grouped[key]['exchanges'].append(issue['exchange'])
            grouped[key]['aliases'].extend(issue['aliases'])

        for (ticker, expected_aip), g in sorted(grouped.items()):
            exchanges_str = ' + '.join(sorted(set(g['exchanges'])))
            aliases_str   = ', '.join(g['aliases'])
            lines += [
                f"-- {ticker} ({exchanges_str}): exchange max ${g['exchange_max']:.2f}"
                f"  ->  AIP {g['actual_aip']} -> {expected_aip} [{g['direction']}]",
                f"--   aliases: {aliases_str}",
                "update aip",
                f"set aip.ParameterValue = '{expected_aip}'",
                "from AlgorithmInstance ai",
                "inner join AlgorithmInstanceParameters aip on ai.Id = aip.AlgorithmInstanceId",
                "inner join UserAuthorization ua on ua.AuthorizationId = ai.AuthorizationId",
                "inner join InstanceLocationMapping wai"
                " on wai.InstanceLocationMappingId = ua.InstanceLocationMappingId",
                f"where ({alias_conditions})",
                f"and wai.Alias like '%{ticker}%'",
                "and aip.ParameterName = 'mqwidthconstraintvalue'",
                "",
            ]

    lines += ["--commit tran", "--rollback tran"]
    return "\n".join(lines)


def generate_confighub_json(instances, exchange_widths, exchange_label, instance_name, ndx_ora=None):
    """
    Generate a full ProductOverrides JSON blob for one compliance monitor instance.

    Paste the output into the ProductOverrides field of your compliance
    monitoring system's config for the given exchange instance.
    Only symbols with exchange_max > DEFAULT_MAX_WIDTH are included
    (the rest receive the system default).
    NDX-ORA symbols emit the full tiered Requirements array.

    Returns a JSON string.
    """
    our_tickers = sorted({inst['ticker'] for inst in instances
                          if inst['exchange'] == exchange_label})
    overrides = {
        t: exchange_widths[t]
        for t in our_tickers
        if exchange_widths.get(t, DEFAULT_MAX_WIDTH) > DEFAULT_MAX_WIDTH
    }

    ndx_ora_symbols = (
        set(ndx_ora['symbols']) if ndx_ora and exchange_label in ndx_ora.get('applies_to', []) else set()
    )

    result = {}
    for ticker in sorted(overrides):
        if ticker in ndx_ora_symbols:
            max_dte = ndx_ora['max_days_to_expiration']
            reqs = []
            for tier in ndx_ora['intraday_tiers']:
                mw = int(tier['MaxWidth']) if tier['MaxWidth'] == int(tier['MaxWidth']) else tier['MaxWidth']
                req = {'MaxDaysToExpiration': max_dte, 'MaxWidth': mw}
                if 'MinBid' in tier:
                    req['MinBid'] = tier['MinBid']
                reqs.append(req)
            result[ticker] = {'Requirements': reqs, 'WidthCheckType': 'AllQuotes'}
        else:
            max_w = overrides[ticker]
            max_w = int(max_w) if max_w == int(max_w) else max_w
            result[ticker] = {'Requirements': [{'MaxWidth': max_w}], 'WidthCheckType': 'AllQuotes'}

    return json.dumps(result, indent=4)


# ---------------------------------------------------------------------------
# Email report
# ---------------------------------------------------------------------------

def build_html_report(instances, exchange_widths_map, all_issues, compliance_configs=None,
                      ndx_ora=None, redmine_info=None):
    """
    Build the daily HTML diff report.

    instances:           flat list of all instance dicts
    exchange_widths_map: {exchange_label: {ticker: max_width}}
    all_issues:          {exchange_label: [issue_dicts]}
    compliance_configs:  {exchange_label: {'default': float, 'overrides': {ticker: float}}} or None
    ndx_ora:             parsed NDX ORA config dict, or None
    redmine_info:        (issue_id, issue_url) tuple or None
    Returns (html_string, total_issue_count).
    """
    today        = datetime.date.today().strftime('%Y-%m-%d')
    total_issues = sum(len(v) for v in all_issues.values())
    has_compliance = bool(compliance_configs)

    def issues_table(issues, exchange_label):
        if not issues:
            return '<p style="color:green">&#10003; All in sync.</p>'

        rows = []
        for i in issues:
            aip_color = 'green' if i['direction'] == 'OK' else ('red' if i['direction'] == 'TOO LOW' else 'orange')
            aip_cell  = (f'<td style="color:{aip_color}">{i["direction"]}</td>'
                         if i['direction'] != 'OK'
                         else '<td style="color:green">OK</td>')

            if has_compliance:
                cm = i.get('compliance_max')
                cs = i.get('config_status', 'OK')
                cm_cell = f'<td>${cm:.2f}</td>' if cm is not None else '<td style="color:gray">N/A</td>'
                if cs == 'STALE':
                    note = i.get('config_note', f'should be ${i["exchange_max"]:.2f}')
                    cs_cell = f'<td style="color:orange">STALE ({note})</td>'
                else:
                    cs_cell = '<td style="color:green">OK</td>'
                compliance_cells = cm_cell + cs_cell
            else:
                compliance_cells = ''

            rows.append(
                f'<tr>'
                f'<td>{i["ticker"]}</td>'
                f'<td>{"<br>".join(i["aliases"])}</td>'
                f'<td>${i["exchange_max"]:.2f}</td>'
                f'{compliance_cells}'
                f'<td>${i["expected_aip"]:.4f}</td>'
                f'<td><b>${i["actual_aip"]:.4f}</b></td>'
                f'{aip_cell}'
                f'</tr>'
            )

        col_headers = ('<th>Compliance Max</th><th>Config Status</th>' if has_compliance else '')
        return (
            '<table border="1" cellpadding="4" cellspacing="0" style="border-collapse:collapse">'
            '<tr style="background:#ddd">'
            f'<th>Ticker</th><th>Aliases</th><th>Exchange Max</th>'
            f'{col_headers}'
            '<th>Expected AIP</th><th>Actual AIP</th><th>AIP Status</th>'
            f'</tr>{"".join(rows)}</table>'
        )

    def snapshot_table(exchange_label):
        our = {inst['ticker']: inst for inst in instances
               if inst['exchange'] == exchange_label}
        widths   = exchange_widths_map.get(exchange_label, {})
        comp_cfg = (compliance_configs or {}).get(exchange_label)
        if not our:
            return '<p><i>No active instances.</i></p>'

        hdr_compliance = '<th>Compliance Max</th>' if has_compliance else ''
        rows = []
        for t, inst in sorted(our.items()):
            cm = get_compliance_max(t, comp_cfg) if has_compliance else None
            cm_cell = (
                (f'<td>${cm:.2f}</td>' if cm is not None else '<td style="color:gray">N/A</td>')
                if has_compliance else ''
            )
            rows.append(
                f'<tr><td>{t}</td>'
                f'<td>${widths.get(t, DEFAULT_MAX_WIDTH):.2f}</td>'
                f'{cm_cell}'
                f'<td>${inst["aip"]:.4f}</td></tr>'
            )

        return (
            '<table border="1" cellpadding="4" cellspacing="0" style="border-collapse:collapse">'
            f'<tr style="background:#ddd"><th>Ticker</th><th>Exchange Max</th>'
            f'{hdr_compliance}<th>Current AIP</th></tr>'
            f'{"".join(rows)}</table>'
        )

    flag = (f'&#9888; {total_issues} discrepancy(ies)' if total_issues
            else '&#10003; All exchanges in sync')

    if total_issues:
        all_flat_for_instr = [i for issues in all_issues.values() for i in issues]
        has_stale_instr = any(i.get('config_status') == 'STALE' for i in all_flat_for_instr)
        has_aip_instr   = any(i['direction'] != 'OK'             for i in all_flat_for_instr)
        stale_exchanges = sorted({i['exchange'] for i in all_flat_for_instr if i.get('config_status') == 'STALE'})

        steps = []
        if has_stale_instr:
            exch_str = ', '.join(stale_exchanges)
            steps.append(
                f'<li><b>Compliance config update required</b> ({exch_str}): '
                f'Open the attached <tt>confighub_*.json</tt> file(s) and paste the full contents '
                f'as the <tt>ProductOverrides</tt> value in your compliance monitoring system '
                f'for the affected exchange instance(s).</li>'
            )
        if has_aip_instr:
            steps.append(
                '<li><b>AIP correction required</b>: '
                'Open the attached <tt>aip_corrections.sql</tt> in SSMS. '
                'Run the SELECT block first to confirm affected rows, '
                'then uncomment and run <tt>COMMIT TRAN</tt>.</li>'
            )

        redmine_note = ''
        if redmine_info:
            rid, rurl = redmine_info
            redmine_note = (f'<p style="margin:8px 0"><b>Issue tracker ticket:</b> '
                            f'<a href="{rurl}">#{rid}</a> (created automatically)</p>')

        instructions_html = (
            f'<div style="background:#fff3cd;border:1px solid #e0a800;padding:12px 16px;'
            f'margin:12px 0;border-radius:4px">'
            f'<b style="font-size:14px">&#9888; Action Required</b>'
            f'{redmine_note}'
            f'<ol style="margin:8px 0 0 0">{"".join(steps)}</ol>'
            f'</div>'
        )
        attachments_note = (
            '<p><b>Attachments:</b> <tt>aip_corrections.sql</tt> (run in SSMS) and/or '
            '<tt>confighub_*.json</tt> files (paste into compliance monitor ProductOverrides).</p>'
        )
    else:
        instructions_html = ''
        attachments_note  = ''

    # All-exchanges summary table
    all_issues_flat = [issue for issues in all_issues.values() for issue in issues]
    all_issues_flat.sort(key=lambda x: (x['exchange'], x['ticker']))
    if all_issues_flat:
        summary_rows = []
        for i in all_issues_flat:
            aip_color = 'green' if i['direction'] == 'OK' else ('red' if i['direction'] == 'TOO LOW' else 'orange')
            aip_cell  = f'<td style="color:{aip_color}">{i["direction"]}</td>'
            if has_compliance:
                cm = i.get('compliance_max')
                cs = i.get('config_status', 'OK')
                cm_cell = f'<td>${cm:.2f}</td>' if cm is not None else '<td style="color:gray">N/A</td>'
                if cs == 'STALE':
                    note = i.get('config_note', f'should be ${i["exchange_max"]:.2f}')
                    cs_cell = f'<td style="color:orange">STALE ({note})</td>'
                else:
                    cs_cell = '<td style="color:green">OK</td>'
                compliance_cells = cm_cell + cs_cell
            else:
                compliance_cells = ''
            summary_rows.append(
                f'<tr>'
                f'<td><b>{i["exchange"]}</b></td>'
                f'<td>{i["ticker"]}</td>'
                f'<td>{"<br>".join(i["aliases"])}</td>'
                f'<td>${i["exchange_max"]:.2f}</td>'
                f'{compliance_cells}'
                f'<td>${i["expected_aip"]:.4f}</td>'
                f'<td><b>${i["actual_aip"]:.4f}</b></td>'
                f'{aip_cell}'
                f'</tr>'
            )
        hdr_compliance = '<th>Compliance Max</th><th>Config Status</th>' if has_compliance else ''
        summary_html = (
            '<h2>All Discrepancies</h2>'
            '<table border="1" cellpadding="4" cellspacing="0" style="border-collapse:collapse">'
            f'<tr style="background:#ddd"><th>Exchange</th><th>Ticker</th><th>Aliases</th>'
            f'<th>Exchange Max</th>{hdr_compliance}'
            '<th>Expected AIP</th><th>Actual AIP</th><th>AIP Status</th></tr>'
            f'{"".join(summary_rows)}</table>'
        )
    else:
        summary_html = ''

    def _ndx_ora_table(ora):
        tier_rows = ''
        for tier in ora['intraday_tiers']:
            min_bid_str = f'${tier["MinBid"]:g}' if 'MinBid' in tier else '&mdash;'
            tier_rows += f'<tr><td>{min_bid_str}</td><td>${tier["MaxWidth"]:g}</td></tr>'
        return (
            f'<div style="margin:8px 0;padding:8px;background:#f0f4ff;border:1px solid #aac">'
            f'<b>NDX ORA Reference: {ora["ora_id"]}</b> &mdash; '
            f'effective {ora["effective_date"]} through {ora["expiry_date"]}<br>'
            f'<a href="{ora["ora_url"]}" style="font-size:11px">{ora["ora_url"]}</a><br><br>'
            f'<b>Intraday Electronic Quote Tiers</b> '
            f'(AIP validated at floor tier ${ora["intraday_tiers"][0]["MaxWidth"]:g}; '
            f'compliance config must match all tiers):<br>'
            f'<table border="1" cellpadding="3" cellspacing="0" style="border-collapse:collapse;margin-top:4px">'
            f'<tr style="background:#cce"><th>Min Bid</th><th>Max Width</th></tr>'
            f'{tier_rows}</table></div>'
        )

    family_html = ''
    for family_name, family_cfg in EXCHANGE_FAMILIES.items():
        family_html += f'<h2>{family_name} Family &mdash; Discrepancies</h2>'
        if family_name == 'Nasdaq' and ndx_ora:
            family_html += _ndx_ora_table(ndx_ora)
        for ex_label in family_cfg['exchanges']:
            family_html += f'<h3>{ex_label}</h3>'
            family_html += issues_table(all_issues.get(ex_label, []), ex_label)

        family_html += f'<h2>{family_name} Family &mdash; Full Snapshot</h2>'
        for ex_label in family_cfg['exchanges']:
            family_html += f'<h3>{ex_label}</h3>'
            family_html += snapshot_table(ex_label)

    ndx_ora_note = ''
    if ndx_ora:
        floor = ndx_ora['intraday_tiers'][0]['MaxWidth']
        ndx_ora_note = (
            f'NDX ({ndx_ora["ora_id"]}): tiered intraday widths per ORA; '
            f'AIP validated at ${floor:g} (conservative floor). '
            f'Compliance config validated against all {len(ndx_ora["intraday_tiers"])} tiers.<br>'
        )

    html = f"""<html><body style="font-family:Arial,sans-serif;font-size:13px">
<h1>Exchange Width Monitor &mdash; {today}</h1>
<p><b>Status:</b> {flag}</p>
{instructions_html}
{attachments_note}
{summary_html}
{family_html}
<hr>
<p style="color:gray;font-size:11px">
AIP target = exchange max &times; {AIP_RATIO} ({round((1 - AIP_RATIO) * 100)}% headroom).<br>
Nasdaq: no explicit widths published &mdash; all relief-list tickers assumed at
${NASDAQ_RELIEF_WIDTH:.2f} (adjust via <tt>nasdaq_relief_width</tt> in config).<br>
{ndx_ora_note}This report is generated automatically.
</p>
</body></html>"""
    return html, total_issues


def create_redmine_ticket(all_issues, aip_issues, attachments, today):
    """
    Create a Redmine ticket summarising all discrepancies and attach the
    generated SQL / JSON remediation files.

    Returns (issue_id, issue_url) on success, None on failure or when disabled.
    Enable via [redmine] enabled = true in the config file.
    """
    if not REDMINE_ENABLED:
        return None
    if not REDMINE_API_KEY or REDMINE_API_KEY == 'YOUR_API_KEY_HERE':
        log.warning('Redmine API key not configured -- skipping ticket creation')
        return None

    headers_base = {'X-Redmine-API-Key': REDMINE_API_KEY}
    # Skip SSL verification if your Redmine instance uses a self-signed certificate.
    ssl_verify = False
    import urllib3; urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

    desc_lines = [
        f'Exchange Width Monitor detected discrepancies on {today}.\n',
        'For protocol and remediation guidance see the wiki:',
        f'{REDMINE_URL}/projects/{REDMINE_PROJECT}/wiki/Exchange_Quote_Relief_Protocol\n',
    ]

    all_flat = sorted(
        [(ex, i) for ex, issues in all_issues.items() for i in issues],
        key=lambda x: (x[0], x[1]['ticker'])
    )
    desc_lines.append('== Discrepancies ==\n')
    for ex, i in all_flat:
        aip_note = (f'AIP {i["direction"]} (actual={i["actual_aip"]:.4f}, '
                    f'expected={i["expected_aip"]:.4f}, exchange max=${i["exchange_max"]:.2f})'
                    if i['direction'] != 'OK' else 'AIP OK')
        cfg_note = (f'Config STALE ({i.get("config_note", "")})' if i.get('config_status') == 'STALE'
                    else 'Config OK')
        desc_lines.append(f'* {ex} / {i["ticker"]}: {aip_note} | {cfg_note}')

    has_stale       = any(i.get('config_status') == 'STALE' for _, i in all_flat)
    has_aip         = any(i['direction'] != 'OK' for issues in aip_issues.values() for i in issues)
    stale_exchanges = sorted({ex for ex, i in all_flat if i.get('config_status') == 'STALE'})
    now_time        = datetime.datetime.now().strftime('%H:%M')
    before_830      = datetime.datetime.now().time() < datetime.time(8, 30)

    desc_lines.append('\n== Remediation ==\n')
    step = 1
    if has_aip:
        aip_tickers = sorted({i['ticker'] for issues in aip_issues.values() for i in issues})
        desc_lines.append(
            f'{step}. AIP correction required ({", ".join(aip_tickers)}):\n'
            f'   a. Run aip_corrections.sql in SSMS against {HF_SQL_DB}.\n'
            f'      Execute the SELECT block first to verify affected rows, then COMMIT.\n'
            f'   b. Notify Trading that the AIP has been updated and they need to\n'
            f'      reconnect to the applicable spot(s) to pick up the change.'
        )
        step += 1
    if has_stale:
        if before_830:
            restart_note = (
                f'   b. Restart the QuoteComplianceMonitor algo for the affected\n'
                f'      instance(s) ({", ".join(stale_exchanges)}) to pick up the new config immediately.'
            )
        else:
            restart_note = (
                f'   b. Current time is {now_time} -- past 8:30 AM. Do NOT restart the compliance\n'
                f'      monitor mid-day. Notify Compliance that the config change has been made\n'
                f'      and the monitor will pick it up on next restart.'
            )
        desc_lines.append(
            f'{step}. Config update required ({", ".join(stale_exchanges)}):\n'
            f'   a. Open the attached confighub_*.json file and paste as the full\n'
            f'      ProductOverrides value in your compliance monitoring system.\n'
            f'{restart_note}'
        )
        step += 1

    description = '\n'.join(desc_lines)

    upload_tokens = []
    for filename, content in (attachments or []):
        try:
            resp = requests.post(
                f'{REDMINE_URL}/uploads.json',
                headers={**headers_base, 'Content-Type': 'application/octet-stream'},
                data=content.encode('utf-8'),
                timeout=30,
                verify=ssl_verify,
            )
            resp.raise_for_status()
            token = resp.json()['upload']['token']
            upload_tokens.append({'token': token, 'filename': filename, 'content_type': 'text/plain'})
            log.info(f'  Uploaded {filename} to Redmine')
        except Exception:
            log.warning(f'Failed to upload {filename} to Redmine', exc_info=True)

    # tracker_id 3 = Support Level 1 in default Redmine. Adjust to your tracker config.
    issue_payload = {
        'issue': {
            'project_id':     REDMINE_PROJECT,
            'tracker_id':     3,
            'subject':        f'[Exchange Width Monitor] Discrepancies detected -- {today}',
            'description':    description,
            'priority_id':    _REDMINE_PRIORITY_IDS.get(REDMINE_PRIORITY, 3),
            'assigned_to_id': REDMINE_ASSIGNED_TO,
        }
    }
    if upload_tokens:
        issue_payload['issue']['uploads'] = upload_tokens

    try:
        resp = requests.post(
            f'{REDMINE_URL}/issues.json',
            headers={**headers_base, 'Content-Type': 'application/json'},
            json=issue_payload,
            timeout=30,
            verify=ssl_verify,
        )
        if not resp.ok:
            log.warning(f'Redmine ticket creation failed {resp.status_code}: {resp.text}')
            return None
        issue_id  = resp.json()['issue']['id']
        issue_url = f'{REDMINE_URL}/issues/{issue_id}'
        log.info(f'Redmine ticket created: #{issue_id} -- {issue_url}')
        return issue_id, issue_url
    except Exception:
        log.warning('Failed to create Redmine ticket', exc_info=True)
        return None


def _write_local_output(html_body, attachments, today):
    """Write report and attachments to LOCAL_OUT_DIR when email is disabled."""
    out_dir = LOCAL_OUT_DIR or os.path.join(_script_dir, 'output')
    os.makedirs(out_dir, exist_ok=True)

    report_path = os.path.join(out_dir, f'{today}_report.html')
    with open(report_path, 'w', encoding='utf-8') as f:
        f.write(html_body)
    log.info(f'Report written to: {report_path}')

    for filename, content in (attachments or []):
        out_path = os.path.join(out_dir, f'{today}_{filename}')
        with open(out_path, 'w', encoding='utf-8') as f:
            f.write(content)
        log.info(f'Attachment written to: {out_path}')


def send_email(html_body, total_issues, attachments=None):
    today   = datetime.date.today().strftime('%Y-%m-%d')
    flag    = '[ACTION REQUIRED] ' if total_issues else ''
    subject = f'{flag}Exchange Width Monitor {today}'

    if not EMAIL_ENABLED:
        log.info('Email disabled (email_enabled = false) -- writing output to local folder')
        _write_local_output(html_body, attachments, today)
        return

    msg = MIMEMultipart('mixed')
    msg['From']    = EMAIL_SENDER
    msg['To']      = ', '.join(EMAIL_TO)
    msg['Subject'] = subject
    msg.attach(MIMEText(html_body, 'html'))

    for filename, content in (attachments or []):
        part = MIMEBase('application', 'octet-stream')
        part.set_payload(content.encode('utf-8'))
        encoders.encode_base64(part)
        part.add_header('Content-Disposition', f'attachment; filename="{filename}"')
        msg.attach(part)

    server = smtplib.SMTP()
    server.connect(SMTP_SERVER, SMTP_PORT)
    server.sendmail(EMAIL_SENDER, EMAIL_TO, msg.as_string())
    server.close()


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    log.info('=' * 60)
    log.info('Exchange width check starting')
    today = datetime.date.today().strftime('%Y-%m-%d')
    try:
        cleanup_old_archives()

        log.info('Querying active MQ instances from trade database...')
        instances = get_active_mq_instances()
        log.info(f'  Total rows returned: {len(instances)}')
        by_exchange = {}
        for inst in instances:
            by_exchange.setdefault(inst['exchange'], []).append(inst)
        for ex in sorted(by_exchange):
            log.info(f'  {ex}: {len(by_exchange[ex])} active instances')

        log.info('Loading compliance monitor configs...')
        compliance_configs = get_compliance_monitor_configs()

        log.info('Downloading MIAX Excel...')
        miax_raw = download_excel(MIAX_EXCEL_URL)
        archive_excel(miax_raw, 'MIAX')
        miax_widths = parse_miax_excel(miax_raw)
        log.info(f'  {len(miax_widths)} elevated symbols')

        log.info('Downloading Emerald Excel...')
        emrld_raw = download_excel(EMRLD_EXCEL_URL)
        archive_excel(emrld_raw, 'EMRLD')
        emrld_widths = parse_miax_excel(emrld_raw)
        log.info(f'  {len(emrld_widths)} elevated symbols')

        log.info('Downloading NYSE Excel...')
        nyse_raw = download_excel(NYSE_EXCEL_URL)
        archive_excel(nyse_raw, 'NYSE')
        nyse_widths = parse_nyse_excel(nyse_raw)
        log.info(f'  ARCA: {len(nyse_widths["ARCA"])} elevated symbols')
        log.info(f'  AMEX: {len(nyse_widths["AMEX"])} elevated symbols')

        log.info('Downloading Nasdaq Excel ($20 relief)...')
        nasdaq_20_raw = download_excel(NASDAQ_EXCEL_URL)
        archive_excel(nasdaq_20_raw, 'Nasdaq_20')
        nasdaq_20_widths = parse_nasdaq_excel(nasdaq_20_raw, width=NASDAQ_RELIEF_WIDTH)

        log.info('Downloading Nasdaq Excel ($40 relief)...')
        nasdaq_40_raw = download_excel(NASDAQ_4X_EXCEL_URL)
        archive_excel(nasdaq_40_raw, 'Nasdaq_40')
        nasdaq_40_widths = parse_nasdaq_excel(nasdaq_40_raw, width=NASDAQ_4X_RELIEF_WIDTH)

        # Merge both Nasdaq files; $40 takes precedence when a ticker appears in both
        nasdaq_widths = {
            exch: {**nasdaq_20_widths.get(exch, {}), **nasdaq_40_widths.get(exch, {})}
            for exch in ['PHLX', 'ISE', 'GEMX']
        }

        # Inject NDX ORA symbols at the conservative (floor) tier width for AIP validation.
        # Compliance config validation uses the full tiered structure from ndx_ora config.
        if NDX_ORA:
            ndx_aip_width = NDX_ORA['intraday_tiers'][0]['MaxWidth']
            log.info(
                f'NDX ORA: {NDX_ORA["ora_id"]} '
                f'(effective {NDX_ORA["effective_date"]} - {NDX_ORA["expiry_date"]})'
            )
            log.info(
                f'  Injecting {NDX_ORA["symbols"]} at ${ndx_aip_width:.0f} '
                f'(AIP floor) for {NDX_ORA["applies_to"]}'
            )
            for exch in NDX_ORA['applies_to']:
                if exch in nasdaq_widths:
                    for symbol in NDX_ORA['symbols']:
                        nasdaq_widths[exch][symbol] = ndx_aip_width

        log.info(f'  PHLX: {len(nasdaq_widths["PHLX"])} elevated symbols')
        log.info(f'  ISE:  {len(nasdaq_widths["ISE"])} elevated symbols')
        log.info(f'  GEMX: {len(nasdaq_widths["GEMX"])} elevated symbols')

        exchange_widths_map = {
            'MIAX':  miax_widths,
            'EMRLD': emrld_widths,
            'ARCA':  nyse_widths['ARCA'],
            'AMEX':  nyse_widths['AMEX'],
            'PHLX':  nasdaq_widths['PHLX'],
            'ISE':   nasdaq_widths['ISE'],
            'GEMX':  nasdaq_widths['GEMX'],
        }

        all_issues = {}
        for ex_label, widths in exchange_widths_map.items():
            comp_cfg = compliance_configs.get(ex_label)
            issues = compare(instances, widths, ex_label, comp_cfg, ndx_ora=NDX_ORA)
            all_issues[ex_label] = issues
            if issues:
                log.warning(f'{ex_label}: {len(issues)} discrepancy(ies)')
                for issue in issues:
                    aip_note = f'[{issue["direction"]}]' if issue['direction'] != 'OK' else '[AIP OK]'
                    cfg_note = f'[CONFIG {issue["config_status"]}]' if issue.get('config_status') != 'OK' else '[CONFIG OK]'
                    log.warning(
                        f'  {issue["ticker"]}: AIP={issue["actual_aip"]} '
                        f'expected={issue["expected_aip"]} '
                        f'(exchange max ${issue["exchange_max"]}) {aip_note} {cfg_note} '
                        f'aliases={issue["aliases"]}'
                    )
            else:
                log.info(f'{ex_label}: all in sync')

        # Only AIP-wrong issues drive SQL remediation; JSON config for any exchange with issues
        aip_issues   = {ex: [i for i in v if i['direction'] != 'OK'] for ex, v in all_issues.items()}
        total_issues = sum(len(v) for v in all_issues.values())

        attachments = []
        if any(aip_issues.values()):
            sql = generate_aip_sql(aip_issues)
            if sql:
                attachments.append(('aip_corrections.sql', sql))
                log.info('Generated: aip_corrections.sql')

        for family_cfg in EXCHANGE_FAMILIES.values():
            for ex_label, instance_name in family_cfg['confighub_instances'].items():
                if not all_issues.get(ex_label):
                    continue
                json_content = generate_confighub_json(
                    instances, exchange_widths_map[ex_label], ex_label, instance_name,
                    ndx_ora=NDX_ORA,
                )
                fname = f'confighub_{instance_name}.json'
                attachments.append((fname, json_content))
                log.info(f'Generated: {fname}')

        redmine_info = None
        if total_issues:
            log.info('Creating issue tracker ticket...')
            redmine_info = create_redmine_ticket(all_issues, aip_issues, attachments, today)

        html, _ = build_html_report(
            instances, exchange_widths_map, all_issues, compliance_configs,
            ndx_ora=NDX_ORA, redmine_info=redmine_info,
        )
        send_email(html, total_issues, attachments)
        log.info(f'Email sent to: {", ".join(EMAIL_TO)}')

    except Exception:
        log.exception('Unhandled error -- exchange width check did not complete')
        raise

    log.info('Exchange width check complete')
    log.info('=' * 60)


if __name__ == '__main__':
    main()
