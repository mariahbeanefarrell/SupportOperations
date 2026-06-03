# Exchange Quote Width Monitor

A Python script that automates daily compliance checks for options market-maker quote width parameters across multiple U.S. options exchanges. When discrepancies are found it emails an HTML diff report and generates SQL and JSON remediation artefacts.

## What it does

Each morning the script:

1. Queries your trade database for all active mass-quoting (MQ) algorithm instances and their current configured max-width AIP (Algorithm Instance Parameter).
2. Downloads the exchange-published maximum quote-width Excel files from MIAX, NYSE, and Nasdaq.
3. Compares each instance's AIP against `exchange_max × aip_ratio` (default 10% headroom below the limit).
4. Optionally compares against what your compliance monitoring system is actually enforcing.
5. Emails an HTML report flagging any discrepancies, with attachments:
   - `aip_corrections.sql` — ready-to-run SQL UPDATE to fix AIP values
   - `confighub_*.json` — correct `ProductOverrides` JSON for each affected compliance monitor instance

## Supported exchanges

| Exchange family | Sub-exchanges |
|---|---|
| MIAX | MIAX Pearl, Emerald (EMRLD) |
| NYSE | Arca, Amex |
| Nasdaq | PHLX, ISE, GEMX |

## Prerequisites

- Python 3.8+
- SQL Server access (read-only) to your trading database
- Internal SMTP relay

```
pip install pymssql requests openpyxl
```

## Setup

### 1. Configure

```
cp exchange_width_monitor_config.ini.example exchange_width_monitor_config.ini
```

Edit `exchange_width_monitor_config.ini` and fill in:

| Section | Key | Description |
|---|---|---|
| `[database]` | `server` | SQL Server hostname |
| `[database]` | `name` | Trade database name |
| `[database]` | `aux_db_name` | Asset/reference database name (can be same as `name`) |
| `[database]` | `user` / `password` | Read-only credentials |
| `[email]` | `smtp_server` | Internal SMTP relay |
| `[email]` | `sender` / `recipients` | From address and comma-separated To list |
| `[redmine]` | `enabled`, `url`, `api_key` | Optional: auto-create issue tracker tickets |

### 2. Adapt the database schema

The SQL in `ACTIVE_MQ_QUERY` and `generate_aip_sql()` assumes a schema based on trading algorithm instance tables. **You will need to rename the table and view names** to match your own database before running.

See the comment block above `ACTIVE_MQ_QUERY` in the script for a description of each table's expected role. The column names for your `InstanceLocationMapping_v` and `AssetMapping_v` views should expose at minimum:

- `Alias` — human-readable instance name string containing the exchange name (e.g. `"AAPL2 MIAX MQ"`)
- `UnderlyingSymbol` — base asset ticker (e.g. `"AAPL"`)
- `InstanceLocationMappingId` — primary key linking back through `UserAuthorization`

### 3. (Optional) Compliance monitor config

Create `compliance_monitor_configs.json` alongside the script to enable the "Config Status" column, which compares what your compliance monitoring system is actually enforcing against the exchange-published maximum:

```json
{
    "MIAX": {
        "default": 5.0,
        "overrides": { "AAPL": 10.0 },
        "raw_overrides": { "AAPL": [{"MaxWidth": 10.0}] }
    },
    "EMRLD": { "default": 5.0, "overrides": {}, "raw_overrides": {} }
}
```

Omit the file to skip this check (AIP vs exchange-published max is still validated).

### 4. (Optional) NDX ORA config

Nasdaq periodically publishes Options Regulatory Alerts (ORAs) granting tiered intraday bid-ask width exceptions for NDX options. When one is in effect:

```
cp ndx_ora_config.ini.example ndx_ora_config.ini
```

Update the ORA ID, dates, and tier schedule. The script validates NDX AIPs against the most conservative tier and validates your compliance monitor config against all tiers.

### 5. Test SMTP

```
python smtp_test.py
```

### 6. Schedule

Run `exchange_width_monitor.py` daily before market open via Windows Task Scheduler or cron.

## Report output

When `email_enabled = false`, the HTML report and attachment files are written to `local_output_dir` (default `./output/`) instead of emailed.

## Redmine integration

Set `[redmine] enabled = true` and provide `url` and `api_key` to have the script automatically create a Support ticket whenever discrepancies are detected. The ticket includes a plain-text summary and the SQL/JSON remediation files as attachments.

`tracker_id = 3` in the source corresponds to "Support Level 1" in the default Redmine tracker list. Change it to match your tracker configuration.

## Exchange Excel file URLs

The URLs in `[exchange]` point to publicly available regulatory documents maintained by the exchanges themselves. They may change if an exchange updates its document naming; check each exchange's member resources page if a download fails.

## License

MIT
