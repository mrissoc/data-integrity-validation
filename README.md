# Data Integrity Validation Pipeline — Source-to-Destination Reconciliation via Microsoft Graph

A data-quality pipeline that verifies the **integrity of data transferred from a shared-disk source into a SharePoint destination**, by comparing **row counts and control totals (column sums)** on both sides. If every count and total matches, the load is certified; if not, the discrepancies are reported automatically by email — all wrapped in retry logic.

This is a generalized version of a pipeline I built in industry. Credentials, endpoints and internal identifiers have been removed; the architecture and logic are the original ones.

## Why it matters

In an ETL, the real risk isn't only that a load fails loudly — it's that it *silently* transfers data incompletely or with corruption. This pipeline is the **control layer** that catches exactly that: it reconciles source vs. destination on record counts and column totals (a classic control-total / checksum approach), so no mismatch goes unnoticed.

## How it works

1. **Aggregate the source** — reads the data from the shared-disk source and computes the row count and the sum of each key numeric column.
2. **Aggregate the destination** — computes the same totals on the SharePoint destination.
3. **Persist the aggregates** — writes both summary rows into a SharePoint Excel table through the **Microsoft Graph API**, using a persistent workbook session and a bulk row-append.
4. **Compare \& certify** — reads the two summary rows back and compares the record count and every column total between source and destination.
5. **Report** — sends an email (via Graph) with the validation breakdown: a "data validated" message when everything matches, or a "differences detected" report showing the figures side by side when it doesn't.
6. **Resilience** — the whole run is wrapped in retry logic (up to 3 attempts) and logs its status to a SharePoint tracking list.

The repository includes the pipeline for two datasets, each validating its own set of control totals.

## Notable techniques

* **Control-total reconciliation** — validating data integrity by matching record counts and column sums between source and destination, the way financial systems reconcile.
* **Microsoft Graph API at scale** — reads Excel files straight into memory (`BytesIO`, no temp files), writes to workbook tables using a **persistent session** to avoid gateway timeouts (504s) on large operations, and appends rows in bulk.
* **Automated email reporting** with a full validation breakdown, via Graph (OAuth client-credentials).
* **Operational resilience** — retry loop and execution-status logging.

## Tech stack

* Python, pandas, openpyxl
* `requests` + Microsoft Graph API (Excel workbook tables, sessions, sendMail)
* Office365-REST-Python-Client (SharePoint list logging)

## Repository structure

|File|Description|
|-|-|
|`Integridad\_Data\_unificado\_saldos\_local.py`|Integrity validation pipeline for the first dataset|
|`Integridad\_Data\_Unificado\_Cargos\_Local.py`|Integrity validation pipeline for the second dataset|

## A note on reproducibility

The pipeline integrates with specific systems (a shared-disk source, a Microsoft 365 tenant and SharePoint), so it is shared as a demonstration of the architecture and validation techniques rather than a runnable demo. All credentials are read from configuration and are blank in this public version.

## Author

**Matías Ignacio Risso Cortés** — Industrial Civil Engineer · M.Sc. in Industrial Engineering Sciences
GitHub: [@mrissoc](https://github.com/mrissoc) · LinkedIn: [linkedin.com/in/matias-risso-cortes](https://www.linkedin.com/in/matias-risso-cortes)

