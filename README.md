# Daily Report Data Extraction & Management System

Stage 1 Foundation for an auditable, multi-user oil & gas daily report system.

## Key Design Features (Stage 1)

- **Multi-year verifiability:** Approved numerical rows are versioned (`version_no`, `is_current`, `supersedes_id`)—old figures are never overwritten or deleted.
- **Exact traceability:** `data_lineage` links every stored number and written note back to its source document ID, sheet/page, cell coordinate (e.g., `Oil!I33`), raw text, and formula.
- **Immutable File Vault:** Original Excel and PDF uploads are archived read-only under `data/vault/YYYY/MM/<sha256>.<ext>` with integrity re-verification.
- **Track B verbatim protection:** `operational_notes.raw_text` is protected against edits or deletion so written descriptions remain word-for-word forever.
- **Append-only audit log:** `audit_log` blocks updates and deletes at the ORM layer.
- **4 simple roles:** `viewer`, `uploader`, `reviewer`, `admin`.
- **PostgreSQL-ready local Python setup:** Uses SQLite by default for quick local testing (`data/dev.db`); switch `DATABASE_URL` in `.env` to PostgreSQL for multi-user office use.

## Quick Start

```bash
cd daily_report_system
cp .env.example .env
.venv/bin/python -m scripts.init_db --seed-sample
.venv/bin/pytest -v
```
