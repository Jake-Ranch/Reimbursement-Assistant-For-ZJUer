# Changelog

## 1.0.0

Initial open-source release.

- PDF invoice parsing for common Chinese e-invoice layouts.
- Invoice summary and item detail tables.
- Deduplication, invoice-date filtering, and checked-invoice export.
- Longitudinal/lateral × material/test-processing fee totals.
- Physical-item fallback recorded as `实体材料`.
- Right-click add/remove of non-reimbursable keywords, with automatic rule and xlsx updates.
- Word 入库单 generation split by 纵向/横向.
- Separate 纵向/横向 merged PDFs sorted by invoice date, with timestamps.
- Local-only processing; no network calls, telemetry, or API keys.
- Clean sample template and sample classification rules with no personal invoice records.
