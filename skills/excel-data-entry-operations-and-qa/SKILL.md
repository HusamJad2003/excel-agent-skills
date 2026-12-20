---
name: excel-data-entry-operations-and-qa
description: High-speed Excel data entry, staging queues, ID/CSV hygiene, dupe checks, audit trail, SLA.
---

# Excel Data Entry Operations & QA

Clerk workflows, append-only staging pipelines, Arabic/ID-safe CSV hygiene, duplicate/anomaly quarantine queues, immutable audit trails, and operator SLA KPIs.

> **Protocol:** [`UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md`](../../docs/guides/UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md)

## When to Use
- High-speed entry sheets (`Tab` locked-cell flow, QAT `Form...`, Flash Fill, bulk staging) and shift handover sign-off.
- Duplicate/anomaly quarantine queues, Arabic Alef/Ya/Tatweel match keys, audit logs, or throughput/error-rate SLA KPIs.

## Hard Engineering & Multilingual Guards
- **ALWAYS** route raw drops through **4-stage Staging** (`Raw → Clean → Validate → Post`), lock 14+ digit IDs/IBANs/Barcodes as Text (`@`), and load CSVs via `From Text/CSV` (`65001: UTF-8`).
- **ALWAYS** preserve legal Arabic text and normalize a helper `MatchKey` (`أ/إ/آ→ا`, `ى→ي`, `ة→ه`, strip `ـ`/diacritics/`CHAR(160)`).
- **NEVER** paste into master ledgers directly, drop rejected rows silently (quarantine with Reason Code), or allow `=`/`+`/`-`/`@` injection.
- **Verify:** Zero duplicate keys, `Received = Posted + Quarantined`, audit trail logs `Who/When/What/Old→New`, shift sum tied out.

## Full Reference
- [high-speed-clerk-workflows-and-staging.md](./references/high-speed-clerk-workflows-and-staging.md) — Clerk keyboard flow, `Form...`, 4-stage staging, CSV hygiene & shift handover.
- [anomaly-detection-audit-trail-and-sla.md](./references/anomaly-detection-audit-trail-and-sla.md) — Arabic match keys, dupe/anomaly queue, quarantine log, audit trail & SLA KPIs.
