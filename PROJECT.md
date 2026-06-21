# Project: QR ERP Standardization

## Architecture
- FastAPI ERP application with SQLite database (`db/master`).
- Modules: Production (`production_items`), Painting (`painting_items`), Warehouse (`items`), Handover (combines data from all three tables).
- QR code tracking scanned on `/track?id=<qr_id>` route.
- Excel data synchronization written back to files in `projects/` directory.

## Milestones
| # | Name | Scope | Dependencies | Status |
|---|------|-------|-------------|--------|
| 1 | E2E Testing | Design E2E test cases (Tiers 1-4) in test suite | None | DONE |
| 2 | QR Latest Stage Sync (R1) | Update `/track` routing logic to show correct stage (e.g. Handover) and clean outdated fields | None | DONE |
| 3 | Module-aware Excel Sync (R2) | Support DB-to-Excel sync for production & painting modules matching dashboard states | None | DONE |
| 4 | Production "remark" to "stage" (R3) | Rename "remark" column header to "công đoạn" and sync routing/process value in production | M3 | DONE |
| 5 | Verification & Audit | Run E2E tests, challenger checks, and forensic integrity audit | M1, M2, M3, M4 | DONE |

## Interface Contracts
### Excel Sync
- Input payload `rec`: keys mapping to Excel canonical columns in `config.py`.
- Renamed Production header: "remark" -> "công đoạn" (mapped to `PROCESS` key).
