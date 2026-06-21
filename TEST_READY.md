# E2E Test Readiness: QR ERP Standardization

This document details the E2E Test Suite status for the QR ERP Standardization project. The test suite is implemented in `test_e2e_standardization.py` at the project root.

## Test Plan Summary
The E2E Test Suite covers 3 major features across 4 tiers with a total of 38 test cases.

### Feature Inventory & Coverage Status
| # | Feature | Source (Requirement) | Tier 1 (Feature Coverage) | Tier 2 (Boundary/Edge) | Status |
|---|---------|----------------------|:-------------------------:|:----------------------:|:------:|
| 1 | QR Code Latest Stage Tracking | ORIGINAL_REQUEST R1 | 5 / 5 | 5 / 5 | READY |
| 2 | Excel Sync across Modules | ORIGINAL_REQUEST R2 | 5 / 5 | 5 / 5 | READY |
| 3 | Production Column Rename | ORIGINAL_REQUEST R3 | 5 / 5 | 5 / 5 | READY |

### Pairwise Combinations (Tier 3)
- [x] **test_t3_cross_f1_f2_status_scan_to_sync**: Pairwise F1 & F2 — Scan import/export date on item, verify module-aware sync updates Excel with correct dates.
- [x] **test_t3_cross_f2_f3_production_sync_renames_and_writes**: Pairwise F2 & F3 — Run Excel sync on production module, verify rename to 'công đoạn' and process values updated in one run.
- [x] **test_t3_cross_f1_f3_handover_track_process_sync**: Pairwise F1 & F3 — Verify an item at handover stage (F1) retains its process value in renamed Excel column after sync (F3).

### Real-World Application Scenarios (Tier 4)
- [x] **test_t4_scenario_production_to_handover_flow**: Complete Production-to-Handover E2E flow.
- [x] **test_t4_scenario_direct_painting_flow**: Direct Painting import and export workload.
- [x] **test_t4_scenario_direct_warehouse_flow**: Direct Warehouse import and export workload.
- [x] **test_t4_scenario_bulk_edit_and_sync**: Bulk edit and sync workload.
- [x] **test_t4_scenario_scanning_handover_updates**: Scanning updates during handover workload.

## Data Safety
To prevent corruption of production data:
- The test suite uses a temporary folder structure (`temp_workspace/`) within each test execution.
- Config and DB paths are temporarily updated to mock directories (`projects/`, `db/`, `qr_output/`, `static_data/`).
- The SQLite connection local thread pool is reset to force reconnection to the isolated temp DB.
- User authentication and settings are isolated via a temporary `auth.json`.

## Test Execution
- **Command**: `pytest test_e2e_standardization.py`
- **Validation**: Ensures all endpoints (`/track`, `/api/sync/db-to-excel`, `/api/update-status`, etc.) perform correct template rendering, database updates, column renames, and Excel cells patching under varying workflows.
