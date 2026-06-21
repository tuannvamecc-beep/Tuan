# E2E Test Infra: QR ERP Standardization

## Test Philosophy
- Opaque-box, requirement-driven. No dependency on implementation design.
- Methodology: Category-Partition + BVA + Pairwise + Workload Testing.

## Feature Inventory
| # | Feature | Source (requirement) | Tier 1 | Tier 2 | Tier 3 |
|---|---------|---------------------|:------:|:------:|:------:|
| 1 | QR Code Latest Stage Tracking | ORIGINAL_REQUEST R1 | 5 | 5 | ✓ |
| 2 | Excel Sync across Modules | ORIGINAL_REQUEST R2 | 5 | 5 | ✓ |
| 3 | Production Column Rename | ORIGINAL_REQUEST R3 | 5 | 5 | ✓ |

## Test Architecture
- Test runner: `pytest`
- Test file: `verify_workflow_fixes.py` or similar
- Verification: validates routes `/track`, `/api/sync/db-to-excel`, and Excel headers.

## Real-World Application Scenarios (Tier 4)
| # | Scenario | Features Exercised | Complexity |
|---|----------|--------------------|------------|
| 1 | Production to Handover flow | F1, F2, F3 | High |
| 2 | Direct Painting import and export | F1, F2 | Medium |
| 3 | Direct Warehouse import and export | F1, F2 | Medium |
| 4 | Bulk edit and sync | F2, F3 | High |
| 5 | Scanning updates during handover | F1, F2 | High |

## Coverage Thresholds
- Tier 1: ≥5 per feature
- Tier 2: ≥5 per feature (where boundaries exist)
- Tier 3: pairwise coverage of major feature interactions
- Tier 4: ≥5 realistic application scenarios
