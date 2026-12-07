# SASAYA Property Operations Center

Phase 1: bilingual public **demo only**. No production records, passwords, credentials, real financial amounts or document uploads are allowed in this repository or public demo. Sample rates and allocations differ from approved company rules. No data is sent to a backend. Demo edits are session memory only; language preference is stored locally.

- **Portal:** [GitHub Pages](https://jtano14.github.io/sasaya.ops/)
- **Backend:** [Setup.gs](backend/Setup.gs), run only from a dedicated Google account's private Apps Script editor. See [setup guide](backend/SETUP.md).
- **Branch:** main only.
- **Language:** Japanese default; English toggle. Sample invoices/settlements and CSV are Japanese only.
- **No ChatGPT scheduled tasks, paid API or changes to other companies.**

## Status

| Area | Status |
|---|---|
| Dashboard, filters, all 12 pages, language toggle | Demo |
| Room snapshots, utility previews, settlement simulator, payment checklist | Demo; not historical ledgers |
| Japanese print samples and Japanese CSV | Demo only, not valid invoices |
| Google folder/database bootstrap | Code prepared; execution under company account pending |
| Live backend access, secure authentication, record editing, audit and financial approval | Pending |
| Exact private rate configuration, partial occupancy/settlements, reconciliation, tax and invoice layouts | Pending validation |
| Email/OCR and automated triggers | Disabled, pending testing |

Pending rules: future-month prepaid rent, shared room departure, management fee rounding, daily utility sequence and Choko rounding/tax treatment. Actual approved rules and records belong in private Google Sheets, never public source code. The public frontend must not be connected directly to confidential data. Use an authenticated Apps Script-hosted production portal after authorization and access tests. Keep original source documents private.
