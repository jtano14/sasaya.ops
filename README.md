# SASAYA Property Operations Center

Phase 1 (v0.2): bilingual public **demo only**. No production records, passwords, credentials, real financial amounts or document uploads are allowed in this repository or public demo. Sample rates and allocations differ from approved company rules. No data is sent to a backend. Demo edits are session memory only; language preference is stored locally.

- **Portal:** [GitHub Pages](https://jtano14.github.io/sasaya.ops/)
- **Backend:** [Setup.gs](backend/Setup.gs), run only from a dedicated Google account's private Apps Script editor. See [setup guide](backend/SETUP.md).
- **Branch:** main only.
- **Language:** Japanese default; English toggle. Sample invoices/settlements and CSV are Japanese only.
- **No ChatGPT scheduled tasks, paid API or changes to other companies.**

## Status

| Area | Status |
|---|---|
| Dashboard, filters, all 12 pages, language toggle | Demo |
| Shared tenant details, renewal countdown, monthly checks, split power inputs, settlement confirmation, actual receipt and next-month carry | Demo; not historical ledgers |
| Japanese property-specific print samples, batch preview/print and Japanese CSV | Demo only, not valid invoices |
| Google folder/database bootstrap | Code prepared; execution under company account pending |
| Live backend access, secure authentication, record editing, audit and financial approval | Pending |
| Exact private rate configuration, partial occupancy/settlements, reconciliation, tax and invoice layouts | Pending validation |
| Email/OCR and automated triggers | Disabled, pending testing |

Pending rules: future-month prepaid rent, shared room departure, management fee rounding, daily utility sequence and Choko rounding/tax treatment. Actual approved rules and records belong in private Google Sheets, never public source code. The public frontend must not be connected directly to confidential data. Use an authenticated Apps Script-hosted production portal after authorization and access tests. Keep original source documents private.

## v0.2 decisions and validation

- Renewal reminders use Japan date, red at 45 days or fewer, send deadline 30 days before expiry.
- Actual receipt recorded against a snapshot; prior-month shortfall/overpayment carries once to the next month. Corrections after next-month receipt locks the invoice require a separate correction. No bank integration.
- Utilities retain two electricity input categories and consumption periods. Choko allocation ratios remain synthetic; approved rules must be configured and tested privately.
- The sample Bamboo invoice appears to add tax again to a utility gross amount; demo treats supplier allocations as tax inclusive and derives tax by rate group. This is a design assumption, not a determination of actual tax treatment. Verify category, tax rounding, invoice reconciliation and A4 printing against approved records before release.
- Settlement model assumes departure-day-inclusive usage, full departure-month rent, management fee charged using daily proration rounded up to yen, and final utility verification. Current occupancy can be changed explicitly; historical occupancy and tenant-specific account IDs are still pending.

## v0.3
- Tenant and co-tenant names, contract contact phone, separate synthetic registration/advance rent/management fees and confirmation statuses.
- Utility tax is derived from gross, not added to it; Hikari inclusive amount unchanged. Invoice alignment and print styling revised; exact A4 output still requires physical verification.
- Settlement register first; both verified electricity bills must cover the approved departure date and share identical usage periods. Ambiguous or missing bills block issuance. Demo issuance and settlement receipt/refund status are separate. Different meter periods need private reconciliation policy.
- Arrow controls return to top of page or detail dialog. Public data remains fictional, session-only; actual contract amounts and contacts must be configured privately.

## v0.4
Choko water cycle indicator: the prior month decision, confirmed water amount and usage period are shown. The expected cycle is advisory, and the operator can confirm no bill, received bill, or delayed bill. Unconfirmed/deferred water is excluded from allocation; overlapping verified usage periods are rejected. Session-only demo; production history is pending private database integration.
