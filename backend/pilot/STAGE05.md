# Stage 05 — Document management and archive pilot

Status: code prepared for owner-only testing. No real data or live billing. All IDs resolved at runtime from existing Script Properties (DB_ID and ROOT_ID). No paid services, no Polygel changes, no email or OCR enabled.

## Existing folders retained

SASAYA Operations Center - PILOT
- 00 System Management / Stage05 Synthetic Archive (fixed test files only)
- 01 Management Database / existing pilot spreadsheet
- 02 BAMBOO, 03 CHOKO, 04 HIKARI: existing Contracts, Utility Bills, Tenant Movement Reports, Invoices, Settlements
- 05 Management Reports, 06 Accounting, 07 Backups
- 08 Incoming Documents / FY2026 Historical Migration / BAMBOO, CHOKO, HIKARI / 2026-09 through 2026-12

Routing convention for approved future archive files (tested with synthetic files under the separate Stage05 Synthetic Archive folder, not yet used for real records):
- Contracts / room or account / document versions (unique filenames)
- Utility Bills / FY2026 / YYYY-MM / Electricity or Water (supplier subtype per verified metadata later)
- Invoices / FY2026 / YYYY-MM
- Tenant Movement Reports, Settlements / FY2026 / YYYY-MM / room or account
- FY2026 = 2026-09-01 through 2027-08-31. Use the applicable billing month, and retain the actual service period in the database. Permanent archive paths will be created as approved files are archived in a later stage.

## Installation

1. In the same owner-only Apps Script project, replace Code.gs and Portal.html with the matching current versions. Replace the OWNER placeholder locally with the dedicated SASAYA Google account. Do not add any private IDs or emails to GitHub.
2. Save. Do NOT run initializeSasaya again. Keep issue_enabled and email_enabled FALSE.
3. Open the existing private /dev deployment, signed in only as the SASAYA owner. If asked for authorization review the scopes.
4. Complete Stage 04C in Contracts & Tenants if not already done: reload history, register fixed synthetic history, reload, confirm 0 missing and current/departed/pending/vacant test views (3/2/1/1).
5. Open Documents, Reload archive. Expect 0 verified PDFs / 6 missing before first run; 12/12 migration folders if precreated. The owner-only buttons Open document archive and Open master database use runtime private URLs.
6. Click Register synthetic PDFs. Expect 6 verified / 0 missing, with contract, electricity, water, invoice, departure and settlement test PDFs. All six are clearly marked synthetic, contain no names or amounts, and are in the separate system test archive. No live archive records should be created.
7. Reload the page, click Reload archive and confirm 6 / 0. Register is disabled when complete. Test global property filter, document type, month and room/filename search; change Japanese/English.
8. Click View / print PDF. Google Drive opens the original in an authenticated new tab. Use its PDF viewer print button. Test one PDF (not a real invoice).
9. If migration folder count is incomplete, click Prepare migration folders; code creates missing named folders only, detects duplicate names, and refuses non-private destinations. No upload, move, or import of user files.
10. Check Documents (6 synthetic rows), AuditLog intent/verified entries, and actual Drive PDFs. Run verifyStage05 from the editor if useful. Unauthorized access: use a separate browser profile signed in only to a different Google account, paste the exact /exec link without /u/N, confirm no portal access; check Drive root, database, and migration folder links likewise deny access. Verify owner-only deployment settings. Do not loosen access to troubleshoot. Record results before confidential intake. No new deployment required for /dev; update existing /exec version only after tests pass and preserve owner-only access.

## Migration workflow (not implemented as live import in Stage 05)

Upload originals only after access checks. Put monthly batches under each property and issue/billing month in the migration folder; keep original names. Include Sept–Dec 2026 invoice PDFs (grouped PDFs okay), supporting electricity/water supplier bills including preceding usage periods, current contracts and worksheets, departure and adjustment evidence, and payment records if available. Prior-month invoice amounts are historical evidence, not recalculated invoices. Do not infer payment status, exact dates, or missing amounts. Prepare a private reconciliation manifest with source document/page, original filename, property, tenant/contract ID, billing and service periods, totals, taxes and payment evidence. Flag differences and duplicates, approve before production import. Do not mix fictional pilot rows with real records; production data and access must be isolated before migration.

## Safety and tests

Stage 05 indexes only six fixed fixtures. The script checks owner identity, pilot safety flags, database placement, private owner-only folders/files, exact PDF contents (SHA-256), source ID and duplicate rows. No arbitrary client-provided file IDs or filenames; links are returned only after owner checks. File and index writes are serialized with a script lock and audited before/after; interrupted creation can resume if exact file exists. No sharing changes or deletion. Real archive indexing, OCR, document-to-contract/invoice links and historical import require later work. Local mock tests verified FY boundaries, path validation, repeated setup/seed, duplicate conflicts, owner denial, shared-file denial and expected row counts. A generated test PDF was parsed successfully; Apps Script deployment and browser UI require owner verification.
