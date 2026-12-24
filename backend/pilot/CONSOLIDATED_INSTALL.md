# SASAYA consolidated private review installation

Do not publish Code.gs or Portal.html via a public web app. The public repository contains code only. Do not copy any private records, IDs, credentials, or URLs into GitHub. Do not create a second database.

## One installation (Jeff)

1. Sign into the dedicated SASAYA account in a browser profile with no other Google account signed in. Open the existing SASAYA_Operations_Backend Apps Script project.
2. Replace the entire Code.gs with the current backend/pilot/Code.gs from main. Replace ONLY the owner placeholder at the top with the dedicated account email locally.
3. Replace all of Portal.html with backend/pilot/Portal.html from main. Save both files. Preserve all existing script properties and Drive permissions. In particular, preserve DB_ID and REVIEW_DB_ID; do not print them or paste them into GitHub.
4. Keep REVIEW_TENANTS_ENABLED set to FALSE (or absent) until the access tests below pass. Do not modify issue_enabled or email_enabled; both environments must remain disabled.
5. From Code.gs choose verifySasayaConsolidated and Run. Expect counts only, calendar checks passed, and no error. Do not run initialization again.
6. Deploy > Test deployments > Web app > copy the existing /dev URL. Open it from the dedicated owner profile. Confirm historical charts load without pressing a button. No new deployment or version is needed for /dev.
7. In an independent browser profile signed in to a different account, confirm both the existing /dev and /exec links deny access. Also check in a signed-out profile. If the app can be opened as a non-owner, stop, keep the confidentiality gate off, and inspect the deployment (execute as owner, access Only myself) and owner checks. Check the review spreadsheet, folders, original documents, and Apps Script project are Restricted and not shared with unintended accounts. No anonymous endpoint.
8. Only after positive owner and negative non-owner tests plus Drive permissions pass, edit the existing Script Property REVIEW_TENANTS_ENABLED to the exact string TRUE. Reload /dev in the owner profile. Repeat negative /dev and /exec checks. If anything fails, set it back to FALSE, close the portal, and investigate.
9. Verify every screen below. Do not update the existing /exec deployment yet; its older version may remain active. Once approved, use Manage deployments to update the same deployment to a new version with Only myself access; repeat tests before operations.

## Acceptance checks

- Dashboard loads historical chart and confidential overview automatically. Fiscal year starts September; missing periods remain missing. Hover, focus or tap a bar; expand numeric detail. Change property, fiscal year and period.
- Contract monitor includes dates through three calendar months from Tokyo today and overdue checked records; deadline is one calendar month before expiry, with month-end clamp. A March 31 expiry has February 28 deadline in a non-leap year; February 29 in leap years. Renewal completion is not known. Click Details to filter the registry.
- Properties and Contracts show room numbers, original register names, vacancies, expiry and renewal deadlines, and document links. Search by room/name/contact; review discrepancies. Names are register spellings, not silently corrected. Compare to original contracts.
- Utilities display separate supplier charges, tax, usage dates, excluded duplicates and water evidence. Absence of a water record is not an approved skip.
- Billing: select December 2026 for CHOKO/HIKARI Dec 31, January 2027 for Bamboo Jan 10 (Feb rent, Dec utilities). Calculate candidates. Historical billing cycle is not altered. Bamboo base rent and management candidates only for checked full-period terms; all blocked, no output invoice or saved draft.
- Payments: prior billed amounts and owner-confirmed initial move-in charges, not bank-reconciled. Preview a received amount and difference. No persistence, adjustments or matching.
- Settlements: actual historical departures, not paid or finalized. All pending calculation/approval. No real edits.
- Documents: searchable file register and private original links; print in Drive. No files moved or mail processed.
- Settings > Open developer tests: preserved synthetic flows, separate pilot database. Exit to review. No confidential input into synthetic tools.
- Monthly closing, mail and review controls show pending requirements; no live issuance/email.

## Unresolved / controls

No production data writes, live invoice issue, PDF generation for real charges, email sends, triggers, bank matching, OCR or automatic filing. This package is a review integration, not a production billing engine. Existing synthetic calculation and document features remain in developer mode only. Final amounts need approved historical occupancy by room and days including new arrivals/departures, both supplier power components, CHOKO water decision and allocation rounding, tax rounding and Japanese invoice treatment, advance rent reconciliation, HIKARI terms, and bank receipt evidence. Past printed invoices remain historical evidence, not recomputed. Profit and cash are unknown until accounting reconciliation. The pilot access checks are manual and must be repeated after deployment. No paid service needed for this code.

## Verification performed before commit

JavaScript syntax checked for Code.gs and every Portal.html script block; pure calendar/issue-date fixtures executed. Live Apps Script owner deployment, browser behavior, negative access checks, data permissions, and end-to-end reconciliation still require Jeff's verification.
