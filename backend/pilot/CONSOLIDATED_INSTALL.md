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


## Portal usability revision

Replace both files (same paths, current main), restore the local OWNER placeholder, save, and run verifySasayaConsolidated. Keep the existing Script Properties and confidential access configuration unchanged. Refresh the owner-only /dev portal; no new deployment is necessary.

- Dashboard and normal workspaces: connection-test panel hidden. Settings contains it; synthetic workflows remain available via Open developer tests.
- Bamboo names: transliterate the private Kana 1/2 columns at runtime. English spellings are reading-based candidates, not identity-document spellings. Missing or unsupported readings fall back to Japanese. Readings without separators remain a single token. Search accepts Japanese and romanized names. No resident names in the source commit.
- Properties: Contract and Registration original links. Contracts & Tenants: same links, plus Contacts and Move-in charges modal. Room and resident columns remain fixed while scrolling horizontally. Flags remain visible.
- Departure history: Invoice sent (test) -> Close -> closed test list; Reopen/Reset restores pending. These controls store only a hashed departure-record key and TEST state in a separate Script Property, OPS_SETTLEMENT_TEST_V1, with owner and confidential gate checks and lock-protected transitions. No email, invoice issuance, actual settlement closure, or original database changes. Close/reopen requires testing in /dev. To reset a record, use its Reopen/Reset button; do not delete other Script Properties.
- Supplier bills retain original printed tax. A separate 10% included-tax candidate is shown where gross and type support it. Monthly billing includes manual allocated utility gross preview; total gross divided by 11, whole yen rounded down once on the aggregate, net = gross minus tax. The floor rule is provisional pending Sasaya confirmation. The preview does not apply the utility tax formula to rent or common fees, change approved amounts, or calculate actual utility allocations.
- Verify the Japanese/English toggle, horizontal scroll at desktop/mobile widths, popup open/close, original-document links, sent/close/reopen test workflow across refresh, and included-tax example gross 11,000 -> tax 1,000. Do not issue actual invoices.

### Consolidated operational review update
Install both `Code.gs` and `Portal.html` from this folder together. Preserve the existing owner constant (local only) and all existing Script Properties. No additional property setup necessary. Save, run `verifySasayaConsolidated` in the editor, refresh the private /dev tab in the dedicated-account browser profile. Do not redeploy /exec until the owner verifies the private /dev version.

- December historical rows display original invoice totals and separately checked lines from the private REVIEW_InvoiceLines table. Other historical cycles display original totals; unverified line components stay blank. Historical issued cycles are not regenerated using prospective schedules. Hikari source classification is other, not assumed rent.
- Active REVIEW_UtilityPDF excludes duplicates; archived rows are preserved in REVIEW_UtilityDuplicates. Original PDFs remain untouched. Automatic supplier included-tax previews are reference values, not replacement printed taxes. Bamboo draft candidate utility uses matching power periods and occupancy overlap; missing or conflicting evidence stays provisional. CHOKO allocation still requires water-cycle/rounding approval.
- Test reconciliation: enter actual received amount for review, Confirm (test), refresh, verify confirmed state. Billed minus received is next-cycle candidate (positive charge/negative credit). Reset reverses only test state. No automatic posting across occupants; manually verify same billing party before approving future adjustment.
- Test settlements: use Review settlement; enter explicitly verified amounts (or explicit 0), including verified unused prepaid rent refund, common fee paid, utility due, and signed extras. Common fee candidate uses occupied calendar days and ceiling; positive net charge / negative net refund. Green means both power types cover departure date AND owner explicitly reviewed all documents/payments/liability; not actual settlement approval. Sent/Close only update test status. Reset test amounts separately. No real financial records are modified, and no invoices/emails sent. Test state in Script Properties is private.
- Reports: distribution uses external billed gross by property/account, line-source totals only for fully checked cycles; January estimate uses December run-rate, not live draft. Documents is the original PDF archive. Email intake is hidden from daily navigation; future OCR remains disabled.
- Verify compact sticky table on desktop/mobile, December actual and January pending columns, property tax preview and report pie, archived duplicate absence, positive/negative payment adjustment and reset, settlement evidence guard and reset. Confirm owner-only access, private Drive sharing, and no issuance/mail. Before production, approve tax rounding, room-day history, advance matching, final settlement rules, Choko utility cycle/water and account identity, and accounting classification.


### Consolidated interface refinements (2026-12-24)
- Replace both backend/pilot/Code.gs and Portal.html, preserve the owner constant and all Script Properties, save, run verifySasayaConsolidated, and refresh the private /dev URL. No live deployment or sending.
- Properties is consolidated into Contracts & tenants; old navigation routes redirect to that tab. One resident per line; review flags are accessible in the Contacts popup, not the register. Private tenant kana data remains outside GitHub.
- Forecast totals reject missing/nonfinite amounts. Signed rates can be shown as conditional renewal projections for an expired term; overlap remains marked and all new invoices remain blocked. No renewal or financial posting is inferred.
- Settlement draft schema v2 permits up to ten signed lines per category, each with month and description. Departure-month common fee paid and automatic proration retain existing logic; other months are signed adjustments. Old test drafts remain readable and their nonzero adjustments are carried into the editor with months to be confirmed. Review checkbox invalidates on edit. No actual settlement issued.
- Payment test status is explicit. Prefill unconfirmed received amounts with billed gross; Confirm records the amount, then Confirmed badge and separate Correct action. No amount is treated as received without confirmation. Adjustments remain test-only, pending same-party matching.
- Billed gross distribution and billed charge sources share local month/property controls independent of the historical performance chart. Defaults are selected month on first visit and all properties.
- Verify the names and one-line-per-resident rendering, compact contract table, February rent forecast with renewal conditions, blank/missing values, multiple settlement lines and saved totals, prefilled/confirmed/corrected payments, independent report filters. Re-run owner-only access and keep issue/email disabled.


### Operational layout and settlement preset update
- Sticky language header, dashboard card spacing, and no repeated private review banner in the normal private portal. Safety state remains visible in Settings and in operational status text. Developer warnings remain.
- CHOKO historical account aliases resolve by legacy register account number, display Japanese names without translation, and fall back to the original code if mapping is missing/ambiguous. Display only; historical keys, totals and original PDFs are unchanged. Verify the legal name of the final account against the contract before issuing future invoices.
- Settlement preset shows prorated common fee, final power candidate if paired dates match and no known occupancy overlap, and room-level prior invoice references. Outstanding utility must be explicitly selected after checking billing and liability. Paid amounts and prepaid refunds cannot be inferred from issued invoices or test payment status. Departure intake/OCR is not active. Save a reviewed test draft and reopen to print a watermarked specimen; editing invalidates print eligibility. No live issuance.
- Confirm and Undo appear side by side in Payments. Undo opens an existing confirmed test entry and preserves the previous amount temporarily in the input for correction; no bank record or invoice changes. Reconfirm manually.
- Sample print seal uses vermilion #EB6101 and is explicitly marked sample. No authentic stamp is embedded; a privately stored approved seal asset and issuance controls are required for real documents. Existing PDF evidence is unchanged. Print in color.
- Install both source files together as above, run verifySasayaConsolidated, then test the dashboard scroll, CHOKO historical labels, settlement preset and test printing, payment undo/reconfirm, and synthetic invoice sample print.

### Renewal billing and invoice draft preview
- Owner-approved rule: one-time registration, initial-month rent and common fee belong to the new tenancy/move-in workflow only. Continuous tenancy renewal never repeats the registration fee. The recurring monthly register calculates rent, common fee and applicable utility charges; registration is explicitly zero. Do not interpret an expired term as proof of renewal or infer a payment. Existing signed rates are conditional forecasts pending renewal confirmation. Occupancy overlap and paid-advance reconciliation remain separate checks.
- Monthly Billing restores individual **Preview** and property-level **Batch preview / Print**, from actual private draft candidates. Select the pages in the batch preview and use Print selected / Save PDF. CHOKO internal allocations have individual review previews but are excluded from external batch printing. Prior issued invoices continue to use the original archived PDFs, not newly generated copies.
- Preview is a review-only Japanese document, with a prominent not-for-issue watermark. Pending utility or current charge amounts remain unconfirmed rather than guessed; Bamboo may show a provisional subtotal excluding pending utilities. No issue number, official seal, payment instructions, live issuance, or email action. Vermilion #EB6101 sample seal only, until the approved real seal is stored privately and a final approval/issuance workflow is implemented. 
- Management reports hide the top workspace month/property filters only on the normal reports page. Historical performance and billed distribution retain their own relevant filters; billed charge sources and forecast property scope follow the distribution's property selection. Other workspaces retain their month/property controls.
- Replace both Code.gs and Portal.html, preserving the local owner constant and all Script Properties. Run verifySasayaConsolidated, refresh the private /dev portal, verify projected recurring amounts, individual preview, selected-page batch print (draft only), and report filters. No /exec redeployment until owner acceptance.
