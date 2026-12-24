# Stage 07: private historical review reporting

This is a read-only reporting pilot. It does not activate real tenant records, calculate legal/accounting profit, issue invoices, email, or move documents. Keep the owner-only deployment and existing DB_ID unchanged.

1. Sign in to the dedicated SASAYA Google account in a separate browser profile/private session.
2. Open the existing SASAYA_Operations_Backend Apps Script editor. Save a private backup of the currently installed Code.gs and Portal.html.
3. Replace Code.gs with backend/pilot/Code.gs from main. Restore the OWNER placeholder to the dedicated account email locally. Never commit that email or any spreadsheet ID to GitHub.
4. Replace Portal.html with backend/pilot/Portal.html from main. Save.
5. In Project Settings (gear) > Script properties, add REVIEW_DB_ID with the spreadsheet ID copied privately from the FY2026_REVIEW workbook URL (between /d/ and /edit). Do not change DB_ID. Do not share the workbook or deployment publicly.
6. Run verifyStage07 in the editor. Expected: STAGE07 READY and aggregate row count; configuration absent or incorrect must fail closed.
7. Deploy > Test deployments > Web app; open the existing /dev URL as the dedicated account. Leave the deployment owner-only.
8. Open Dashboard or Management reports, click Load historical data. Switch periods and property filters. Check that September–August fiscal ordering is correct, unobserved and incomplete months show N/A, and unmatched prior-year comparisons are blank. Compare totals against REVIEW_MonthlyMetrics. Test Japanese and English and mobile.
9. Do not replace the /exec deployment until the owner verifies results. Continue using existing Excel workflow for actual issuance. Confirm unauthorized account is blocked in an isolated browser session.

Data basis: external invoice face gross by labeled billing cycle, excluding internal allocations; supplier electricity and water mapped to corresponding billing cycle. The review table preserves missing values and does not report accounting revenue, cash collections, full expenses, profit or monthly occupancy. Prior-year comparisons match only months with both years' data. Do not add real data to the public repository. Documents remain in migration until reviewed, duplicates and missing bills resolved, references verified and archive transfer approved.
