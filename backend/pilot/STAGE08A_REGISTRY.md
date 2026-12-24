# Stage 08A: actual property and tenant review

This is a **read-only migration review**, not production. Stage 07 reporting and all isolated synthetic tests stay in place. No actual billing, renewal, settlement, payment or document modifications occur.

## Install and verify before enabling

1. Sign in only to the dedicated SASAYA Google account in a separate browser profile or private session.
2. Open the existing Apps Script project. Save a private backup of the installed Code.gs and Portal.html. Do not commit backups containing the owner address or IDs.
3. Replace Code.gs and Portal.html with the versions under backend/pilot on main. In Code.gs restore the OWNER placeholder locally to the dedicated account. Save both files.
4. Leave DB_ID, ROOT_ID and REVIEW_DB_ID unchanged. In Project Settings > Script properties, do not add REVIEW_TENANTS_ENABLED yet (if already present, set it to FALSE).
5. Run verifyStage08A in the Apps Script editor as owner. It logs counts only, schema and safety checks; no confidential identifiers or names. Expected: STAGE08A READY ... Read only. Confidential view disabled.
6. Deploy > Test deployments > Web app. Copy the existing /dev URL. Open it signed in only as the owner. Verify Stage 07 graphs still work; Properties and Contracts & Tenants show actual review with Load/Reload actual records, and after clicking it, Confidential view disabled.
7. In a separate private window or browser profile with only a non-owner Google account signed in, paste the same /dev URL without a /u/N segment or tracking query. Verify access denied or sign-in refusal; ensure the owner is not logged into this session. Also test existing owner-only /exec with non-owner; keep that deployment unchanged. An owner page appearing for the wrong account is a blocker; do not proceed. A generic Google account routing error alone is not definitive; verify the active account and denial. Confirm workbook and source files are restricted; no anonymous sharing.
8. Only after owner and negative-access checks pass, add script property REVIEW_TENANTS_ENABLED = TRUE (uppercase). This is a second gate, not a substitute for authentication. Run verifyStage08A again. Expected: confidential view enabled.
9. Refresh /dev, open Properties, click Reload actual records. Check the room register, vacancy, evidence links, totals and flags against the private review workbook. Test Contracts & Tenants, search and property filters, Japanese/English, and mobile. Switch to synthetic tests explicitly, then return to actual review. Test that reload failure shows no synthetic fallback.
10. Keep /exec on the previous owner-only version until acceptance is recorded. To disable actual access at any time, set REVIEW_TENANTS_ENABLED to FALSE; reload/close existing sessions. For rollback, restore both backed-up files and leave the gate disabled.

## Data semantics
- Actual records come only from REVIEW_Bamboo, REVIEW_ContractEvidence, REVIEW_FeeEvidence, REVIEW_MoveInCollections, REVIEW_Choko, REVIEW_InvoicePDF and REVIEW_Status in the separately configured review workbook. No actual data enters the pilot database or public repository.
- Term and charge checks compare signed-evidence fields against legacy register. Names are legacy spellings; handwritten contact candidates are not verified. Occupancy is the dated source snapshot, not live occupancy. Departure history is separately labeled under review; overlaps are flagged.
- Renewal notice target expiry minus 30 calendar days; warning red at 45 days or fewer, as of Japan time. This is not dispatch or renewal.
- Historical fee totals use reconciled candidates, not superseded print totals. Owner-confirmed paid status is not bank reconciliation. Advance payments require invoice reconciliation; no automatic charging, corrections or ledger writes.
- CHOKO is a legacy billing-account register, with the internal allocation shown separately. It does not establish occupancy or contract dates. HIKARI is an external past-invoice account summary, not a signed lease register.
- Missing evidence and conflicts are flagged; original links are restricted Drive links only. The UI does not change Drive permissions or move any files.
- Other operational modules remain demonstrations; historical reports are read-only. No production use or external financial communications until later approval.

## Verification completed in development
Full server and client JavaScript syntax parsed. Mocked read-only registry validated against private source data; denial, disabled gate, wrong environment, duplicate room and schema rejection tested. Client smoke tested for actual screens, bilingual labeling, filters, search and synthetic toggle. Live Google authentication and visual acceptance remain owner tests.
