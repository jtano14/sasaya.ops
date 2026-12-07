# Stage 04A — fixed synthetic contract register

Access restriction check deferred at owner request; no real data. Retain existing owner-only deployment, DB_ID and ROOT_ID. No new database or subscriptions.

1. In the existing Apps Script project replace Code.gs with backend/pilot/Code.gs. Replace OWNER placeholder locally with the dedicated Sasaya account. Replace Portal.html with backend/pilot/Portal.html. Save both. Do not run initializeSasaya again.
2. Run verifyPrivatePilot; expect 20 tables and existing Stage 03 record. Open the existing /dev URL in a browser profile signed into only Sasaya.
3. Open Properties or Contracts & tenants, choose All properties or Bamboo. Click Reload records. Expect 14 missing records on a fresh pilot. Click Register two synthetic contracts. Expect zero missing records and two rows (BAM-202 single, BAM-203 double). Reload and refresh, then reload records again. Verify counts and amounts persist; repeat registration button disabled.
4. Sheets: Parties adds 3, Contracts adds 2, Occupancy adds 3, MoveInCharges adds 6. AuditLog records INTENT and VERIFIED for each. Registration 200000, advance rent 42500, management 23100 or 46200, all unconfirmed. Stage 03 record remains unchanged.
5. After tests, Deploy > Manage deployments > edit existing deployment > New version; preserve owner-only access and existing execution identity. Deploy; use existing exec URL. Never enable anonymous access. Verify the same records via exec.

Only the new register panel and Stage 03 connection test persist; all other screens remain independent synthetic demos. No real personal data, editable live contract records, payment confirmation, issuance, or emails yet. No changes to schema. Conflicting fixtures or existing contracts on test units block writes. Interrupted writes can be resumed by reloading and registering missing fixed fixtures. Audit log may contain unmatched intent following interruption; inspect before live use. Syntax and fixture counts checked outside Apps Script; deployed tests pending.
