# Stage 03: private owner-only pilot (v0.5)

Use the existing SASAYA_Operations_Backend project, signed in as the dedicated Sasaya account. Check that the Drive folder and database are Restricted, and that the Apps Script project has no other editors. Do not create a new project or rerun initializeSasaya. The existing script properties retain the database ID.

1. Open Code.gs. Replace its contents with backend/pilot/Code.gs (GitHub Raw). Restore the OWNER placeholder to your dedicated account email locally. Never commit that edited file.
2. Click + beside Files, choose HTML, name it Portal (Apps Script adds .html). Replace the entire generated contents with backend/pilot/Portal.html (GitHub Raw). Save both files.
3. Run verifyPrivatePilot in the editor. If asked, authorize only the expected Google account, Drive/Sheets and identity permissions. Expected: PILOT READY: 20 tables; synthetic test state NONE (or A/B on repeat). If error, stop; do not initialize again.
4. Click Deploy > Test deployments > select Web app. Open the /dev URL while signed in as owner. This URL is for project editors only. No New deployment, no Anyone access, no sharing.
5. Confirm the panel reads Connected / 20 tables / NONE. Press Save synthetic test A, then Reload database. A must still appear. Press Save synthetic test B and reload the page: B must persist.
6. Open the private spreadsheet Parties tab. Exactly one PILOT-STAGE03-TEST record should exist, marked PILOT_TEST. AuditLog should contain PILOT_WRITE_INTENT and PILOT_WRITE_VERIFIED for each change. Do not populate real records.
7. Switch language to English/Japanese and review the original sections. The existing interface remains demo-only, all other edits are session-only. Do not issue real invoices or send emails.
8. In a separate browser profile signed out or with a different Google account, test the /dev URL. It must deny access; do not add that account as editor. Never paste the private URL or IDs into GitHub or public chat.

Security: owner identity is checked using both active and effective user; blank identity fails closed. The pilot server returns only connection status, schema table count and the predefined test variant. No generic query, real-record write, anonymous endpoint or external calls. Test actions are locked and revision checked. Audit intent and completion are separate because Sheets is not transactional. Keep the synthetic record until pilot cleanup is agreed. Public demo unchanged. No new fixed costs expected, subject to Google quotas. Live billing, document extraction and staff access are not connected yet.

Rollback: close the test URL and restore the original Code.gs from backend/Setup.gs (restore the owner locally); retain database/script properties. Do not delete the database. 
