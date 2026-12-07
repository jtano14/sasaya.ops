# Google backend pilot bootstrap

1. Sign into the dedicated Sasaya Google account in a separate browser profile. Check the account avatar first.
2. Open https://script.google.com/ and choose New project. Name it SASAYA_Operations_Backend.
3. Copy the entire contents of Setup.gs (use Raw on GitHub) into Code.gs in the editor.
4. Replace REPLACE_WITH_SASAYA_GOOGLE_EMAIL with your dedicated Google email locally; never commit the edited script to GitHub.
5. Save. Select initializeSasaya in the function selector and click Run. Read Google's permission prompt and authorize only if the correct account/project is shown. This needs Drive and Sheets permissions to create resources. No Gmail permission is required by this bootstrap.
6. Open Execution log: it returns your private database and folder links. Then select verifySasayaSetup and run it. Confirm 20 tables and the folder structure in Drive.
7. Keep all new resources Restricted, not Anyone with the link. Do not paste private spreadsheet IDs or URLs into public GitHub. No deployment, triggers or sharing yet.

The UtilityCycle table stores the expected and confirmed water decision independently of the supplier bill, including delayed bills. MoveInCharges tracks initial registration, advance rent and management charges. The Incoming Documents folder has property-specific intake folders. No automated extraction is installed yet.

The initializer uses script properties and a lock to remember root/database IDs and avoid duplicating sheets or overwriting existing rows on rerun. If an initialization fails, inspect logs and the created files before retrying. It seeds only pilot properties, unit placeholders and settings; no actual tenants or approved rates. The default blank spreadsheet tab may remain.

Production security gate: test owner-only access first; design and test individually authenticated staff permissions before sharing live data. No anonymous web app deployment or public data endpoints. In particular, a public Pages frontend is not an authorization mechanism. Verify financial calculations against source documents in the private environment.
