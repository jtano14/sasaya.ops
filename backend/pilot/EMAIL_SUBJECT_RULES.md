# SASAYA email intake conventions (planned)

Status: approved direction for later implementation; not active. No Gmail triggers or OCR enabled in Stage 04.

Send PDF attachments to the dedicated SASAYA operations mailbox. Subject identifies property and document type; body may be blank. Prefer one PDF per document, and only one property and document category per email. Do not include resident names, phone numbers or bank details in subjects.

| Subject example | Property | Type |
|---|---|---|
| BAMBOO 電気代 | BAM | ELECTRICITY |
| BAMBOO 水道代 | BAM | WATER (if applicable) |
| CHOKO 電気代 | CHO | ELECTRICITY |
| CHOKO 水道代 | CHO | WATER |
| 契約書 202 | BAM | CONTRACT_NEW |
| 契約更新 203 | BAM | CONTRACT_RENEWAL |
| 退去報告 214 | BAM | DEPARTURE |
| 精算 214 | BAM | SETTLEMENT |
| 入金報告 | Unassigned until matched | PAYMENT_REPORT |

Allow optional BAMBOO prefix on contract/renewal/departure/settlement subjects. Normalize Unicode width, letter case and whitespace; require valid room number for room workflows. Payment report may optionally specify property. Unrecognized subjects, mixed categories, invalid rooms and conflicts go to review, never guessed. Verify supplier account mapping privately; handwritten property marks are supplementary. Two electricity types are distinguished from verified supplier bill fields, not guessed. CHOKO water expectation uses the prior approved billing cycle, with explicit override for late bills.

Planned flow: Gmail intake -> private Drive original -> duplicate hash check -> OCR/text extraction -> structured draft -> operations review -> approved database record -> deterministic billing. Preserve original and audit trail. No automatic issue or payment; no live data until access tests and calculations are verified. Gmail labels and Drive placement are later implementation; Apps Script handles routing and scheduling, Google OCR is to be validated with samples. No paid API assumed.
