Proposal Automation Starter Kit

Files:
- Proposal Pricing Workbook.xlsx
- Proposal Pricing Template.docx

How to use:
1. Open the Excel workbook.
2. Add site rows on the Site Pricing Data sheet.
3. Enter up to six pricing item labels and prices.
4. Pick the site on Pricing Block Output cell B3.
5. Copy the pricing block into the Word proposal, or use the Word Placeholder Map sheet as a field map for automation.

Placeholders intentionally left blank:
- [[SITE_NAME]]
- [[CLIENT_NAME]]
- [[PROPOSAL_TITLE]]
- [[PREPARED_BY]]
- [[PROPOSAL_DATE]]
- [[SCOPE_OF_WORK]]
- [[OPEN_ITEM_1]] through [[OPEN_ITEM_3]]

Important:
This starter kit does not alter existing proposal documents. Once those files are available,
the placeholder map can be adapted to their exact labels, bookmarks, or content controls.

Automation added:
- Fill Proposal From Excel - PowerShell Only.ps1 reads the workbook through Microsoft Excel, replaces Word placeholders directly inside a new .docx copy,
  and saves the filled proposal in Generated Proposals.
- This PowerShell-only runner does not require the user to know or install Python.
- Right-click Fill Proposal From Excel - PowerShell Only.ps1 and choose "Run with PowerShell", or open PowerShell in this folder and run:
  .\Fill Proposal From Excel - PowerShell Only.ps1

Legacy/helper files:
- fill_proposal_from_excel.py and Run Proposal Fill.ps1 were early helper versions. Use the PowerShell-only runner above for the friend-facing workflow.

Current automation rules:
- If you press Enter without typing a site name, the first site row in Excel is used.
- The original workbook and Word template are not changed.
- Filled documents are saved in:
  Generated Proposals

Placeholders replaced by the script:
- [[SITE_NAME]]
- [[PROPOSAL_DOCUMENT_NAME]]
- [[CLIENT_NAME]]
- [[PROPOSAL_TITLE]]
- [[PROPOSAL_DATE]]
- [[PREPARED_BY]]
- [[ITEM_1_LABEL]] through [[ITEM_6_LABEL]]
- [[ITEM_1_PRICE]] through [[ITEM_6_PRICE]]
- [[SUBTOTAL]]
- [[NOTES]]
