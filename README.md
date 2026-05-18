# Proposal Automation Starter Kit

This starter kit generates a filled Microsoft Word proposal from pricing data stored in Microsoft Excel.

The workflow is intentionally simple for non-developers:

1. Enter site and pricing data in `Proposal Pricing Workbook.xlsx`.
2. Keep proposal placeholders in `Proposal Pricing Template.docx`.
3. Run `Fill Proposal From Excel - PowerShell Only.ps1`.
4. Choose the site name.
5. Review the generated proposal in `Generated Proposals`.

## Files

| File | Purpose |
|---|---|
| `Proposal Pricing Workbook.xlsx` | Excel workbook with site names, proposal fields, and up to six pricing lines. |
| `Proposal Pricing Template.docx` | Word proposal template containing placeholders such as `[[SITE_NAME]]` and `[[ITEM_1_PRICE]]`. |
| `Fill Proposal From Excel - PowerShell Only.ps1` | PowerShell runner that reads the workbook and creates a filled Word proposal copy. |
| `Generated Proposals/` | Output folder for generated proposal documents. |
| `README - Proposal Automation Starter Kit.txt` | Plain-text quick-start instructions. |

## Requirements

- Windows
- Microsoft Excel installed
- PowerShell
- Microsoft Word or a compatible `.docx` viewer/editor to open generated proposals

The PowerShell runner does not require Python.

## How To Use

1. Open `Proposal Pricing Workbook.xlsx`.
2. Go to the `Site Pricing Data` sheet.
3. Add or update a row for each site.
4. Fill in pricing item labels and prices.
5. Save and close the workbook.
6. Right-click `Fill Proposal From Excel - PowerShell Only.ps1`.
7. Choose **Run with PowerShell**.
8. Type the exact site name when prompted, or press Enter to use the first site row.
9. Open the generated `.docx` file in `Generated Proposals`.

## Supported Placeholders

The script replaces these Word placeholders:

- `[[SITE_NAME]]`
- `[[PROPOSAL_DOCUMENT_NAME]]`
- `[[CLIENT_NAME]]`
- `[[PROPOSAL_TITLE]]`
- `[[PROPOSAL_DATE]]`
- `[[PREPARED_BY]]`
- `[[ITEM_1_LABEL]]` through `[[ITEM_6_LABEL]]`
- `[[ITEM_1_PRICE]]` through `[[ITEM_6_PRICE]]`
- `[[SUBTOTAL]]`
- `[[NOTES]]`
- `[[SCOPE_OF_WORK]]`
- `[[OPEN_ITEM_1]]` through `[[OPEN_ITEM_3]]`

## Notes

- The original workbook and Word template are not changed by the runner.
- Generated proposals are intentionally ignored by Git so private client output is not committed by accident.
- The template can be customized as long as the placeholder names stay intact.

## License

MIT License. See `LICENSE`.
