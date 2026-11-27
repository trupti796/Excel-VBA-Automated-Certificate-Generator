# Automated Certificate Generator Using Excel VBA

## Project Overview

The Automated Certificate Generator is an Excel VBA-based automation solution that generates individual PDF certificates for multiple candidates using a predefined Microsoft Word certificate template.

The application reads candidate information from an Excel worksheet, dynamically replaces placeholders in the Word template, and exports a separate PDF certificate for each candidate.

This solution eliminates repetitive manual certificate creation and saves time when generating certificates in bulk.

## Features

- **Dynamic Word Template Selection:** Select an existing Word certificate design using a file dialog.
- **Destination Folder Selection:** Choose the folder where generated PDF certificates will be stored.
- **Automated Data Retrieval:** Read candidate information directly from Excel.
- **Placeholder Replacement:** Dynamically populate candidate name, date, and certificate ID in Word textboxes.
- **Bulk PDF Generation:** Generate individual PDF certificates for multiple candidates.
- **Automatic File Naming:** Save certificates using Candidate ID.
- **Error Handling:** Track successful and failed certificate generations.
- **Summary Report:** Display the total number of candidates processed and PDFs generated.

## Technologies Used

- Microsoft Excel
- Excel VBA (Visual Basic for Applications)
- Microsoft Word Automation
- PDF Export Automation

## Excel Data Structure

The Excel worksheet contains the following columns:

| Column | Field |
|---|---|
| A | Candidate ID |
| B | Candidate Name |
| C | Date |
| D | Certificate ID |

Example:

| Candidate ID | Candidate Name | Date | Certificate ID |
|---|---|---|---|
| 1001 | Rahul Sharma | 27-11-2026 | CERT001 |
| 1002 | Priya Patil | 27-11-2026 | CERT002 |
| 1003 | Amit Kumar | 27-11-2026 | CERT003 |

## Word Certificate Template

The Word document contains three dynamic placeholders:

- `<<CANDIDATE NAME>>`
- `<<DATE>>`
- `<<CERTIFICATE ID>>`

The VBA macro replaces these placeholders with the corresponding candidate information.

## How to Use

1. Open the Excel workbook containing candidate details.
2. Press `ALT + F11` to open the VBA Editor.
3. Import or paste the certificate generator VBA code.
4. Save the workbook as an Excel Macro-Enabled Workbook (`.xlsm`).
5. Run the `Generate_Candidate_Certificates` macro.
6. Select the Word certificate template.
7. Select the destination folder.
8. Wait for the macro to process all candidate records.
9. Find the individual PDF certificates in the selected folder.

## Output

Each candidate receives a separate PDF certificate.

Example:

```text
1001_Certificate.pdf
1002_Certificate.pdf
1003_Certificate.pdf
```

## Requirements

- Microsoft Excel (Windows Desktop)
- Microsoft Word installed on the system
- Excel workbook containing candidate details
- Word certificate template with the required placeholders

## Learning Outcomes

Through this project, I explored:

- Excel VBA programming and automation.
- Reading and processing Excel worksheet data.
- Automating Microsoft Word using VBA.
- Working with Word textboxes and dynamic placeholders.
- Automating PDF generation.
- File and folder selection using VBA dialogs.
- Error handling and automation workflows.

---

**Project Type:** Office Automation | Excel VBA | Productivity Automation
