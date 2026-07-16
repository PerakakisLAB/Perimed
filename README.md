# PERIMED Sample ID Checker

A self-contained browser-based tool for checking whether sample identifiers in a PERIMED Excel workbook are unique.

The application reads an Excel workbook directly in the browser, locates the sample ID column, and reports every duplicated non-empty ID together with the corresponding Excel row numbers and available sample metadata.

## Main purpose

The checker is intended to identify cases in which the same value in the **`Proben ID`** column has been assigned to more than one row.

It is designed for a quick data-quality check before a PERIMED workbook is imported, shared, archived, or used for downstream analysis.

## Features

- Opens `.xlsx` and `.xlsm` Excel files.
- Automatically selects the worksheet named **`Proben`** when available.
- Allows another worksheet to be selected manually.
- Searches the first 80 worksheet rows for the sample ID header.
- Detects duplicate sample IDs.
- Reports the Excel row number for every duplicate occurrence.
- Displays associated metadata when matching columns are available:
  - Study ID
  - Sample type
  - Collection date or time
  - Aliquot date or time
  - Original sample ID cell value
- Treats IDs as equivalent regardless of:
  - Uppercase or lowercase spelling
  - Spaces, tabs, or line breaks inside the ID
- Counts empty sample ID cells without treating them as duplicates.
- Provides summary statistics for the selected worksheet.
- Supports filtering the displayed duplicate table.
- Copies the duplicate report to the clipboard.
- Exports duplicate results as a CSV file.
- Provides a print-friendly report.
- Performs all processing locally in the browser.
- Does not upload the workbook to a server.
- Does not require installation, a web server, or an external JavaScript library.

## Files

```text
PERIMED_Sample_ID_Checker.html
README.md
```

The entire application is contained in `PERIMED_Sample_ID_Checker.html`.

## How to use

1. Save `PERIMED_Sample_ID_Checker.html` on your computer.
2. Open the file in a current web browser.
3. Drag the PERIMED Excel workbook into the upload area, or click the upload area to select it.
4. Wait for the workbook to be read.
5. Confirm the selected worksheet.
   - The application selects **`Proben`** automatically when that worksheet exists.
   - Otherwise, it selects the first worksheet.
6. Review the result.

When duplicate IDs are present, the application displays:

- The normalized duplicate ID
- The occurrence number
- The original Excel row
- The study ID, when available
- The sample type, when available
- The collection date or time, when available
- The aliquot date or time, when available
- The original cell value

Use the available controls to:

- Filter the displayed table
- Copy the report
- Download the report as CSV
- Print the result
- Select another worksheet
- Open another workbook

## Expected workbook structure

The checker does not require the header row to be the first row of the worksheet. It searches the first 80 rows for a recognized sample ID header.

### Recognized sample ID headers

Header matching ignores capitalization, spaces, punctuation, and German diacritics.

The following normalized header names are recognized:

- `Proben ID`
- `Probe ID`
- `Sample ID`
- `Sample Identifier`
- `Proben Identifier`

For example, `Proben-ID`, `proben id`, and `PROBEN ID` are treated as equivalent.

### Optional metadata columns

The checker also attempts to locate the following columns.

#### Study or participant ID

Recognized normalized forms include:

- `Studien ID`
- `Study ID`
- `Patient ID`
- `Participant ID`

#### Sample type

Recognized normalized forms include:

- `Probenart`
- `Sample Type`
- `Specimen Type`

#### Collection date or time

Recognized normalized forms include:

- `Entnahmedatum`
- `Collection Date`
- `Collection Datetime`
- `Entnahmezeit`

#### Aliquot date or time

Recognized normalized forms include:

- `Aliquotierungsdatum`
- `Aliquot Date`
- `Aliquoting Date`

The optional columns are included in the duplicate report only when they are found.

## Duplicate matching rules

Before comparison, every sample ID is normalized by:

1. Converting it to text
2. Removing all whitespace
3. Converting it to uppercase

Therefore, the following values are considered the same ID:

```text
BBD700056034
bbd700056034
BBD 700056034
 BBD700056034
```

The report retains the original cell value so that hidden spaces or capitalization differences can still be inspected.

### Empty cells

Rows containing other data but no sample ID are counted as rows with an empty ID.

Empty IDs are **not** grouped together and are **not** reported as duplicates.

### Completely empty rows

Completely empty worksheet rows are ignored.

## Result summary

For each analysis, the checker reports:

| Metric | Meaning |
|---|---|
| Data rows | Non-empty rows below the detected header |
| Filled IDs | Rows containing a non-empty sample ID |
| Unique IDs | Number of distinct normalized sample IDs |
| Duplicate IDs | Number of IDs occurring more than once |
| Affected rows | Total number of rows containing duplicated IDs |

The number of affected rows includes every occurrence of a duplicated ID, including its first occurrence.

## Status interpretation

### PASSED

A result of **PASSED** means that every non-empty normalized sample ID appears only once in the selected worksheet.

### Duplicates found

When duplicates are found, each occurrence is listed in the table. Rows belonging to the same duplicate ID are grouped together.

The checker also contains a project-specific notice for sample ID:

```text
BBD700056034
```

When this ID is duplicated, the report explicitly identifies it as the known `PERIMED-015` issue and lists the affected Excel rows.

## Export options

### Copy report

Copies the complete duplicate report as tab-separated text. It can be pasted directly into Excel or another spreadsheet application.

### Download CSV

Downloads the complete duplicate report as a UTF-8 CSV file with:

- A byte-order mark for improved Excel compatibility
- Semicolon-separated columns
- Quoted values
- A filename based on the source workbook

Example output filename:

```text
PERIMED_duplicate_sample_IDs.csv
```

### Print

Opens the browser print dialog using a simplified print layout. Upload controls and other interactive elements are hidden in the printed version.

### Filtering behavior

The search field filters only the rows displayed in the browser table.

The **Copy report** and **Download CSV** actions export the complete duplicate report, not only the currently filtered rows.

## Privacy and data handling

The checker processes the workbook entirely on the user's computer.

- No workbook data is uploaded.
- No network request is required.
- No external analytics service is used.
- No external JavaScript dependency is loaded.
- The selected workbook is held only in the current browser page memory.
- Reloading or closing the page clears the loaded workbook from the application.

The original Excel file is read-only from the application's perspective. The checker does not edit or overwrite it.

## Browser requirements

Use a recent desktop version of one of the following browsers:

- Google Chrome
- Microsoft Edge
- Mozilla Firefox
- Safari

The browser must support:

- `File` and `ArrayBuffer` APIs
- `DOMParser`
- `TextDecoder`
- `DecompressionStream` with raw DEFLATE support

No internet connection is required after the HTML file is available locally.

## Supported Excel formats

Supported:

```text
.xlsx
.xlsm
```

Not supported:

```text
.xls
.csv
.ods
```

An `.xlsm` workbook can be read because it uses the modern Open XML container format. The checker does not execute, inspect, or modify VBA macros.

## Technical overview

An `.xlsx` or `.xlsm` file is a ZIP archive containing XML files. The application implements a small dependency-free ZIP and XML reader in JavaScript.

The processing sequence is:

1. Read the selected workbook as an `ArrayBuffer`.
2. Parse the ZIP central directory.
3. Locate `workbook.xml` and its relationship file.
4. Resolve worksheet paths.
5. Load the shared-string table when present.
6. Parse the selected worksheet XML.
7. Locate the sample ID header.
8. Normalize and group sample IDs.
9. Identify IDs assigned to multiple rows.
10. Render the summary and duplicate report.

The application uses browser-native decompression and does not depend on SheetJS, ExcelJS, or another third-party spreadsheet package.

## Important limitations

### Legacy Excel files

Old binary `.xls` workbooks are not supported. Open the file in Excel or LibreOffice and save it as `.xlsx` before using the checker.

### Header search range

The sample ID header must occur within the first 80 worksheet rows.

### Header naming

A header must match one of the recognized forms after normalization. A substantially different header name will not be detected automatically.

### Cell formatting

The checker reads stored worksheet values but does not parse the Excel style table.

Consequently, dates stored internally as Excel serial numbers may appear as numbers rather than formatted dates. This affects only the metadata shown in the report and not duplicate ID detection.

### Formula cells

For formula cells, the checker reads the cached value stored in the workbook. If Excel has not recalculated and saved the workbook recently, a cached formula value may be outdated.

### Password-protected or encrypted workbooks

Encrypted or password-protected Excel workbooks cannot be read.

### ZIP features

The built-in reader supports standard uncompressed entries and DEFLATE-compressed entries. Unusual ZIP compression methods are not supported.

### Very large workbooks

All processing occurs in browser memory. Extremely large workbooks may require substantial memory or may respond slowly.

### Scope of validation

The checker verifies duplicate sample IDs only. It does not validate:

- Whether an ID follows the expected PERIMED naming convention
- Whether study IDs and sample IDs have a valid relationship
- Whether dates are valid or chronologically consistent
- Whether required fields are complete
- Whether duplicate IDs occur across multiple separate workbooks
- Whether the workbook contains duplicated biological specimens under different IDs

## Troubleshooting

### “Please select an .xlsx or .xlsm file”

The selected file does not have a supported extension. Convert it to `.xlsx` or `.xlsm`.

### “The selected file is not a valid XLSX ZIP container”

Possible causes include:

- The file is damaged
- The file has the wrong extension
- The file is encrypted
- The file is an old `.xls` workbook renamed as `.xlsx`

Open and resave the workbook in Excel or LibreOffice.

### “Workbook metadata was not found”

The file does not contain the expected Office Open XML workbook structure or is corrupted.

### “No worksheets were found”

The workbook metadata was read, but no valid worksheet relationships were found.

### “The column ‘Proben ID’ could not be found”

Check that:

- The correct worksheet is selected
- The header occurs within the first 80 rows
- The header uses a recognized name
- The header cell is not generated only by an unsupported formula state

### Browser decompression error

Open the checker in a current version of Chrome, Edge, Firefox, or Safari. Older browsers may not support the decompression API required to read `.xlsx` files locally.

### Dates appear as numbers

This is expected when Excel stores the value as a date serial and formatting is applied through the workbook style table. Duplicate detection remains unaffected.

## Recommended quality-control workflow

1. Preserve an untouched copy of the original workbook.
2. Run the checker on the intended `Proben` worksheet.
3. Export the duplicate report.
4. Compare every duplicate occurrence with the biological sample records.
5. Correct the source workbook only after confirming which assignment is valid.
6. Save the corrected workbook under a new versioned filename.
7. Run the checker again.
8. Archive the final report together with the corrected workbook.

## Security note

Because this tool processes potentially sensitive research data, it should be distributed and stored according to the institution's data-protection rules.

Although the application does not transmit data, users should still:

- Use an approved computer
- Avoid opening sensitive files on public or shared computers
- Store exported reports securely
- Close the browser page after completing the check
- Follow institutional requirements for pseudonymized research data

## Maintenance

When modifying the HTML application, test at least the following cases:

1. A workbook with no duplicates
2. One ID repeated twice
3. One ID repeated more than twice
4. Multiple independent duplicate groups
5. IDs differing only by capitalization
6. IDs containing hidden or visible whitespace
7. Empty sample ID cells
8. A header located below the first worksheet row
9. A workbook without a `Proben` worksheet
10. An `.xlsm` workbook
11. A workbook using inline strings
12. A workbook using shared strings
13. A large worksheet
14. A worksheet without optional metadata columns
15. The known `BBD700056034` case
