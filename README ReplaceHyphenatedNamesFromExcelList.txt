README
Bulk Renaming Archaeological Features and Sites in Microsoft Word

PURPOSE
-------
This macro automates the renaming of archaeological features, sites, and other identifiers throughout a Microsoft Word document using a lookup table stored in Excel.

Instead of performing dozens of individual Find/Replace operations, the macro reads a list of old names and replacement names from Excel and updates the entire document automatically.

This is particularly useful when:
- Naming conventions change after report drafting.
- Site or feature IDs are corrected during QA/QC.
- Multiple identifiers must be updated consistently across a large report.
- The document contains 50+ name changes.

HOW IT WORKS
------------
The macro reads an Excel spreadsheet containing:

Column A = Old Name
Column B = New Name

Example:

Old Name              New Name
-------------------   -------------------
AAA-A1-S001-F0001     BBB-B2-S001-F0001
AAA-A1-S002-F0003     BBB-B2-S002-F0003

For each row, the macro searches the Word document for the old name and replaces it with the corresponding new name.

FORMATTING PRESERVATION
-----------------------
The macro performs plain-text replacements only.

This means that if a feature name appears:
- In bold
- In italics
- Underlined
- Within a Heading style
- Inside tables
- Inside footnotes
- Within custom paragraph styles

the replacement text will retain the existing formatting and style applied at that location.

Example:

Before:
AAA-A1-S001-F0001   (italicized)

After:
BBB-B2-S001-F0001   (still italicized)

PREPARING THE EXCEL FILE
------------------------
1. Create an Excel workbook.
2. Place the old names in Column A.
3. Place the new names in Column B.
4. Save the workbook as .xlsx, .xlsm, or .xls.

Example:

Column A             Column B
-------------------  -------------------
AAA-A1-S001-F0001    BBB-B2-S001-F0001
AAA-A1-S001-F0002    BBB-B2-S001-F0002
AAA-A1-S001-F0003    BBB-B2-S001-F0003

Optional header row:

Column A    Column B
--------    --------
Old Name    New Name

The macro will ignore this header row.

RECOMMENDED PREPARATION
-----------------------
Before running the macro:

1. Save a backup copy of the Word document.
2. Save and close any unnecessary files.
3. Sort the Excel spreadsheet by the length of the old names (longest first) if some identifiers overlap.

Example:

AAA-A1-S001-F0001A
AAA-A1-S001-F0001

This helps avoid partial replacements when one identifier is contained within another.

RUNNING THE MACRO (WINDOWS)
---------------------------
First-Time Setup

1. Open the Word document.
2. Press Alt + F11.
3. Select Insert > Module.
4. Paste the VBA code into the new module.
5. Close the VBA editor.

Run the Macro

1. Press Alt + F8.
2. Select ReplaceHyphenatedNamesFromExcelList.
3. Click Run.
4. Select the Excel spreadsheet when prompted.
5. Wait for processing to complete.
6. Review the document and save.

RUNNING THE MACRO (MAC)
-----------------------
First-Time Setup

1. Open the Word document.
2. Select Tools > Macro > Visual Basic Editor.
3. Select Insert > Module.
4. Paste the VBA code.
5. Close the VBA editor.

Run the Macro

1. Select Tools > Macro > Macros.
2. Select ReplaceHyphenatedNamesFromExcelList.
3. Click Run.
4. Select the Excel spreadsheet when prompted.
5. Wait for processing to complete.
6. Review the document and save.

WHAT THE MACRO WILL REPLACE
---------------------------
The macro is designed for identifiers that contain hyphens and structured naming conventions, such as:

AAA-A1-S001-F0001
AAA-A1-S001-F0002
SITE-03-FEAT-001

It does not rely on Word's "whole word" matching, which can be unreliable for hyphenated identifiers.

LIMITATIONS
-----------
The macro updates content that Word's standard Find/Replace can access.

After running, it is recommended to spot-check:
- Headers and footers
- Text boxes
- Shapes and callouts
- Figure captions
- Embedded Excel objects
- Linked objects

if those areas contain site or feature identifiers.

QUALITY CONTROL
---------------
After the macro finishes:

1. Save the document under a new filename.
2. Search for several known old identifiers to confirm they no longer exist.
3. Review the document content.
4. Compare against the Excel list if required by project QA procedures.

WHY USE THIS METHOD?
--------------------
Benefits include:

- Eliminates dozens of manual Find/Replace operations.
- Reduces the risk of missed identifiers.
- Maintains existing formatting and styles.
- Handles large batches of renaming consistently.
- Creates a repeatable process that can be reused on future reports.

This approach is especially useful for archaeological reports where site, feature, context, and sample identifiers may change after fieldwork review, database updates, or final QA/QC.