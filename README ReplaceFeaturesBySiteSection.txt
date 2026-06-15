README
Site-Aware Feature Renaming in Microsoft Word

PURPOSE
-------
This macro automates the renaming of archaeological features when feature numbers are reused across multiple sites.

Unlike a standard Find/Replace operation, this macro considers the site context of each feature. It performs replacements only within the section of the document belonging to a specific site.

This is useful when multiple sites contain features with identical numbers, such as:

Site 001
    Feature 0001

Site 002
    Feature 0001

Although both features are named "Feature 0001", they represent different archaeological features and may need different replacement names.

WHY THIS MACRO EXISTS
---------------------
A standard replacement list can safely update feature names only when each feature identifier is unique throughout the document.

For example:

Site 001, Feature 0001
Site 002, Feature 0002

In these cases, a simple document-wide Find/Replace is sufficient.

However, if multiple sites contain a "Feature 0001", a global replacement becomes risky because Word cannot determine which occurrence belongs to which site.

This macro solves that problem by using the site's heading as context.

HOW IT WORKS
------------
The macro scans the document for site headings.

When it finds a site heading, it identifies all text belonging to that site's section (up to the next heading).

It then performs replacements only within that section.

Example:

Site 001

    Feature 0001
    Feature 0002

Site 002

    Feature 0001
    Feature 0003

Excel Replacement List:

Site 001    Feature 0001    Feature 0101
Site 002    Feature 0001    Feature 0201

Result:

Site 001

    Feature 0101
    Feature 0002

Site 002

    Feature 0201
    Feature 0003

Each replacement occurs only within the correct site section.

WORD DOCUMENT REQUIREMENTS
--------------------------
The macro relies on Word Heading styles to identify site sections.

Site headings should use one of Word's built-in Heading styles, such as:

- Heading 1
- Heading 2
- Heading 3

Example:

Site 001        (Heading 1)

Feature 0001
Feature 0002

Site 002        (Heading 1)

Feature 0001
Feature 0003

The macro treats the text under a site heading as belonging to that site until it reaches the next heading.

EXCEL FILE STRUCTURE
--------------------
The spreadsheet should contain three columns:

Column A = Site Name
Column B = Existing Feature Name
Column C = New Feature Name

Example:

Site Name   Existing Feature   New Feature
---------   ----------------   -----------
Site 001    Feature 0001       Feature 0101
Site 001    Feature 0002       Feature 0102
Site 002    Feature 0001       Feature 0201
Site 002    Feature 0003       Feature 0203

Optional header row:

Column A    Column B           Column C
--------    --------           --------
Site Name   Existing Feature   New Feature

The macro will ignore the header row.

FORMATTING PRESERVATION
-----------------------
The macro performs plain-text replacements only.

Existing formatting is preserved, including:

- Bold text
- Italics
- Underlining
- Paragraph styles
- Heading styles
- Table formatting
- Footnotes

Example:

Before:

Feature 0001     (italicized)

After:

Feature 0101     (still italicized)

No formatting changes are intentionally applied.

RECOMMENDED PREPARATION
-----------------------
Before running the macro:

1. Save a backup copy of the document.
2. Verify that all site headings use Heading styles.
3. Confirm that site names in Excel match site headings exactly.
4. Save and close unnecessary applications.

Example:

Word Heading:
Site 001

Excel:
Site 001

The wording should match exactly.

RUNNING THE MACRO (WINDOWS)
---------------------------
First-Time Setup

1. Open the Word document.
2. Press Alt + F11.
3. Select Insert > Module.
4. Paste the VBA code into the module.
5. Close the VBA editor.

Run the Macro

1. Press Alt + F8.
2. Select ReplaceFeaturesBySiteSection.
3. Click Run.
4. Select the Excel file when prompted.
5. Wait for processing to complete.
6. Review the document and save.

RUNNING THE MACRO (MAC)
-----------------------
First-Time Setup

1. Open the Word document.
2. Select Tools > Macro > Visual Basic Editor.
3. Select Insert > Module.
4. Paste the VBA code into the module.
5. Close the VBA editor.

Run the Macro

1. Select Tools > Macro > Macros.
2. Select ReplaceFeaturesBySiteSection.
3. Click Run.
4. Select the Excel file when prompted.
5. Wait for processing to complete.
6. Review the document and save.

EXAMPLE USE CASE
----------------
Original Document

Site 001

Feature 0001
Feature 0002

Site 002

Feature 0001
Feature 0003

Excel List

Site 001    Feature 0001    Feature 1001
Site 002    Feature 0001    Feature 2001

Result

Site 001

Feature 1001
Feature 0002

Site 002

Feature 2001
Feature 0003

The two occurrences of "Feature 0001" are updated differently based on their site context.

LIMITATIONS
-----------
This macro assumes that:

1. Site sections are clearly defined using Heading styles.
2. Site names in Excel match the site headings in Word.
3. Features are located within the correct site section.

The macro may not work correctly if:

- Site headings are plain text rather than Heading styles.
- Site names are spelled differently in Word and Excel.
- Site sections overlap or are not clearly separated.

QUALITY CONTROL
---------------
After running the macro:

1. Save the document under a new filename.
2. Verify that several known replacements were made correctly.
3. Search for a few old feature names to ensure they were updated.
4. Review the modified site sections.
5. Compare against the Excel spreadsheet if required by project QA procedures.

WHEN TO USE THIS MACRO
----------------------
Use the standard bulk replacement macro when all identifiers are unique across the document.

Use this site-aware macro when:

- Feature numbers repeat between sites.
- Context matters.
- A feature name can only be interpreted correctly when associated with a specific site.
- Different sites require different replacements for identically named features.

This approach provides a safer and more reliable method for updating archaeological reports where feature numbering is reused across multiple sites.