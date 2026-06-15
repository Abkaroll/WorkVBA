README: List All Styles Used in Word Document
------------------------------------------------------

This document describes how to use the Word VBA macro:
    ListAllStyles

PURPOSE:
--------
This macro lists all the unique styles that are used in your Word document. It scans through all the paragraphs and table cells, identifies the styles applied o them, and outputs a list of those styles.

This helps you identify all the styles present in your document for easier management and consistency.

FEATURES:
---------
- Lists all unique style used in the document
- Only shows unique styles, even if used in multiple places
- Checks both paragraphs and table cells for applied styles.

INSTALLING THE MACRO:
---------------------
1. Open your Word document.
2. Press ALT + F11 to open the VBA Editor.
3. Go to Insert > Module.
4. Paste the macro code into the new module.
5. Close the editor.

RUNNING THE MACRO:
------------------
1. Press ALT + F8 to open the Macros dialog.
2. Select: ListAllStyles
3. Click "Run".

TIPS:
-----
- To view the full log in the VBA Editor, press Ctrl+G to open the Immediate Window.
- Always save a backup of your document before running macros, just in case.