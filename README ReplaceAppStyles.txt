README: Replace "App" Styles with Base Styles in Word Document
------------------------------------------------------

This document describes how to use the Word VBA macro:
    ReplaceAppStyles

PURPOSE:
--------
This macro searches your Word document for styles that start with "App " (e.g., "App Heading 1", "App Figure Caption") and replaces them with the corresponding base style (e.g., "Heading 1", "Figure Caption").

This helps clean up documents where appendix styles were mistakenly used in non-appendix sections.

FEATURES:
---------
- Automatically replaces all "App" styles with their non-"App" versions.
- Skips styles if the base style doesn't exist (prevents errors).
- Logs:
   • Which styles were replaced
   • Which "App" styles were skipped (no matching base style)
- Logs are shown in:
   • A popup message when finished
   • The Immediate Window in the VBA editor (Ctrl+G)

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
2. Select: ReplaceAppStyles_Logged
3. Click "Run".

TIPS:
-----
- To view the full log in the VBA Editor, press Ctrl+G to open the Immediate Window.
- No changes will be made to styles that do not have a corresponding base version (except Table Caption).
- Always save a backup of your document before running macros, just in case.