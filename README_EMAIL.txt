================================================================================
             SHOW REPORT FORM - PDF SHARE AND DOWNLOAD
================================================================================

SUMMARY
-------
Email integration is disabled. On browsers that support sharing PDF files,
submitting opens the device's native share sheet. Otherwise, the PDF downloads.

QUICK START
-----------
Click Submit to generate the report. Choose an app such as Outlook from the
native share sheet, or use the downloaded PDF when file sharing is unavailable.

HOW IT WORKS
------------
1. User fills out the form
2. User clicks "Submit"
3. If supported, the PDF is shared through the device's native share sheet
4. Otherwise, the PDF is downloaded for manual attachment

FALLBACK BEHAVIOR
-----------------
No Azure authentication or automatic email is attempted. Android browsers that
support Web Share file sharing use the same native share-sheet flow.

CUSTOMIZATION
-------------
Email sending is currently disabled in script.js.

TROUBLESHOOTING
---------------
If file sharing is unavailable, the report downloads instead. For download
issues, check that the browser allows downloads.

FILES
-----
- index.html                    Main form HTML
- script.js                     Form and PDF generation logic
- CHANGELOG.md                  Complete version history
- README_EMAIL.txt              This file

CONTACT
-------
For issues, see the SETUP_INSTRUCTIONS.md troubleshooting section.

================================================================================
