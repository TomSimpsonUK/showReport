================================================================================
                   SHOW REPORT FORM - EMAIL INTEGRATION
================================================================================

SUMMARY
-------
Your form now automatically sends show reports via email to your team, with 
fallback to PDF download if email isn't available.

QUICK START
-----------
1. Go to https://portal.azure.com
2. Create app registration named "Barbican Show Report"
3. Add "Mail.Send" and "User.Read" permissions
4. Copy the Client ID
5. Paste Client ID into script.js line 2 (replace YOUR_CLIENT_ID)
6. Done! Email will work on next form submission

HOW IT WORKS
------------
1. User fills out form
2. User clicks "Submit"
3. First time only: Browser asks to log in with Office 365 account
4. PDF is generated with all form data
5. Email is automatically sent to:
   - musictechnical@barbican.org.uk
   - concerthallperformancereport@barbican.org.uk
6. Form clears, success message shows
7. Next submissions don't require login (session stays active)

FALLBACK BEHAVIOR
-----------------
If email authentication isn't available, the form will still download the PDF 
locally. Users can then manually attach and send if needed.

CUSTOMIZATION
-------------
Email Recipients: Edit EMAIL_RECIPIENTS in script.js (line 8)
Redirect URI:     Edit REDIRECT_URI in script.js (line 4) if deploying elsewhere
Subject/Body:     Edit email template in form submission handler (line ~1120)

TROUBLESHOOTING
---------------
See SETUP_INSTRUCTIONS.md for detailed troubleshooting steps.

FILES
-----
- index.html                    Main form HTML (with MSAL library)
- script.js                     Form logic (with email functions)
- EMAIL_SETUP_QUICK_START.md    3-step quick reference
- SETUP_INSTRUCTIONS.md         Detailed setup guide
- CHANGELOG.md                  Complete version history
- README_EMAIL.txt              This file

CONTACT
-------
For issues, see the SETUP_INSTRUCTIONS.md troubleshooting section.

================================================================================
