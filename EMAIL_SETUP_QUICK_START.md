# Email Integration - Quick Start

## What Changed?

Your show report form now automatically emails reports to the team instead of just downloading PDFs.

## 3 Simple Steps:

### 1️⃣ Azure Setup (5 minutes)
- Go to: https://portal.azure.com
- Search "App registrations" → "+ New registration"
- Name: `Barbican Show Report`
- Redirect: `http://localhost:8000`
- Click Register

### 2️⃣ Add Permissions
- In the app page, go to "API permissions"
- "+ Add a permission" → Microsoft Graph → Delegated
- Search & check: `Mail.Send` and `User.Read`
- "Grant admin consent"

### 3️⃣ Copy Client ID
- On app overview page, copy the "Application (client) ID"
- Open `script.js` line 2
- Replace `YOUR_CLIENT_ID` with your copied ID

## Done! ✅

Now when you submit the form:
1. First time: Browser asks you to log in (once)
2. Automatically sends to:
   - musictechnical@barbican.org.uk
   - concerthallperformancereport@barbican.org.uk
3. Fallback: If email fails, it downloads the PDF instead

## FAQ

**Q: Do I need to log in every time?**
A: No, only the first time. After that, your session stays active.

**Q: Where does the email come from?**
A: From your logged-in Barbican account.

**Q: What if email fails?**
A: It automatically downloads the PDF as a fallback.

**Q: Can I change email recipients?**
A: Yes, edit `EMAIL_RECIPIENTS` in `script.js` line 8

## Need Help?

See `SETUP_INSTRUCTIONS.md` for detailed troubleshooting.
