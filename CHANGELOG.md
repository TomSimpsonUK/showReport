# Show Report Form - Changelog

## Latest Changes: Email Integration

### Added
- ✨ **Microsoft Graph API Integration** - Forms now email reports directly to team
- ✨ **MSAL Authentication** - Secure Office 365 login with one-time consent
- 📧 **Automated Email Sending** - PDF attachments sent to configured recipients
- 📄 **Setup Instructions** - Detailed guide for Azure app registration
- 🔄 **Fallback to Download** - If email fails, PDF still downloads locally

### Modified Files
1. **index.html**
   - Added MSAL browser library CDN link
   
2. **script.js**
   - Added `GRAPH_CONFIG` object with email settings
   - Added `initializeMSAL()` function for OAuth setup
   - Added `authenticateWithMicrosoft()` function for login flow
   - Added `sendEmailViaGraph()` function for email sending
   - Modified form submission to use email when available
   - Fallback to PDF download if email not configured

### New Files
- `EMAIL_SETUP_QUICK_START.md` - 3-step quick reference
- `SETUP_INSTRUCTIONS.md` - Detailed Azure setup guide
- `CHANGELOG.md` - This file

### Configuration Needed
Before using email, update `script.js` line 2:
```javascript
CLIENT_ID: 'YOUR_CLIENT_ID',  // Replace with your Azure app Client ID
```

See `EMAIL_SETUP_QUICK_START.md` for how to get this value.

### Email Recipients
Currently sends to:
- musictechnical@barbican.org.uk
- concerthallperformancereport@barbican.org.uk

To change, edit `EMAIL_RECIPIENTS` in `script.js` line 8.

---

## Previous Changes: Equipment Persistence & Auto-Save

### Session 003 (Dec 10, 2026)
- ✅ Fixed +/- button event bubbling (added `{ bubbles: true }` to dispatchEvent)
- ✅ Equipment quantity changes now properly save to localStorage
- ✅ Added change event listeners for all equipment sections

### Session 002 (Earlier)
- ✅ Implemented localStorage persistence for all form data
- ✅ Auto-save on all field changes
- ✅ Clear All Entries button with confirmation
- ✅ Autofill button for testing
- ✅ Equipment table rendering with 3-column layout

### Session 001 (Initial Build)
- ✅ HTML form structure with Bootstrap
- ✅ Date autopopulation
- ✅ Dynamic venue-based equipment population
- ✅ Equipment checkboxes with optional number inputs
- ✅ Times tracking table with add/remove rows
- ✅ Lux Readings table with venue conditional display
- ✅ PDF generation with jsPDF + autoTable
- ✅ Side-by-side Timings and Lux Readings tables in PDF
- ✅ Equipment 3-column table (AV/Lighting/Sound)

---

## Browser Support
- Chrome/Edge: Full support
- Safari: Full support (with Office 365)
- Firefox: Full support (with Office 365)

## Security Notes
- Client ID is not sensitive (public by design in OAuth)
- Authentication happens via Azure login (uses work credentials)
- No passwords stored locally
- Email token stored in browser sessionStorage (cleared on tab close)

## Troubleshooting
See `SETUP_INSTRUCTIONS.md` for common issues and solutions.
