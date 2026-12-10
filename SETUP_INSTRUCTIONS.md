# Microsoft Graph Email Integration Setup

## Overview
The form now sends show reports directly to your team via Microsoft Graph API. It requires one-time setup in Azure.

## Step 1: Register the App in Azure

1. **Sign in to Azure Portal**: Go to https://portal.azure.com with your Barbican account
2. **Go to App registrations**:
   - Use the search bar at the top
   - Search for "App registrations"
   - Click on it
3. **Create new registration**:
   - Click "+ New registration"
   - Name: `Barbican Show Report`
   - Supported account types: `Accounts in this organizational directory only (Barbican only)` (default)
   - Redirect URI: `Web` - enter `http://localhost:8000`
   - Click "Register"

## Step 2: Configure API Permissions

1. **Still in the app page**, go to "API permissions" (left sidebar)
2. **Add permissions**:
   - Click "+ Add a permission"
   - Select "Microsoft Graph"
   - Choose "Delegated permissions"
   - Search for and select:
     - ✓ `Mail.Send` (send emails)
     - ✓ `User.Read` (read profile info)
   - Click "Add permissions"
3. **Grant admin consent**:
   - Look for "Grant admin consent for Barbican" button
   - Click it (or ask your IT admin if you don't have permission)

## Step 3: Get Your Client ID

1. **Back on the app overview page**
2. **Copy the "Application (client) ID"** value at the top
   - It looks like: `12345678-1234-1234-1234-123456789012`

## Step 4: Configure the Form

1. **Open `script.js`** in your code editor
2. **Find this line** (around line 2):
   ```javascript
   CLIENT_ID: 'YOUR_CLIENT_ID',
   ```
3. **Replace `YOUR_CLIENT_ID`** with your actual Client ID from Step 3
   ```javascript
   CLIENT_ID: '12345678-1234-1234-1234-123456789012',
   ```
4. **Save the file**

## Step 5: Test It Out

1. **Reload the form**: http://localhost:8000
2. **Fill out the form** with test data
3. **Click "Submit"**
4. **First time only**: Browser will pop up asking you to log in with your Barbican account
   - Log in and click "Consent" when asked to allow permissions
5. **Success!** The report should be sent to:
   - musictechnical@barbican.org.uk
   - concerthallperformancereport@barbican.org.uk

## Troubleshooting

| Problem | Solution |
|---------|----------|
| "AADSTS650051" error | The app needs admin consent. Ask your IT team to grant it in Azure. |
| "Cannot read property 'msal'" | MSAL library didn't load. Try refreshing the page. |
| Email not received | Check the inbox of whichever Barbican account you logged in with (it sends from that account). |
| "Client ID not found" | Make sure you replaced `YOUR_CLIENT_ID` with your actual Client ID. |

## Customization

**To change email recipients**, edit this line in `script.js` (around line 8):
```javascript
EMAIL_RECIPIENTS: [
    'musictechnical@barbican.org.uk',
    'concerthallperformancereport@barbican.org.uk'
]
```

**To change redirect URI** (if deploying to a URL other than localhost:8000):
```javascript
REDIRECT_URI: 'https://your-actual-domain.com',
```
Then update the same URI in Azure App registration settings.

## How It Works

1. User fills form and clicks Submit
2. Browser requests permission to send emails on user's behalf
3. User logs in with their Barbican Office 365 account (one-time)
4. PDF is generated and attached
5. Email is sent via Microsoft Graph API
6. Form clears and shows success message
7. Subsequent submissions don't require login (session stays active)
