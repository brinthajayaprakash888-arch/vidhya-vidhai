# VidhyaVidhai daily report

Facilitators sign in with Google, send a daily report with files, and the app writes to the Google Sheet and files into Drive.
Host: Netlify (free plan). Every push to GitHub redeploys. Data lives in the Sheet and Drive, so redeploys do not touch it.

## One-time setup

### 1. Host (Netlify)
1. Sign up at https://app.netlify.com with your GitHub account.
2. Add new project > Import an existing project > GitHub > `vidhya-vidhai`.
3. Choose the site name `vidhyavidhai-data` (if it is free) and deploy. The form will not work until step 5.

### 2. Google Cloud (signed in as the Drive folder owner)
1. https://console.cloud.google.com > New project.
2. Enable **Google Drive API** and **Google Sheets API**.
3. Google Auth Platform: user type **External**, then publish to **In production** (in Testing, access ends after 7 days).
4. Create an OAuth client, type **Web application**:
   - Authorised JavaScript origin: `https://vidhyavidhai-data.netlify.app` (your real address)
   - Authorised redirect URI: `https://developers.google.com/oauthplayground`
5. Copy the client ID and client secret. Keep the secret private.

### 3. Refresh token
1. Open https://developers.google.com/oauthplayground > gear icon > **Use your own OAuth credentials**; paste both values.
2. In the scope box enter `https://www.googleapis.com/auth/drive` and click **Authorize APIs**.
3. Sign in as the folder owner. On the "unverified app" warning choose Advanced > continue (it is your own app).
4. Click **Exchange authorization code for tokens** and copy the refresh token.

This permission covers the whole Drive of that account, including its spreadsheets. An account used only for this app is safer.

### 4. Sharing
- Share the register Sheet with the folder owner account as **Editor**.
- Set the master folder's General access to **Restricted**. Add administrators as **Viewer** on the folder so they can preview and download.

### 5. Netlify > Project configuration > Environment variables
| Name | Value |
|---|---|
| GOOGLE_CLIENT_ID | from step 2 |
| GOOGLE_CLIENT_SECRET | from step 2 (mark as secret) |
| GOOGLE_REFRESH_TOKEN | from step 3 (mark as secret) |
| SHEET_ID | the long ID in your Sheet address |
| SHEET_TAB | Sheet1 |
| MASTER_FOLDER_ID | the ID at the end of your Drive folder address |
| SESSION_SECRET | any random text of 32 or more characters (mark as secret) |
| ADMIN_EMAILS | administrator Gmail addresses, comma separated |

Then Deploys > Trigger deploy.

## Adding facilitators
Open the app once; it creates a `Users` tab in the Sheet. Add one row each: Email, Full name, `facilitator`, `yes`.
Their Drive folder is created at the first upload. Set Active to `no` to remove access.
Anyone who can edit the Sheet can change who has access, so limit its editors.

## Limits
- Free Google accounts hold 15 GB; videos will fill this quickly.
- Uploads resume after a dropped connection. If the page is closed, choose the same file again the same day to continue.
- The app needs one successful visit before the page can open without signal. Submitting needs a connection.

## Tests
`npm test` runs against a simulated Google (needs Playwright). It does not replace a live test.
