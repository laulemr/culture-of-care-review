# Culture of Care — reviewer demo

Interactive mockup of the U of A Culture of Care volunteer safety module, with "Click to leave feedback" buttons for reviewers. Comments save automatically to a Google Sheet through a small Apps Script.

## Connect the Google Sheet (one time, about 5 minutes)

1. Create a new Google Sheet (for example "Culture of Care feedback").
2. In the Sheet: **Extensions → Apps Script**. Delete the sample code and paste everything from `apps-script.gs`. Click **Save**.
3. Click **Deploy → New deployment**. Click the gear next to "Select type" and choose **Web app**.
   - Description: Culture of Care feedback
   - Execute as: **Me**
   - Who has access: **Anyone** (if your university account doesn't offer "Anyone", use a personal Gmail account for the Sheet instead)
4. Click **Deploy**, then **Authorize access**. Pick your account. If Google says "Google hasn't verified this app", click **Advanced → Go to (project name) (unsafe)** and **Allow**. This only lets your own script write to your own Sheet.
5. Copy the **Web app URL** (it ends in `/exec`).
6. In `index.html`, find `const SHEET_URL='';` and paste the URL between the quotes. Commit.

Comments appear in a tab named **Feedback**, one row per comment: frame, item, reviewer name, comment and timestamps. Editing a comment updates its row; deleting it removes the row.

If you change the script later, use **Deploy → Manage deployments → Edit → New version** so the URL stays the same.
