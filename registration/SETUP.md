# Set up registration emails

You do this once, in the Google account that should send the emails. It is free, with a Google limit of 100 recipients a day.

1. Create a blank Google Sheet named **FlowPilot registrations**. Keep it private: it will hold names and email addresses.
2. In the sheet, select **Extensions → Apps Script**. Replace the contents of **Code.gs** with [Code.gs](Code.gs).
3. Select **Project Settings**, then **Show "appsscript.json" manifest file in editor**. Back in the editor, replace that file with [appsscript.json](appsscript.json). Save.
4. Select **Deploy → New deployment → Web app**. Set **Execute as** to **Me** and **Who has access** to **Anyone**. Select **Deploy** and approve access.
5. Copy the web app address, which ends in `/exec`, into `ENDPOINT` in [docs/index.html](../docs/index.html). Commit and push.
6. Register with your own address and select the link in the email.

After changing the script, use **Deploy → Manage deployments → Edit → New version**. This keeps the same address.
