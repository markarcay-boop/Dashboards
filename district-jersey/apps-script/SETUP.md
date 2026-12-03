# District Jerseys: switch on online saving (one-time, about 10 minutes)

The portal is hosted on GitHub Pages. Entries are saved in the **District Jerseys** Google Sheet
through this Google Apps Script. Payment proofs and jersey designs are saved privately in your Google Drive.

## 1. Paste the script
1. Open the **District Jerseys** Google Sheet.
2. **Extensions > Apps Script**. Delete what is in `Code.gs`, paste the full contents of [`Code.gs`](Code.gs), click **Save**.

## 2. Set the super admin password
1. In Apps Script, click the **gear icon (Project Settings)** > **Script Properties** > **Add script property**.
2. Property: `SUPER_ADMIN_PASSWORD` · Value: a password only you know. **Save script properties**.

## 3. Allow Google Drive (for payment proofs and designs)
In the editor toolbar choose the function **authorizeDrive**, click **Run**, then **Review permissions** > your account >
**Advanced > Go to project** > **Allow**.

## 4. Deploy
1. **Deploy > New deployment** > gear > **Web app**.
2. Execute as: **Me** · Who has access: **Anyone** > **Deploy**.
3. Copy the **Web app URL** (ends with `/exec`) and send it to Claude, or paste it into `../config.js`.

## 5. Set up the team admins
Open the admin page (`admin.html`), choose **Super admin**, log in, and set a password for each cluster under
**Team admin passwords**. Share each password with that cluster's team admin. Team admins can change their own password later.

## Later changes to Code.gs
Use **Deploy > Manage deployments** > pencil > **Version: New version** > **Deploy**, so the web address stays the same.
