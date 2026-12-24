# Handover

Parcel handover from Tresor to Returns: scan the parcels, then both badges.

The whole app is `index.html`. It needs no build step and works offline once loaded.
Records stay in the browser of the device they were scanned on.
The live camera only works when the page is opened from an `https://` address.

## Saving to a company Google Sheet

Do this with a company Google account.

1. Create a new Google Sheet, ideally in a Shared Drive.
2. In the sheet, open **Extensions > Apps Script**. Replace everything there with the contents of `google/Code.gs`, and save.
3. Click **Deploy > New deployment**, choose the type **Web app**, set **Execute as: Me** and **Who has access: Anyone**, and deploy. Approve the access Google asks for, then copy the web app address, which ends in `/exec`.
4. Reload the sheet. In the new **Handover** menu, choose **Show key for tablets** and copy the key.
5. On each tablet, open **Report > Connect Google Sheet**. Enter the address, the key and a name for the tablet.

### If "Anyone" is not offered

Choose access for your company in step 3, and tick **Only our company can open the web app** in step 5.
Each tablet must be signed in to a company Google account in its browser. After a handover, tap **Send**:
a Google tab opens, saves the records and closes again. Nothing is sent without that tap.
If the app moves to another address, change `APP_URL` in the script.

### Good to know

"Anyone" lets the tablets reach the script without a Google sign-in. Records are only accepted with the key,
and the script never returns what is in the sheet. Never put the key in this repository.
If a tablet is lost, choose **Replace key** in the Handover menu and enter the new key on the other tablets.

The sheet can be sorted, filtered and reordered by row. Do not move, rename or delete its columns, or rename the tab.

After changing the script, use **Deploy > Manage deployments > Edit > New version**, so the address stays the same.
