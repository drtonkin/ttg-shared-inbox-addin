# Shared Inbox Notes — Outlook add-in (v1, scrappy)

A task pane that opens next to any email in Outlook, showing "Assigned to / Status / internal
notes" for that thread — shared between Tom and Tiffany. Data lives in one JSON file on
SharePoint; there's no server, no database, and no vendor. Manual refresh, not real-time —
open it, it loads current state, you save when you're done.

**What it is not:** bulletproof. Two people saving at the exact same moment can clobber each
other's change (last save wins) and there's no notification when something changes. Good
enough for two people checking a shared view of a handful of threads, not a support team.

## One-time setup (about 20 minutes)

### 1. Create the shared data file
Pick a SharePoint site you and Tiffany both already have access to. In its document library,
create a folder `SharedInboxNotes`. The `notes.json` file inside it will be created
automatically the first time either of you saves a note — you don't need to create it by hand.

### 2. Register an Azure AD app
This is a one-time step in your own Microsoft 365 tenant (Tom needs Global Admin or
Application Administrator, which you have).

1. Go to [Azure Portal → App registrations → New registration](https://portal.azure.com).
2. Name it "Shared Inbox Notes". Under "Supported account types" choose
   "Accounts in this organizational directory only".
3. Under **Redirect URI**, choose platform **Single-page application (SPA)** and enter the
   URL where `taskpane.html` will be hosted (see step 3 below), e.g.
   `https://<your-github-username>.github.io/shared-inbox-addin/src/taskpane.html`.
4. After creation, copy the **Application (client) ID** and **Directory (tenant) ID** from
   the Overview page.
5. Go to **API permissions → Add a permission → Microsoft Graph → Delegated permissions**,
   add `Sites.ReadWrite.All`, then click **Grant admin consent** (you can do this yourself
   as the admin).

### 3. Host the files
These are static files (no build step) — anything that serves HTTPS works. Easiest: push this
folder to a GitHub repo and turn on **GitHub Pages** for it. Whatever URL you land on, it must
match the redirect URI from step 2 and the URLs inside `manifest.xml`.

Once you have the hosting URL, do a find-and-replace across `manifest.xml` for
`REPLACE-WITH-YOUR-HOSTING-URL`.

### 4. Find your SharePoint site ID
In a browser, sign into [Graph Explorer](https://developer.microsoft.com/graph/graph-explorer)
with your work account and run:

```
GET https://graph.microsoft.com/v1.0/sites/{your-tenant}.sharepoint.com:/sites/{site-name}
```

Copy the `id` field from the response.

### 5. Fill in `src/config.js`
Open `src/config.js` and replace the four placeholders with: the client ID and tenant ID from
step 2, the site ID from step 4, and leave `filePath` as `SharedInboxNotes/notes.json` (or
change it to match the folder name you used in step 1).

### 6. Sideload the add-in
No Microsoft 365 admin center publishing needed for just two people — sideload directly:

- **New Outlook / OWA:** Settings (gear icon) → Mail → Customize actions → Manage add-ins →
  "+ Add custom app" → "Add from file" → select `manifest.xml`.
- Tiffany does the same thing on her own account, pointing at the same `manifest.xml` URL.

### 7. First use
Open any email, click the **Notes** button in the ribbon (or the add-in icon), click
**Sign in** once — after that it stays signed in. Assign, set status, add a note, hit **Save**.

## If something breaks
- "Couldn't load notes" / 403 — the Graph admin consent in step 2.5 likely wasn't granted, or
  the site ID is wrong.
- Blank task pane — check the hosting URL in `manifest.xml` matches exactly where the files
  are actually served (no trailing slash mismatches).
- Nothing happens on Save — open the browser dev tools console in the task pane (right-click →
  Inspect, in new Outlook) and check for errors; almost always a wrong `config.js` value.
