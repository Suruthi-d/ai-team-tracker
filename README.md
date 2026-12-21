# AI Data Science Assistant: Team Tracker

A shared progress tracker for the AI Data Science & Analytics Assistant project
(21 Dec 2026 to 28 Feb 2027). Team: **Suruthi, Diwakaran, Aswathy**, plus a read-only view for the **Superior**.

- **Members** log in with the shared team PIN (the superior has a separate PIN), update their tasks, and upload or link their work.
- When a task is **submitted as completed**, it appears in the shared **Activity feed**. Everyone who has the
  site open, including the superior, gets an on-screen alert. Emails are optional.
- Any member can add a task and assign it to anyone. You can only edit tasks assigned to you.
- **Superior**: dashboard, timeline, all tasks, and comments.

```
index.html          the web app (hosted on GitHub Pages)
config.js           put your Apps Script URL here
demo-data.js        timeline used in demo mode
apps-script/Code.gs backend: paste into Google Apps Script
docs/               timeline (Excel + PDF)
```

**How it works:** the page on GitHub Pages reads and writes a **Google Sheet** through a small Apps Script API.
The Sheet is the single source of truth, so everyone sees the same data, and you can also open the Sheet directly.

---

## Setup (about 15 minutes, free)

### 1. Create the Google Sheet (the database)
1. In Google Drive, upload `docs/AI_Assistant_Team_Timeline.xlsx`.
2. Open it with **Google Sheets**, then **File > Save as Google Sheets**. Use this copy from now on.

### 2. Add the backend
1. In that Google Sheet, go to **Extensions > Apps Script**.
2. Delete the sample code and paste in everything from `apps-script/Code.gs`. Click **Save**.
3. Choose the **setup** function in the toolbar, then click **Run**, and allow the permissions.
   This creates the **Activity** and **Settings** sheets, a Drive folder for uploads, and two PIN cells in the Settings sheet: **TeamPIN** (for all members) and **SuperiorPIN**.
4. Open the **Settings** sheet and type your chosen PINs into the **TeamPIN** and **SuperiorPIN** cells (setup fills in random ones you can replace).
   Send the team PIN privately to Suruthi, Diwakaran and Aswathy, and the superior PIN only to the superior.
   Never put the PINs in this repository: it is public.

### 3. Deploy the API
1. Go to **Deploy > New deployment**, click the gear icon, and choose **Web app**.
2. Set **Execute as: Me**.
3. Set **Who has access: Anyone**. This is required so the GitHub page can reach it, and every request still needs a valid PIN.
4. Click **Deploy** and copy the **Web app URL**. It ends with `/exec`.

### 4. Put the site on GitHub
1. Create a new repository (for example `ai-team-tracker`) and upload all files from this folder.
2. Open `config.js` on GitHub, click the edit (pencil) icon, paste the URL into `API_URL: '...'`, and **commit**.
3. Go to **Settings > Pages**. Under **Build and deployment**, choose **Deploy from a branch**, pick the `main` branch and the `/ (root)` folder, and click **Save**.
4. After about 1 minute the site is live at `https://<your-username>.github.io/ai-team-tracker/`. Share this link with the team and the superior.

### 5. Optional settings (in the Settings sheet)
| Key | Value |
|---|---|
| NotifyEmails | Comma-separated emails for the team and superior. They get an email when a task is completed or assigned |
| NotifyOn | `Completed` (default) or `All`. Free Gmail allows about 100 email recipients a day |
| SiteUrl | Your github.io link, so emails include a link to the tracker |
| SuperiorName / Members | If you change these, change them in `config.js` too |

Share the **AI Assistant - Team Work Uploads** Drive folder with the team and the superior as **Viewer**, so everyone can open uploaded files.

---

## Notes
- **Demo mode:** if `API_URL` in `config.js` is empty, the site runs on its own with the timeline preloaded (demo PINs: team `1234`, superior `4321`).
  In demo mode, data stays in that browser only.
- **Changing the backend later:** after editing `Code.gs`, go to **Deploy > Manage deployments > Edit**, choose **Version: New version**, and click **Deploy**. The URL stays the same.
- **Security:** 5 wrong PINs lock that name for 10 minutes. Work links must start with `http://` or `https://`.
  Anyone who can edit the Google Sheet can see the PINs, so keep the Sheet shared only with people you trust.
  Members share one PIN, so the member name picked at login is trusted: everyone is expected to log in as themselves.
  The superior's PIN is separate, so members can't log in as the superior.
  If a PIN leaks, change it in the Settings sheet and send the new one out.
- **Repository visibility:** GitHub Pages on a free account needs a **public** repository. The task list in `demo-data.js`
  and the API URL will be visible to anyone, but the live data cannot be read or changed without a PIN.
