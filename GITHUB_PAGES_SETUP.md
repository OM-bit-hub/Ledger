# Hosting Daily Ledger on GitHub Pages (with Google Sheets)

Your web UI now supports **one-time username/password sign-in** backed directly by a **Google Sheet** in your Google Drive, while keeping the Mac/Windows desktop app (`ledger_desktop.py`) working exactly as before.

> **Security note:** Never put real passwords or personal filled `.xlsx` files into your GitHub repository. Credentials live only inside Google Apps Script **Script Properties** as salted, iterated SHA-256 hashes.

---

## Step 1 — Convert your uploaded template to a Google Sheet

1. Open Google Drive and open the uploaded **`Daily_Ledger_Template.xlsx`**.
2. Click **File → Save as Google Sheets**.
3. *(Recommended)* Delete or rename the old raw `.xlsx` copy in Drive so you don't accidentally edit the wrong file.

All 3 tabs (`Daily Ledger`, `Summary`, `Lists`), formulas, and dropdowns carry over automatically.

---

## Step 2 — Add the Apps Script backend (`gas/Code.gs`)

1. Inside your newly converted **Google Sheet**, click **Extensions → Apps Script**.
2. Delete any starter code in `Code.gs`.
3. Copy the entire contents of [`gas/Code.gs`](gas/Code.gs) from this repo and paste it in.
4. Click **Save** (floppy disk icon).

---

## Step 3 — Set your username & password (one-time)

1. In the Apps Script editor, find `setupFirstTime()` near the top of `Code.gs`.
2. Temporarily replace `'CHANGE_ME_USERNAME'` and `'CHANGE_ME_PASSWORD'` with your own username and password (at least 6 characters).
3. In the toolbar dropdown next to **Run**, choose **`setupFirstTime`** and click **Run**.
4. When prompted for permissions:
   - Click **Review permissions** → choose your Google account
   - Click **Advanced** → **Go to Untitled project (unsafe)** → **Allow**
5. Confirm the Execution Log prints **`Daily Ledger ready for user: ...`**.
6. **Important:** Change the username/password lines in `setupFirstTime()` back to `'CHANGE_ME_USERNAME'` / `'CHANGE_ME_PASSWORD'` and click **Save** so your plaintext password is no longer sitting in the script. *(Your hashed credentials are already saved safely in Script Properties.)*

*(This step also automatically adds hidden columns `L`–`M` for `_entry_id`/`_created_at` and a hidden `_Config` tab — your visible `A`–`K` register and formulas stay untouched.)*

---

## Step 4 — Deploy the Web App

1. In Apps Script, click **Deploy → New deployment**.
2. Click the gear icon next to **Select type** → choose **Web app**.
3. Set:
   - **Description:** `Daily Ledger API`
   - **Execute as:** **Me**
   - **Who has access:** **Anyone** *(required so GitHub Pages can reach it; every read/write call is still blocked unless a valid login session token is provided)*
4. Click **Deploy**.
5. Copy the **Web app URL** (it looks like `https://script.google.com/macros/s/.../exec`).

> **Tip:** If you later edit `Code.gs`, go to **Deploy → Manage deployments → Edit → Version: New version → Deploy** so the same `/exec` URL picks up the update.

---

## Step 5 — Push to GitHub & enable GitHub Pages

1. Commit and push the updated files (`index.html`, `styles.css`, `app.js`, `gas/Code.gs`, `GITHUB_PAGES_SETUP.md`).
   - *(Optional)* Before pushing, you can paste your `/exec` URL into `DEFAULT_CLOUD_API_URL` near the top of `app.js` so users don't have to paste it on first login. Leaving it blank is also completely fine — you'll just paste it once on the sign-in screen.
2. On GitHub, open your repository **Settings → Pages**.
3. Under **Build and deployment**:
   - **Source:** `Deploy from a branch`
   - **Branch:** `main` · **`/ (root)`**
4. Click **Save**. Within a minute, your app is live at:
   `https://<your-username>.github.io/Ledger/`

---

## Step 6 — One-time Sign In

1. Open your GitHub Pages URL on your phone or computer.
2. Paste the **Apps Script `/exec` URL** (only if you didn't set `DEFAULT_CLOUD_API_URL`), enter your **username** and **password**, and click **Sign In**.
3. You stay signed in on that browser until you click **Sign Out**.

### Managing access later
- **Change username/password:** Temporarily edit & re-run `setupFirstTime()` in Apps Script (then remove the plaintext password). This also signs out all old devices automatically.
- **Force sign-out everywhere:** Select **`revokeAllSessions`** in the Apps Script toolbar and click **Run**.
- **Check sheet health:** Run **`testSetup`** in Apps Script to verify tabs, credentials, and active session count.
- **Offline Excel copy anytime:** In Google Sheets, click **File → Download → Microsoft Excel (.xlsx)**. It still opens cleanly in the Daily Ledger desktop app.
