# Directory Opus Box Shared Link Add-in

Creates or retrieves true **Box Shared Links** (`https://app.box.com/s/...`) for files and folders inside Box Drive directly from **Directory Opus 13** on Windows 10/11.

- **Reuses existing shared links** without changing their permissions; if none exists yet, creates one using your Box enterprise/account default access level (`{"shared_link": {}}`).
- **Zero extra runtimes** — uses Windows PowerShell 5.1+ built into Windows 10.
- **DPAPI-encrypted credentials** — your Box Client Secret, access token, and rotating refresh token are encrypted with your Windows user profile (`%LOCALAPPDATA%\DOpusBoxLink\auth.json`).
- **Fast local folder-ID cache** — resolves paths via the official Box REST API and caches folder IDs in `%LOCALAPPDATA%\DOpusBoxLink\folder-cache.json` (auto-recovers if folders are moved/renamed).
- **Supports single or multiple selected items** (copies one URL per line to the clipboard).

---

## Setup

### 1. Box Developer App (already done if you tested OAuth!)
Make sure your Box OAuth 2.0 Custom App (`https://app.box.com/developers/console`) has:
- **OAuth 2.0 Redirect URI:** `http://localhost:8765/callback`
- **Application Scopes:** `Read all files and folders` + `Write all files and folders`
- Keep your **Client ID** and **Client Secret** handy for Step 3.

### 2. Install the Directory Opus Script Add-in
Run `install.ps1` in PowerShell from the cloned repository folder:

```powershell
powershell -ExecutionPolicy Bypass -File .\install.ps1
```

`install.ps1` copies `BoxLink.js` into `%APPDATA%\GPSoftware\Directory Opus\Script AddIns` and automatically configures its `helper_script` setting to point to `box-link.ps1` in your clone directory. *(Or manually copy `BoxLink.js`, configure `helper_script`, and verify it is enabled under **Settings → Scripts**.)*

### 3. Log in to Box (one-time)
Run:

```powershell
powershell -ExecutionPolicy Bypass -File .\box-link.ps1 -Login
```

Enter your **Client ID** and **Client Secret** when prompted. Your browser will open to authorize Box and redirect back to `http://localhost:8765/callback`.

Test your login anytime:

```powershell
powershell -ExecutionPolicy Bypass -File .\box-link.ps1 -Status
```

### 4. Add the Context Menu Item (only shown in Box directories)
In Directory Opus 13:
1. Open **Settings → File Types...**
2. Double-click **All Files and Folders** (under *Directory Opus File Types*).
3. Go to the **Context Menu** tab and click **New...**
4. Set:
   - **Action:** `Copy Box Shared Link`
   - **Type:** `Run an Opus function (not supported in Explorer)`
   - **Function:**
     ```text
     @showifpath:C:\Users\<your_username>\Box(|(\*))
     BoxCopySharedLink
     ```
     *(Replace `C:\Users\<your_username>\Box` with your actual Box root path, or use `@showifpath:*\Box(|(\*))`.)*
5. Click **OK** to save.

Now right-clicking any file or folder inside your Box directory shows **Copy Box Shared Link**, and it stays hidden everywhere else!

---

## Commands & Optional Switches

The script add-in registers three Directory Opus commands:

| Command | Description |
| :--- | :--- |
| `BoxCopySharedLink` | Copies existing shared link (or creates one using enterprise default) for selected file(s)/folder(s). If nothing is selected, uses the current folder. |
| `BoxLinkLogin` | Opens the interactive Box OAuth login flow. Add `RECONFIGURE` to re-enter Client ID / Secret. |
| `BoxLinkClearCache` | Clears the local folder-ID cache (`folder-cache.json`). |

### Optional arguments for `BoxCopySharedLink`
You can bind extra menu items or hotkeys using optional flags:
- `BoxCopySharedLink OPEN` — copy the shared link AND open it in your browser
- `BoxCopySharedLink DIRECT` — copy `https://app.box.com/file/<id>` (or `/folder/<id>`) without creating a shared link
- `BoxCopySharedLink ACCESS=company` — use `company` (or `collaborators` / `open`) when creating a new shared link
- `BoxCopySharedLink ACCESS=company FORCEACCESS` — update an existing link's access level to `company`

### Script Settings
In Directory Opus, go to **Settings → Scripts → Box Shared Link → Configure** to adjust:
- `helper_script`: Path to `box-link.ps1`
- `box_root`: Leave blank to auto-detect `%USERPROFILE%\Box` (or Box Drive's registry setting)
- `default_access`: Default access level for newly created links (`default`, `company`, `collaborators`, `open`)
- `show_notifications`: Toggle silent Windows toast notifications (`DOpus.Notify`)
- `debug_log`: Verbose output in **Help → Logs → Other Logs → Script Log**

---

## Testing from PowerShell (before trying in DOpus)

```powershell
# Print shared link for a single file and copy it to clipboard
powershell -ExecutionPolicy Bypass -File .\box-link.ps1 -Paths "C:\Users\<you>\Box\SomeFolder\file.pdf" -CopyToClipboard
```
