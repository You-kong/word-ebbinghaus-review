# 📚 Ebbinghaus Review · Word Add-in

[简体中文](README.md) | **English**

A Word task-pane add-in that works out, from the Ebbinghaus forgetting curve, which days of your notes to review today. Click an entry to jump to it in the document, and tick it off when you're done.

It fits the habit of adding a little to the same Word document every day. Once the document gets long you can't reread it all each night, so the add-in picks the days that are due today.

> Windows · Word desktop · Runs entirely on your machine; your notes never leave it

## 📸 Screenshots

<p>
  <img src="docs/screenshot-light.png" width="340" alt="Light theme">
  <img src="docs/screenshot-dark.png" width="340" alt="Dark theme">
</p>

(Demo data. The UI is in Chinese and follows Word's light/dark theme.)

## ✨ Features

- **Week strip**: today and the next 6 days, each with the number of reviews due. Click a day to preview it.
- **Click to jump**: selects that day's date line in the document.
- **Tick / undo**: mark an entry reviewed, and click again the same day to undo.
- **Overdue catch-up**: missed reviews stay under "Overdue". Once you catch up, the remaining intervals count from that day.
- **First run**: entries that existed before you installed can be counted as already reviewed, so they don't all pile up as overdue.
- **Auto refresh**: new dates in the document are picked up when you return to the pane.
- **Settings**: review intervals, and the hour the day rolls over (default 4 AM, so late-night reviews count for the previous day).

## 📝 Document format

Put the date **on its own line** before each day's notes:

```
2026/12/7
Something I learned today…
(images and tables are fine)
2026/12/8
…
```

Accepted forms: `2026/12/7`, `2026-12-07`, `2026.12.7`, `2026年12月7日`, optionally followed by a weekday.
Everything from one date line to the next is one entry.

## 🧠 Schedule

Notes written today get a first pass tonight (tagged "今天新记"). After that, each entry is reviewed on days **1, 2, 4, 7, 15, 30, 60 and 120** after it was written. After all 8 rounds it counts as mastered and stops appearing. Skipping the same-day pass is fine: it never counts as overdue, and the curve starts the next day as usual.

- On time: follows the fixed curve above exactly.
- Late: the catch-up counts as one round, and the remaining intervals start from the catch-up day, so procrastinating never skips rounds.

## 🚀 Install

Requires Windows 10/11, Word 2016+ desktop (or Microsoft 365), [Node.js](https://nodejs.org/) and [Git for Windows](https://git-scm.com/) (for its openssl).

```powershell
git clone https://github.com/You-kong/word-ebbinghaus-review.git
cd word-ebbinghaus-review
powershell -ExecutionPolicy Bypass -File .\install.ps1
```

Windows will show a security warning asking whether to install the "Review Addin Local CA" certificate. Click **Yes**.

The installer:

1. Creates a certificate that is **valid for localhost only** and trusts it in the current user's root store. The signing key is deleted right away, so the root can never issue another certificate.
2. Shares a `catalog` folder that holds only `manifest.xml` as `\\COMPUTER\ReviewAddinCatalog`, readable by the current user only. This needs admin rights, so expect one UAC prompt. It then registers the share as a trusted add-in catalog in Word.
3. Adds a Startup-folder shortcut that runs the local server (`server.js`) in the background. It listens on `127.0.0.1:3417` only and has no dependencies.

Then **quit Word completely and reopen it**, and add the add-in once:

> Home tab → **Add-ins** (far right) → **More Add-ins** → **SHARED FOLDER** → **遗忘曲线复习** → **Add**
>
> (older Word builds: Insert → My Add-ins → SHARED FOLDER)

After that, a **复习 → 今日复习** button stays on the Home tab across restarts.
Once you open the pane in a document, the add-in turns on "打开此文档时自动显示侧边栏" for it. Save the document once, and the pane opens by itself from then on. To stop it for a document, just close the pane with ✕; clicking 今日复习 turns it back on. If the document has no other changes, the add-in saves it for you, otherwise the change takes effect the next time you save. (Closing the document while the pane is open does not count. Older Word versions cannot detect this: untick the option in ⚙ settings and save the document.)

Registry "developer" sideloading was tried first, but on Word 2019 it showed up only some of the time, so the installer uses the shared-folder catalog, Microsoft's supported sideloading route for Word on Windows.

## 💾 Data

- Progress is stored in `data/state.json`, keyed by **document file name**.
- A daily backup (`data/state.YYYY-MM-DD.bak.json`) is kept, up to 30 copies.
- The add-in only reads your document. The one exception: it stores the "auto-show the pane" setting in it.

## ❓ FAQ

- **Auto-show is on but the pane doesn't open.** The document records where the add-in was registered (`\\COMPUTER\ReviewAddinCatalog`). That record goes stale if:
  - the add-in was installed another way first (e.g. registry sideloading) and later via `install.ps1`;
  - the computer was renamed;
  - the document is opened on another computer, which needs the add-in installed too.

  To fix it, close the document in Word and run
  `powershell -ExecutionPolicy Bypass -File .\fix-autoshow.ps1 "path\to\doc.docx"`.
  Then open the document → 今日复习 → ⚙ → tick the option again → save the settings → save the document.
  The script first writes a backup next to the document. It removes only this add-in's record (`word/webextensions/`) and leaves text, images and formatting untouched. If the document holds records for other add-ins, it changes nothing.

## 🗑 Uninstall

```powershell
powershell -ExecutionPolicy Bypass -File .\uninstall.ps1
```

This stops the server, removes the startup shortcut, the Word registration, the share (UAC prompt) and the certificate. Your progress in `data/` is kept.

## 📄 License

[MIT](LICENSE)
