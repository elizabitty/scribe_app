# Scribe — Setup Guide

A draft-first writing app that runs locally on your computer.
Data lives in `~/Documents/Scribe/`. AI features use the Anthropic API when you're online.

---

## Prerequisites

Install these once if you don't have them:

1. **Node.js 18+** — https://nodejs.org (download the LTS version)
2. **Git** (optional, only if cloning) — https://git-scm.com

---

## Installation

### Step 1 — Get the files

Put the `scribe-app` folder somewhere permanent on your computer, e.g.:
- Mac: `~/Projects/scribe-app`
- Windows: `C:\Users\YourName\Projects\scribe-app`

### Step 2 — Install dependencies

Open a terminal (Mac: Terminal.app, Windows: PowerShell or Command Prompt):

```bash
cd path/to/scribe-app
npm install
```

This takes 1–2 minutes the first time.

### Step 3 — Run in development mode (optional, to try it first)

```bash
npm run dev
```

This opens the app in a window. Your data saves to `~/Documents/Scribe/manuscripts.json`.
Close the window to quit. Press Ctrl+C in the terminal to stop the dev server.

### Step 4 — Build the installable app

**Mac:**
```bash
npm run build:mac
```
Opens a `.dmg` in `dist-electron/`. Double-click it, drag Scribe to Applications.

**Windows:**
```bash
npm run build:win
```
Creates an installer `.exe` in `dist-electron/`. Run it to install.

**Linux:**
```bash
npm run build:linux
```
Creates an `.AppImage` in `dist-electron/`. Make it executable: `chmod +x Scribe*.AppImage`, then run it.

---

## Adding your Anthropic API key

AI features (Clipwright's writing, edit suggestions, rewrite summaries) require an API key.

1. Get a key at https://console.anthropic.com/settings/keys
   - Create an account if you don't have one
   - Click "Create Key", give it a name like "Scribe"
   - Copy the key (it starts with `sk-ant-api03-`)

2. In Scribe, click the **🔑** button in the toolbar

3. Paste your key and click Save

The key is stored in `~/Documents/Scribe/api-key.txt` — only on your machine, never synced anywhere.

**Cost:** API calls are pay-per-use and very cheap for writing use.
Clipwright writing a paragraph costs roughly $0.001. Edit suggestions for a scene cost ~$0.002.
A typical writing session costs less than a cent.

---

## Where your data lives

Everything is in `~/Documents/Scribe/`:

```
~/Documents/Scribe/
  manuscripts.json   ← all your manuscripts, drafts, notes
  api-key.txt        ← your Anthropic API key (optional)
```

**Back this folder up** — it's the only copy. Dropbox, iCloud, Time Machine, whatever you use.

To move to a new computer: copy the whole `Scribe` folder to the same location on the new machine.

---

## Exporting to Word

Click **⬇ Export .docx** in the toolbar to export the current draft as a Word document.
You'll get a save dialog. The document includes all acts, chapters, and scenes with proper headings.

---

## Offline use

Everything works offline except AI features (Clipwright writing, edit suggestions, rewrite summaries).
The online/offline indicator in the toolbar shows your current status.
Your writing is always saved locally — no internet required to write.

---

## Troubleshooting

**"npm: command not found"** — Node.js isn't installed. Download from https://nodejs.org

**App opens but is blank** — Try `npm run dev` first to see error messages in the terminal.

**API features not working** — Check your key is saved (🔑 button should show without "Add key" text).
Make sure you're online (green dot in toolbar).

**Build fails on Mac with code signing error** — Run:
```bash
export CSC_IDENTITY_AUTO_DISCOVERY=false
npm run build:mac
```

**Windows Defender blocks the installer** — This is normal for unsigned apps.
Click "More info" → "Run anyway". Or right-click the .exe → Properties → Unblock.

---

## API key

Scribe does **not** ship with an API key. AI features are optional and require your
own Anthropic API key, which you add in-app (🔑 button) and which is stored only on
your machine at `~/Documents/Scribe/api-key.txt`. Everything except the AI features
works with no key at all.

---

## License

Copyright 2026 Elizabeth Kroll.

Licensed under the **PolyForm Noncommercial License 1.0.0** — free to use, modify, and
share for any **noncommercial** purpose. See [LICENSE](./LICENSE) for the full text.
Commercial use requires a separate license from the copyright holder.
