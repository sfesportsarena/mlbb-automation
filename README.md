# MLBB Automation (Google Apps Script)

This repository is set up to sync and auto-deploy your Google Apps Script project using [`clasp`](https://github.com/google/clasp) and GitHub Actions.

> **Safety note:** The deploy workflow automatically skips pushing until all three conditions are met:
> 1. `.clasp.json` has a real `scriptId` (not `PASTE_YOUR_SCRIPT_ID_HERE`).
> 2. The `CLASPRC_JSON` GitHub Actions secret is configured.
> 3. `src/` contains at least one `.js`, `.gs`, `.ts`, or `.html` file (so an empty repo can never wipe your live script).

## Setup Checklist

### 1. Set your `scriptId` in `.clasp.json`
1. Open your project in [Google Apps Script](https://script.google.com/).
2. Go to **Project Settings (gear icon)** → copy **Script ID** under **IDs**.
3. Replace `PASTE_YOUR_SCRIPT_ID_HERE` in [`.clasp.json`](./.clasp.json) (or share the Script ID in chat and have it updated for you).

### 2. Enable Google Apps Script API & add your existing code
1. Turn on **Google Apps Script API** at [script.google.com/home/usersettings](https://script.google.com/home/usersettings).
2. On your computer, clone this repo and pull your current live script:
   ```bash
   git clone https://github.com/sfesportsarena/mlbb-automation.git
   cd mlbb-automation
   npm install
   npx clasp login
   npx clasp pull
   git add src/
   git commit -m "chore: import existing Apps Script code"
   git push origin main
   ```
   *(Alternatively, paste or upload your `.gs` / `.html` / `appsscript.json` files directly into `src/`.)*

### 3. Enable automatic GitHub → Apps Script deploys
1. Copy the contents of `~/.clasprc.json` created by `npx clasp login` on your computer.
2. In GitHub, go to **Settings → Secrets and variables → Actions → New repository secret**.
3. Name it `CLASPRC_JSON` and paste the JSON content as the value.
   - Never commit `.clasprc.json` or paste it into chat — `.gitignore` blocks it by default.

From then on, every push to `main` touching `src/` will automatically deploy to your live Google Apps Script project.
