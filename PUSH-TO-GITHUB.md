# How to Push This Folder to GitHub as `WDSG`

Claude cannot reliably push to GitHub from this VM — you'll do it manually. This takes about 5 minutes.

## Step 1 — Create the GitHub repo

1. Go to https://github.com/new
2. **Repository name:** `WDSG`
3. **Owner:** your GitHub account (e.g., `weiszdev`)
4. **Visibility:** Private (recommended for a pitch deck). You can make it public later if you want a landing page.
5. **Do NOT** initialize with a README, .gitignore, or license — this folder already has a README and .gitignore.
6. Click **Create repository**.

## Step 2 — Copy the deck folder to your local machine

The deck is currently in Claude's workspace at:

```
/sessions/beautiful-hopeful-archimedes/mnt/outputs/wdsg-deck/
```

Copy this folder to your computer. If you're using Cowork with a mounted folder, drag it into your working directory. Otherwise download the files individually via the links Claude provides.

Suggested local location: `~/wdsg/`

## Step 3 — Push to GitHub

Open Terminal and run:

```bash
cd ~/wdsg
git init
git add .
git commit -m "Initial WDSG pitch deck and positioning materials"
git branch -M main
git remote add origin https://github.com/YOUR-USERNAME/WDSG.git
git push -u origin main
```

Replace `YOUR-USERNAME` with your GitHub handle.

## Step 4 — Verify

Visit `https://github.com/YOUR-USERNAME/WDSG` — you should see the README, the .pptx, and the build.js.

## Future updates

When Claude rebuilds the deck:

```bash
cd ~/wdsg
git add .
git commit -m "Update deck — [describe change]"
git push
```

---

## Optional — Make the deck downloadable via GitHub Pages

If you want a shareable URL (e.g., for emailing prospects):

1. In the repo, go to **Settings → Pages**
2. Source: **main branch** / root
3. Save
4. Your deck will be at `https://YOUR-USERNAME.github.io/WDSG/WDSG-pitch-deck.pptx`

This only works if the repo is public. For a private-repo share, use GitHub's "Download ZIP" link or add a release with the PPTX attached.
