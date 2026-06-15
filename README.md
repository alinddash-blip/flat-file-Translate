# Flat File Pre-Flight

A browser-side bench for inspecting an Amazon Flat File template before a marketplace upload.
Pick a target marketplace, drop in an `.xlsx`/`.xlsm`, and it reports the destination
template, source language, data rows, product count, and which fields are free text vs.
dropdowns — then gives a go/no-go clearance verdict and a copy-ready job summary.

**It inspects only.** Files are read in the browser and never uploaded anywhere. It does
not produce the final translated file — the macro-safe rebuild, enum mapping, and
translation happen in a separate pipeline.

---

## Run it locally

You need [Node.js](https://nodejs.org) 18 or newer.

```bash
npm install
npm run dev      # opens a local dev server
npm run build    # outputs a static site to /dist
```

---

## Put it on GitHub

### Option A — no command line (easiest)

1. Go to https://github.com/new and create an empty repository
   (name it e.g. `flat-file-preflight`, set it **Private**, do **not** add a README).
2. On the next screen, click **uploading an existing file**.
3. Drag in every file and folder from this project **except** `node_modules` and `dist`
   (those are rebuilt automatically — they're already in `.gitignore`).
4. Click **Commit changes**. Done.

### Option B — command line

```bash
git init
git add .
git commit -m "Flat File Pre-Flight"
git branch -M main
git remote add origin https://github.com/<your-username>/flat-file-preflight.git
git push -u origin main
```

---

## Get a shareable link (deploy)

Once the repo is on GitHub, connect it to any of these — all free for this size.

### Vercel (least fiddly)
1. https://vercel.com → sign in with GitHub → **Add New… → Project**.
2. Import the `flat-file-preflight` repo.
3. Framework preset: **Vite**. Build command `npm run build`, output dir `dist`
   (Vercel detects these automatically).
4. **Deploy.** You get a public `https://flat-file-preflight-xxxx.vercel.app` link to share.

### Cloudflare Pages
1. https://dash.cloudflare.com → **Workers & Pages → Create → Pages → Connect to Git**.
2. Pick the repo. Build command `npm run build`, output dir `dist`.
3. **Save and Deploy.** You get a `https://*.pages.dev` link.

### Drag-and-drop (no Git at all)
Run `npm run build`, then drag the generated `dist` folder onto
https://app.netlify.com/drop or the Cloudflare Pages "Direct Upload" option.

---

## Sharing with teammates only

To keep the link team-only instead of open to anyone:

- **Vercel:** Project → Settings → Deployment Protection → password or Vercel Authentication.
- **Cloudflare:** add a Cloudflare Access policy (email-based login) in front of the Pages project.

Both are free for small teams.
