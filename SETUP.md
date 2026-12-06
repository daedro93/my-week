# My Week setup (about 15 minutes, 3 steps)

Same idea as Mat Study. Do one step at a time.

---

## ☐ Step 1: Put the app online (GitHub)

Claude does this: a repo called `my-week`, live at
`https://daedro93.github.io/my-week/`

The repo has **only the app's code**. Your plan is not in it.

---

## ☐ Step 2: Give the app a "key" to its own OneDrive folder (Microsoft)

1. Go to **portal.azure.com** and sign in with the **same Microsoft account that has your OneDrive**.
2. In the top search bar, type **App registrations** and open it.
3. Click **+ New registration**.
4. Fill in:
   - **Name:** `My Week` (this also names the OneDrive folder: Apps › My Week)
   - **Supported account types:** **Personal Microsoft accounts only**
   - **Redirect URI:** **Single-page application (SPA)**, then `https://daedro93.github.io/my-week/` (keep the `/` at the end)
5. Click **Register**.
6. Copy the **Application (client) ID** and send it to Claude.

No secret or password is needed.

---

## ☐ Step 3: First sign-in, lock it to you, load your plan

1. Open `https://daedro93.github.io/my-week/` on your phone and tap **Sign in with Microsoft**.
   It asks to read your files (only to open the plan file you pick) and to use its own app folder.
2. The page shows an **owner code**. Tap **Copy code** and send it to Claude.
3. After Claude adds it, the page works **only for your account**.
4. Tap **Choose from OneDrive** and pick `my-week-plan.json` from your My Week folder
   (the app only reads it; edit it in OneDrive any time).
5. In Chrome tap **⋮ → Add to Home screen**.

On the laptop: open the same link and sign in. The plan comes from OneDrive by itself.

---

## ☑ Step 4: Recipe reader for "Add from a web address" (Cloudflare, free)

Recipe sites don't let other pages read them directly, so a tiny free helper reads the page and
sends back only the recipe. Free plan: 100,000 requests a day, no card.

1. Make a free account at **dash.cloudflare.com/sign-up**.
2. Go to **Workers & Pages → Create → Create Worker**. Name it `my-week-recipes` → **Deploy**.
3. Tap **Edit code**, delete what is there, paste all of `cloudflare/recipe-fetcher.js`, then **Deploy**.
4. Copy its address (looks like `https://my-week-recipes.YOURNAME.workers.dev`) and send it to Claude.
5. Claude puts it in `config.js` (`RECIPE_FETCHER`) and updates the app.

It only answers your app's address and only returns recipes, so nobody else can use it.

---

## Why it's safe

- 🔒 **Only you:** the page checks the owner code and closes for anyone else.
- 👀 **Read-only:** it reads the plan file you pick and can never change or delete your files. It only writes progress to its own folder (Apps › My Week).
- 🚫 **No middleman:** no server. Your phone talks straight to Microsoft.
- 🗝️ **No secrets or plan in the code:** the code is public, your plan is not.

## Try it on the computer first (demo)

Open `index.html?demo` from this folder. It uses `demo-plan.js` (a copy of your plan that is never uploaded) and sends nothing to OneDrive.
