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
   It asks to "access its own app folder". That is all it can touch.
2. The page shows an **owner code**. Tap **Copy code** and send it to Claude.
3. After Claude adds it, the page works **only for your account**.
4. Tap **Choose plan file** and pick `my-week-plan.json`
   (it is in OneDrive › Escritorio › Projects › planner).
5. In Chrome tap **⋮ → Add to Home screen**.

On the laptop: open the same link and sign in. The plan comes from OneDrive by itself.

---

## Why it's safe

- 🔒 **Only you:** the page checks the owner code and closes for anyone else.
- 📁 **One folder:** the app can only see its own folder, OneDrive › Apps › My Week. Not your other files.
- 🚫 **No middleman:** no server. Your phone talks straight to Microsoft.
- 🗝️ **No secrets or plan in the code:** the code is public, your plan is not.

## Try it on the computer first (demo)

Open `index.html?demo` from this folder. It uses `demo-plan.js` (a copy of your plan that is never uploaded) and sends nothing to OneDrive.
