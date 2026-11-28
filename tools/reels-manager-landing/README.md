# Rebuilding the Reels Manager landing

`projects/reels-manager/` is the landing page of the Reels Manager app (`D:\Project School\reels-manager`),
built on its own: no backend, no sign-in, "Sign in" / "Create account" are demo buttons.

After the landing changes in the app, rebuild it (PowerShell, from this folder):

```powershell
New-Item -ItemType Junction -Path node_modules -Target "D:\Project School\reels-manager\node_modules"
node node_modules/vite/bin/vite.js build --config vite.config.mjs
Copy-Item dist\app.js, dist\app.css ..\..\projects\reels-manager\
```

Then bump `?v=` in `projects/reels-manager/index.html`. `node_modules` and `dist` here are git-ignored.
