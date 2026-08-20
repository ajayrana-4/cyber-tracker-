# Cyber Complaint Tracker

A case-management tool for a small cyber-crime investigation team — AI-assisted
document extraction, duplicate/linked-case detection, lien tracking, and a
Maker/Checker approval workflow.

**Read `SESSION_MEMORY.md` first.** It has the full history of how this was
built, every design decision made along the way, and — most importantly — the
two things that had to change for this to run outside Claude.ai at all. This
README is just the "how do I start it" instructions; the memory file is the
actual context you or a future Claude session will need to keep working on it.

## What you need before starting

1. **Node.js** installed (v18 or newer) — https://nodejs.org
2. **An Anthropic API key** — https://console.anthropic.com/settings/keys
   (the app calls Claude to read uploaded documents; nothing works without this)
3. For real IIS hosting: **IIS with the URL Rewrite and Application Request
   Routing (ARR) modules**, or the **iisnode** module — see `web.config` and
   `server/web.config` for which one you need depending on how you host the
   backend. Both files have detailed comments.

## Local setup (test this before touching IIS at all)

```bash
# 1. Install frontend dependencies
npm install

# 2. Install and configure the backend proxy
cd server
npm install
cp .env.example .env
# edit .env and paste in your real ANTHROPIC_API_KEY
cd ..

# 3. Start the backend proxy (leave this running in its own terminal)
cd server && npm start

# 4. In a second terminal, start the frontend dev server
npm run dev
```

Open the URL Vite prints (usually `http://localhost:5173`). Try uploading a
test document — if it extracts fields correctly, both pieces are wired up
right. If you get an error, check the backend terminal's logs first; almost
every failure at this stage is either a missing/wrong API key or the backend
not running.

## Building for real deployment

```bash
npm run build
```

This produces a `dist/` folder — this is the entire frontend as plain
HTML/CSS/JS, ready to be served by any web server, including IIS.

## Deploying to IIS

1. Copy the **contents** of `dist/` (not the folder itself) into your IIS
   site's physical path.
2. Copy `web.config` (the one in the project root, not `server/web.config`)
   into that same folder, next to `index.html`.
3. Get the backend running somewhere reachable from that server — either:
   - **Simplest**: run `node server.js` inside `/server` as a background
     process (use a service manager like [NSSM](https://nssm.cc/) or
     [PM2](https://pm2.keymetrics.io/) on Windows so it survives reboots and
     restarts if it crashes), with `ANTHROPIC_API_KEY` set as a real
     environment variable on that machine.
   - **Alternative**: host `/server` as its own IIS site/application using
     the `iisnode` module and `server/web.config` — see that file's comments
     for the full setup steps.
4. Make sure `web.config`'s reverse-proxy rule points at wherever the backend
   actually ends up listening (default: `localhost:8787`).
5. Requires the **URL Rewrite** and **Application Request Routing (ARR)** IIS
   modules for the reverse-proxy rule to work — see the comments at the top
   of `web.config` for install links and the one-time ARR "enable proxy"
   setting. **If you'd rather skip installing ARR entirely**, see
   `SESSION_MEMORY.md` → "Simpler alternative to ARR" for the one-line change
   that has the frontend call the backend's full address directly instead.

## A real, important limitation to know about upfront

This version saves all case data in the **browser's `localStorage`** — which
means each person's data lives only in their own browser, on their own
computer. If your team is more than one person, or works from more than one
computer, **this is not yet a real shared multi-user tool** — it's a
single-browser version of one. Getting to a real shared team database is the
single most impactful next step; `SESSION_MEMORY.md` explains exactly why and
what that would involve.

## Project structure

```
cyber-tracker-app/
├── src/
│   ├── App.jsx              ← the entire application (was the Claude.ai artifact)
│   ├── main.jsx              ← React entry point
│   ├── storage-shim.js       ← replaces Claude.ai's window.storage with localStorage
│   └── index.css              ← Tailwind entry point
├── server/
│   ├── server.js              ← proxy that holds the real Anthropic API key
│   ├── .env.example
│   └── web.config             ← IIS config IF hosting the backend via iisnode
├── web.config                  ← IIS config for the built frontend (goes in dist/)
├── vite.config.js
├── tailwind.config.js
└── SESSION_MEMORY.md            ← full project history and handoff notes — read this
```
