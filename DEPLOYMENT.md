# Cyber Tracker — Deployment Guide

For deploying the supplied project folder onto a server.

**Time required:** roughly 30–45 minutes.
**Prerequisite knowledge:** basic Windows administration and comfort with PowerShell. No programming required.

---

## Contents

- [What you are receiving](#what-you-are-receiving)
- [How the application is put together](#how-the-application-is-put-together)
- [Before you start](#before-you-start)
- [Step 1 — Copy the folder to the server](#step-1--copy-the-folder-to-the-server)
- [Step 2 — Install Node.js](#step-2--install-nodejs)
- [Step 3 — Review the configuration file](#step-3--review-the-configuration-file) ← **the important one**
- [Step 4 — Install the server's dependencies](#step-4--install-the-servers-dependencies)
- [Step 5 — Test run](#step-5--test-run)
- [Step 6 — Run it as a Windows service](#step-6--run-it-as-a-windows-service)
- [Step 7 — Open the firewall](#step-7--open-the-firewall)
- [Verify the deployment](#verify-the-deployment)
- [Ongoing operations](#ongoing-operations)
- [Reference](#reference)

---

## What you are receiving

The folder is supplied **ready to run**. Most of the setup has already been done.

### Already done — no action needed

| Item | Status |
|---|---|
| **Database tables** | Already created in MySQL (`cases` and `storage_kv`) |
| **User interface** | Already built. The `dist` folder contains the compiled site. |
| **Configuration file** | `server/.env` is present, with the API key and connection details filled in |
| **Application code** | Complete and tested |

### Still to do on the server

1. Copy the folder across
2. Install **Node.js** (the only software prerequisite)
3. **Check `server/.env` matches this server** — the one step that genuinely needs judgement
4. Install the server's dependencies
5. Start it, then set it to run as a service
6. Open the firewall port

---

## How the application is put together

Three separate pieces. Understanding which is which prevents most deployment confusion.

```
                        THE SERVER
   ┌──────────────────────────────────────────────┐
   │                                              │
   │   ┌────────────────────────────────────┐     │
   │   │  1. THE APPLICATION                │     │
   │   │     Node.js, a single process      │◄────┼──── Users' browsers
   │   │     Serves the website AND the API │     │     (nothing to install
   │   │     Listens on port 8787           │     │      on their machines)
   │   └───────────┬───────────┬────────────┘     │
   │               │           │                  │
   │               ▼           ▼                  │
   │   ┌───────────────┐   ┌──────────────────┐   │
   │   │ 2. MySQL      │   │ 3. DOCUMENTS     │   │
   │   │    DATABASE   │   │    FOLDER        │   │
   │   │               │   │                  │   │
   │   │ Case details: │   │ The actual PDFs  │   │
   │   │ complaint no, │   │ and images, in   │   │
   │   │ dates,        │   │ Year/Month/      │   │
   │   │ amounts,      │   │ ComplaintNumber  │   │
   │   │ names…        │   │ folders          │   │
   │   └───────────────┘   └──────────────────┘   │
   └──────────────────────────────────────────────┘
```

### The one thing worth knowing

**The database does not hold the documents.**

Uploading a PDF saves two different things in two different places:

| What | Where | Size |
|---|---|---|
| The **information** read from it — complaint number, date, amount, city, names | MySQL | about 4 KB |
| The **file itself** — the PDF or image | A folder on disk | 1–5 MB |

They are joined by the complaint number: the database says a case is `20248230024986`, and that is also the name of the folder holding its documents.

This is why both must be configured — and later, why **both must be backed up**. A database backup on its own leaves you with case records pointing at documents that no longer exist.

---

## Before you start

Have these to hand:

- [ ] **The server** you are deploying to, with Administrator access
- [ ] **Where the documents folder is** on that server, and confirmation the app's account can write to it
- [ ] **Confirmation the MySQL tables exist** (they should — but Step 5 verifies it)
- [ ] **The port** to use — 8787 unless something else already occupies it
- [ ] **The server's IP address or hostname** — this is what you circulate to the team
- [ ] **Which Windows account the service will run as**

---

## Step 1 — Copy the folder to the server

Copy the supplied folder to the server, for example to `D:\CyberTracker\`.

### One folder you can safely delete first

`node_modules` in the **root** folder is around 195 MB and is only needed to *rebuild* the user interface. Since the interface is already built into `dist`, the server does not need it.

You may delete it before or after copying to save time and space:

```powershell
Remove-Item -Recurse -Force D:\CyberTracker\node_modules
```

Keep `server\node_modules` — that one is needed. (Step 4 reinstalls it anyway, which is the safer option.)

### What must be present

```
D:\CyberTracker\
├── dist\              ← the pre-built user interface (required)
├── server\
│   ├── .env           ← configuration (required — see Step 3)
│   ├── server.js
│   ├── db.js
│   ├── schema.sql
│   └── package.json
├── src\               ← source code (only needed if rebuilding later)
└── package.json
```

---

## Step 2 — Install Node.js

This is the only software you need to install.

Download the **LTS** version from [nodejs.org](https://nodejs.org/) and run the installer, accepting the defaults. Leave "Add to PATH" ticked.

### Check it worked

Open a **new** PowerShell window:

```powershell
node -v
npm -v
```

Both should print a version number, e.g. `v20.11.0` and `10.2.4`.

> **"not recognized"?** The PATH has not refreshed. Close all PowerShell windows and open a new one. If it still fails, restart the server.

---

## Step 3 — Review the configuration file

**This is the step that matters most.** The file already exists and is filled in — but it was written for the machine the application was developed on. Two settings may need to change for this server.

Open **`D:\CyberTracker\server\.env`** in Notepad. It contains four settings:

```ini
OPENAI_API_KEY=sk-...                                        ← leave as is
PORT=8787                                                    ← usually leave as is
FILES_ROOT=//10.0.0.250/Cyber doc test                       ← CHECK THIS
DATABASE_URL="mysql://user:password@10.0.0.250:3306/cyber_tracker"   ← CHECK THIS
```

### First, answer this question

> **Is this application being installed on the same server as the database and the documents folder (10.0.0.250)?**

Your answer decides what changes.

---

### Case A — Installing **on** 10.0.0.250 (same machine)

This is the simpler and better arrangement. Two changes:

**Change `FILES_ROOT` to the folder's local path.**

```ini
FILES_ROOT=D:/Cyber doc test
```

Right now it reads `//10.0.0.250/Cyber doc test`, which is the *network* route to that folder. From the machine itself, use the plain local path — it is faster, and it avoids a permissions problem described in Step 6. Use whatever the real local path is.

**Change `DATABASE_URL` to point at localhost.**

```ini
DATABASE_URL="mysql://user:password@localhost:3306/cyber_tracker"
```

Keep the same username and password; only change `10.0.0.250` to `localhost`.

---

### Case B — Installing on a **different** server

Leave both settings exactly as they are — the network paths are correct. But two things must be true, and both are worth confirming before you continue:

1. **The MySQL user must be permitted to connect from this server's address.** A user created as `'user'@'localhost'` only works from the database machine itself. You may need `'user'@'<this-server-ip>'`.

2. **The service account must have network access to the file share** — see the warning in Step 6. This is the most common cause of a deployment that appears to work but silently saves no documents.

---

### Rules for these values

**Paths — `FILES_ROOT`:**

| | |
|---|---|
| Forward slashes | `D:/Cyber doc test` ✅ |
| Or doubled backslashes | `D:\\Cyber doc test` ✅ |
| Single backslashes fail | `D:\Cyber doc test` ❌ |
| Must be absolute | `./docs` ❌ |
| Network share: UNC only | `//10.0.0.250/Cyber doc test` ✅ |
| Never a mapped drive letter | `Z:/` ❌ — drive letters do not exist for a Windows service |

**Connection string — `DATABASE_URL`:**

Format: `mysql://USERNAME:PASSWORD@HOST:PORT/DATABASE`

If the password contains any of these characters it **must** be encoded, or the string is read incorrectly:

| Character | Write as |
|---|---|
| `@` | `%40` |
| `:` | `%3A` |
| `/` | `%2F` |
| `#` | `%23` |
| `?` | `%3F` |
| `%` | `%25` |

Example — password `xyz@4567` becomes:

```ini
DATABASE_URL="mysql://xyz:xyz%404567@10.0.0.250:3306/cyber_tracker"
```

The `@` inside the password becomes `%40`. The `@` separating password from host stays.

> ### 🔒 This file contains credentials
>
> `server/.env` holds a live API key and the database password. Keep the folder somewhere only administrators can read, and do not place it on a shared drive or in source control.

---

## Step 4 — Install the server's dependencies

Even if `server\node_modules` was copied across, reinstalling is safer — it guarantees the libraries match this machine.

```powershell
cd D:\CyberTracker\server
npm install
```

Takes a minute or two and needs internet access. Warnings are normal; errors are not.

### What it installs

| Package | Purpose |
|---|---|
| `express` | The web server |
| `mysql2` | Connects to MySQL |
| `dotenv` | Reads the `.env` file |
| `cors` | Cross-origin headers |

> **No internet on the server?** Copy the `server\node_modules` folder from the supplied project instead of running `npm install`. It will work provided both machines are Windows.

### Check it worked

A `node_modules` folder exists inside `server`, and the command ended without errors.

---

## Step 5 — Test run

Before creating a service, confirm it works when started by hand.

```powershell
cd D:\CyberTracker\server
npm start
```

### A successful start prints exactly this

```
Serving the built frontend from D:\CyberTracker\dist
OpenAI API proxy listening on http://0.0.0.0:8787
MySQL connected — shared storage ready.
```

Three lines, three confirmations:

| Line | Confirms |
|---|---|
| `Serving the built frontend…` | The interface was found |
| `listening on http://0.0.0.0:8787` | The application is running |
| `MySQL connected — shared storage ready.` | **The database is reachable and the tables are correct** |

That third line is your confirmation that the existing tables are working. If it appears, no database work is needed.

> **Anything other than these three lines?** See [Startup messages](#startup-messages) before continuing.

### Check it worked

On the server, browse to:

```
http://localhost:8787
```

The Cyber Tracker interface should load.

Press `Ctrl+C` to stop it, then continue to Step 6.

---

## Step 6 — Run it as a Windows service

`npm start` stops the moment you close the window or reboot. A service runs in the background and starts automatically.

Download [NSSM](https://nssm.cc/download) (a small free utility), unzip it, then from an **Administrator** PowerShell:

### Create the service

```powershell
nssm install CyberTracker "C:\Program Files\nodejs\node.exe" "D:\CyberTracker\server\server.js"
nssm set CyberTracker AppDirectory "D:\CyberTracker\server"
nssm set CyberTracker DisplayName "Cyber Tracker"
nssm set CyberTracker Description "Cyber complaint case tracker"
nssm set CyberTracker Start SERVICE_AUTO_START
```

### Enable logging

```powershell
mkdir D:\CyberTracker\logs
nssm set CyberTracker AppStdout "D:\CyberTracker\logs\out.log"
nssm set CyberTracker AppStderr "D:\CyberTracker\logs\err.log"
nssm set CyberTracker AppRotateFiles 1
```

Without this there is no record of what the application did, which makes any future problem far harder to diagnose.

### ⚠️ Set the account it runs as

**The service must run as an account that can write to `FILES_ROOT`.**

```powershell
nssm set CyberTracker ObjectName "DOMAIN\serviceaccount" "password"
```

> **If `FILES_ROOT` is a network share (`//10.0.0.250/...`), this is mandatory.**
>
> Windows services run by default as `LocalSystem`, which **has no network credentials**. It cannot reach any network share. The application will appear to work perfectly — cases will save, no errors will show — but **no documents will ever be written**.
>
> This is by far the most common cause of a deployment that looks successful but isn't. Either use a local folder (Case A in Step 3), or set a domain account here.

### Start it

```powershell
nssm start CyberTracker
```

### Check it worked

```powershell
Get-Service CyberTracker
```

Status must be **Running**. Then check the log shows the same three lines as Step 5:

```powershell
Get-Content D:\CyberTracker\logs\out.log -Tail 10
```

### Service commands for later

| Command | Purpose |
|---|---|
| `nssm start CyberTracker` | Start |
| `nssm stop CyberTracker` | Stop |
| `nssm restart CyberTracker` | Restart — after any update |
| `nssm edit CyberTracker` | Open the settings window |
| `nssm remove CyberTracker confirm` | Uninstall the service |

---

## Step 7 — Open the firewall

So the team's browsers can reach the application. From an **Administrator** PowerShell:

```powershell
New-NetFirewallRule -DisplayName "Cyber Tracker" -Direction Inbound -LocalPort 8787 -Protocol TCP -Action Allow
```

> ### Do not open MySQL's port
>
> If MySQL is on this same server, leave port **3306 closed**. Only the local application connects to it. Opening it exposes the database to the whole network for no benefit.

### Check it worked

From a **different** computer:

```
http://<server-ip>:8787
```

The application loads. **This is the address to give your team.**

---

## Verify the deployment

Six checks, in order. Each tests a different link in the chain, so a failure tells you exactly where the problem is.

### ✅ 1. The application responds

`http://<server-ip>:8787` loads from another machine.

*Fails?* Service not running, firewall closed, or wrong IP.

---

### ✅ 2. The database is connected

Open `http://<server-ip>:8787/api/health` — you should see:

```json
{"ok":true,"apiKeyConfigured":true,"databaseConfigured":true}
```

All three must be `true`.

| Field | If `false` |
|---|---|
| `apiKeyConfigured` | `OPENAI_API_KEY` missing from `.env` |
| `databaseConfigured` | `DATABASE_URL` missing from `.env` |

---

### ✅ 3. The documents folder is readable

Click the **Documents** tab. It displays without error (empty is fine if nothing has been uploaded yet).

*Fails?* `FILES_ROOT` points somewhere that does not exist, or the service account cannot read it.

---

### ✅ 4. A full upload works — the real test

Upload one document, then confirm **all three**:

| Confirm | Where | Proves |
|---|---|---|
| A case appears in **Master data** | The application | Database writing works |
| A new folder appeared under `FILES_ROOT`, named `Year\Month\ComplaintNumber` | Windows Explorer on the server | Disk writing works |
| The file opens from the **Documents** tab | The application | Reading files back works |

> **If the case appears but no folder does** — the service account cannot write to `FILES_ROOT`. This is the `LocalSystem` problem from Step 6.
>
> For the exact reason, open the browser's developer tools (**F12** → **Console**) during an upload. A failed save reports `⚠️ N document(s) NOT saved to disk` along with the cause.

---

### ✅ 5. Two people see the same data

The entire point of the deployment.

1. On **computer A**, upload a document
2. On **computer B**, open the application

B must see A's case, and be able to open its document.

*Fails?* The two are pointed at different servers, or one still has an old local copy running.

---

### ✅ 6. It survives a reboot

```powershell
Restart-Computer
```

After the server comes back, open the application again **without starting anything manually**.

*Fails?* The service is not set to start automatically — repeat the `SERVICE_AUTO_START` line in Step 6.

---

## Ongoing operations

### Backups

**Two things must be backed up.** Doing only one leaves you with case records pointing at missing documents, or documents nobody can identify.

**1. The database**

```powershell
mysqldump -u root -p cyber_tracker > D:\Backups\cyber_tracker_2026-08-14.sql
```

**2. The documents folder** — copy the whole of `FILES_ROOT`.

**Automate both** with Task Scheduler:

```powershell
$date = Get-Date -Format "yyyy-MM-dd"
$backupDir = "D:\Backups\$date"
New-Item -ItemType Directory -Force -Path $backupDir

& "C:\Program Files\MySQL\MySQL Server 8.0\bin\mysqldump.exe" -u root -pYOURPASSWORD cyber_tracker > "$backupDir\database.sql"
Copy-Item -Path "D:\Cyber doc test" -Destination "$backupDir\documents" -Recurse
```

**Keep copies off the server.** A backup on the same disk protects against mistakes, not against disk failure.

---

### Deploying an update later

When you receive an updated project folder:

```powershell
# 1. Stop the service
nssm stop CyberTracker

# 2. Back up first — one minute now can save a day later

# 3. Copy the new files over the old ones
#    KEEP the existing server\.env — do not overwrite it

# 4. Update the server's libraries (only if told they changed)
cd D:\CyberTracker\server
npm install

# 5. Start again
nssm start CyberTracker
```

> **If the update includes changed source code rather than a pre-built `dist`**, the interface must be rebuilt before starting:
> ```powershell
> cd D:\CyberTracker
> npm install        # root libraries — needed for building
> npm run build
> ```
> Without this the server keeps serving the previous version, making the update appear to have done nothing.

**If the update changes the database**, run the updated `schema.sql` before starting the service:

```powershell
mysql -u root -p < D:\CyberTracker\server\schema.sql
```

It is always safe to run — every statement is `IF NOT EXISTS` and nothing is deleted or overwritten.

---

### Routine checks

| Frequency | Check |
|---|---|
| Weekly | Backups are being created, and are not zero bytes |
| Weekly | `Get-Service CyberTracker` shows Running |
| Monthly | Free disk space where `FILES_ROOT` lives — documents accumulate |
| Monthly | `D:\CyberTracker\logs\err.log` for repeating errors |
| Occasionally | Restore a backup into a test database. An untested backup is not a backup. |

---

# Reference

## Configuration settings

All in `server/.env`:

| Setting | Required | Description |
|---|---|---|
| `OPENAI_API_KEY` | Yes | AI service key. Without it, document extraction fails; everything else works. |
| `DATABASE_URL` | Yes | MySQL connection string. Without it, nothing saves. |
| `FILES_ROOT` | No | Where documents are stored. Defaults to `C:\Complaints` if omitted. |
| `PORT` | No | Port to listen on. Defaults to `8787`. |

---

## Startup messages

| Message | Meaning | Action |
|---|---|---|
| `Serving the built frontend from …` | Interface found | None — correct |
| `OpenAI API proxy listening on http://0.0.0.0:8787` | Application running | None — correct |
| `MySQL connected — shared storage ready.` | Database reachable, tables correct | None — correct |
| `No dist/ build found — running API only.` | The `dist` folder is missing | Copy it from the supplied project, or rebuild (see Updates) |
| `⚠️ DATABASE_URL is not set` | Missing from `.env` | Add it (Step 3) |
| `⚠️ MySQL not reachable` | Cannot connect | Check host, port, firewall, and that MySQL is running |
| `⚠️ Connected, but this database user lacks the rights to create/alter tables` | The account cannot modify the schema | **Harmless — the tables already exist.** Only act if tables are genuinely missing. |
| `⚠️ OPENAI_API_KEY is not set` | Missing from `.env` | Add it — extraction fails until you do |
| `Added version column…` / `Added deleted_at column…` | An older database was upgraded automatically | None — correct |
| `Migrated N case(s)…` | Data moved from an older storage format | None — happens once |

---

## Troubleshooting

### `EADDRINUSE: address already in use`

Something already occupies that port, usually an earlier instance still running.

```powershell
Get-CimInstance Win32_Process -Filter "Name='node.exe'" |
  Where-Object { $_.CommandLine -like '*server.js*' } |
  Select-Object ProcessId, CommandLine

Stop-Process -Id <the-id> -Force
```

Closing a terminal window does not always stop the process inside it.

---

### `ETIMEDOUT` connecting to MySQL

**The database machine cannot be reached at all.** This is a network problem, not a password problem.

```powershell
Test-NetConnection 10.0.0.250 -Port 3306
```

- `TcpTestSucceeded : False` → firewall or routing. Involve your network administrator.
- `True` → the network is fine; the problem is elsewhere.

---

### `ER_ACCESS_DENIED_ERROR`

The opposite: the database **was** reached, but the login was refused.

- Wrong username or password
- Special characters in the password not encoded (see Step 3)
- The MySQL user is not permitted to connect from this server's address

---

### Uploads succeed but no files appear in the folder

Almost always permissions, and usually the `LocalSystem` problem.

1. Confirm `FILES_ROOT` in `.env` is correct and absolute
2. Confirm the service account has **Modify** rights on that folder
3. If it is a network share, confirm the service is **not** running as `LocalSystem` (Step 6)
4. Open the browser console (**F12**) during an upload — the reason is reported there

---

### The interface loads but looks out of date

The `dist` folder is from an older version. Copy the current one across, or rebuild (see Updates).

---

### Cases save but colleagues cannot see them

Everyone must use the **same server address**. If someone still runs an old local copy, they are looking at an entirely different database. Confirm every browser points at `http://<server-ip>:8787`.

---

## Quick reference card

| | |
|---|---|
| **Application URL** | `http://<server-ip>:8787` |
| **Health check** | `http://<server-ip>:8787/api/health` |
| **Configuration** | `D:\CyberTracker\server\.env` |
| **Documents** | `FILES_ROOT`, as `Year\Month\ComplaintNumber` |
| **Logs** | `D:\CyberTracker\logs\` |
| **Start / stop / restart** | `nssm start\|stop\|restart CyberTracker` |
| **Back up database** | `mysqldump -u root -p cyber_tracker > backup.sql` |
| **Back up documents** | Copy the `FILES_ROOT` folder |
| **Database script** (rarely needed) | `D:\CyberTracker\server\schema.sql` |
