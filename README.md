# Clan Operations & Analytics Automation Tool

**Excel/VBA + Python automation that replaced repetitive manual coordination for a 50+ member online community.**

I built this to solve a real workflow problem: running a large, active Clash of Clans group meant hours of copy-pasting assignments, hand-checking qualification rules, cleaning reports, and manually verifying new Discord members. Over several months, I turned that process into a structured internal operations system spanning Excel, VBA, REST APIs, and a Python Discord bot.

> Personal project. Not affiliated with Supercell or Discord.

**Core focus:** process automation · VBA · Python (`asyncio`) · REST API integration · webhook messaging · data validation · environment-based configuration

---
<img width="1311" height="412" alt="Screenshot 2026-11-12 192758" src="https://github.com/user-attachments/assets/511a813c-e09d-421b-845e-4273beb853df" />


## The Problem

Managing the group manually created recurring friction:

- Assignments were copied and updated by hand every cycle.
- Member performance was tracked manually across multiple events.
- Qualification rules were checked by eye, which was slow and error-prone.
- Public reports needed manual cleanup to hide admin notes and formulas.
- Discord announcements were drafted and sent by hand, with a risk of spamming the channel.
- New members had to be manually asked to provide their in-game username, which took time and was unsafe.

As the roster changed week to week, this became slow and easy to get wrong.

## The Solution

The system centralizes operational data and automates each repetitive step. A typical cycle:

1. Update the roster or event data.
2. Run the assignment generator.
3. Review generated assignments and performance flags.
4. Generate a clean public report.
5. Send grouped Discord notifications via webhook.
6. New members self-verify through the Discord bot, with no moderator needed.

The goal isn't to remove human judgment. It's to remove copy-paste, manual formatting, and admin overhead so decisions can happen faster.

---

## Core Features

### 1. Assignment Automation (VBA)
- Bulk assignment generation in a single run
- Handles Unicode names and special characters
- Supports variable roster sizes without restructuring the workbook
- Reusable worksheet structure with prompt-driven defaults

### 2. Performance Tracking (Excel + VBA)
- Dynamic arrays (`UNIQUE`, `FILTER`) for roster deduplication and filtering
- `XLOOKUP` to match roster entries to historical records
- `COUNTIFS` for participation and performance metrics
- Rule-based logic that automatically flags members who meet qualification conditions across multiple events
<img width="2115" height="1062" alt="Screenshot 2026-11-12 192741" src="https://github.com/user-attachments/assets/dae41f0d-133c-48f2-9ac2-127e0206b252" />

### 3. Public Report Generation (VBA)
- Duplicates reporting sheets into a new workbook
- Converts formulas to static values
- Hides admin columns and removes unused tabs
- Keeps internal logic and notes separate from what gets shared

### 4. Discord Webhook Notifications (VBA)
- JSON payload construction and HTTP requests
- Grouped, priority-ordered assignment messages
- Batched mentions to avoid flooding the channel
- Delays between requests to respect rate limits
- Optional scheduled follow-ups

### 5. Discord Verification Bot (Python)
A standalone bot (`bot/verify_bot.py`) that verifies players against the official Clash of Clans API and syncs their Discord profile.

**How it works**
1. An admin runs `!spawn_verify` to post a persistent verification panel.
2. A member clicks **Verify Account** and fills in a modal with their player tag and in-game API token.
3. The bot calls the Clash of Clans `verifytoken` endpoint to confirm the user actually owns the account.
4. On success, it fetches the player profile, assigns the verified role, and sets the member's nickname to their in-game name.

**Technical implementation**
- **Async architecture:** Built on `discord.py` and `aiohttp` so API calls never block the bot.
- **Persistent views:** The verification panel uses `timeout=None` with fixed `custom_id`s, registered in `setup_hook`, so buttons keep working after a bot restart.
- **Idempotent updates:** Re-verifying doesn't duplicate roles. The bot detects whether the member is already verified, only needs a nickname refresh, or needs full setup.
- **Input handling:** Normalizes tags (uppercase, adds `#`), URL-encodes them for the API, and truncates names to Discord's 32-character nickname limit.
- **Defensive error handling:** Distinct handling for API failures (including 403 errors from an outdated IP whitelist), network errors, Discord permission errors, and unexpected exceptions, each with a clear ephemeral message and a log entry.
- **Privacy-conscious UX:** All responses are ephemeral, so tags and tokens are never exposed in public channels.
- **Fail-fast configuration:** The bot exits with a critical log if required environment variables are missing.

---
<img width="1258" height="867" alt="Screenshot 2026-11-12 192819" src="https://github.com/user-attachments/assets/99cd5793-9cad-4773-b3d2-473f6111e482" />
## Technical Stack

| Area | Technologies |
|------|-------------|
| Core Automation | Excel, VBA |
| Discord Bot | Python 3, `discord.py`, `aiohttp`, `asyncio` |
| Data & Analytics | Dynamic arrays, `XLOOKUP`, `COUNTIFS`, `Scripting.Dictionary` |
| APIs & Web | REST APIs (Supercell, Discord), JSON payloads, `WinHttpRequest`, `curl.exe`, webhooks |
| Practices | Environment-based secrets, logging, idempotent operations, rate-limit handling |
| Environment | Windows, Discord Developer Portal |

---

## Installation

The whole setup is automated by **`scripts/install.ps1`** (Windows — the only place
Excel/VBA runs). One command downloads the latest workbook from GitHub Releases,
injects your configuration into every VBA module, sets up the bot's Python
environment, and imports the modules into the workbook for you.

### 1. Configure once — single source of truth

Copy `config.example.env` to `config.env` and fill in each value **one time**.
Variables that are repeated across scripts (the Supercell API token lives in two
modules, the announcement webhook in two more) are injected everywhere
automatically — no more hunting through `.bas` files:

```ini
COC_API_TOKEN=...                  # developer.clashofclans.com (whitelist your IP!)
CLAN_TAG=ABC123XY                  # installer derives both plain & %23-encoded forms
DISCORD_WEBHOOK_ASSIGNMENTS=...    # SendPingsToDiscord.bas
DISCORD_WEBHOOK_ANNOUNCEMENTS=...  # SendPingsToDiscord.bas + PublishToDiscord.bas
DISCORD_ROLE_ID=...                # role @mentioned in announcements
DISCORD_BOT_TOKEN=...              # -> written into bot/.env for verify_bot.py
VERIFIED_ROLE_ID=...               # -> written into bot/.env
PUBLIC_REPORT_DIR=C:\...\ClanOps   # where PublishToDiscord.bas saves Public_War_Log.xlsx
```

`config.env` and `bot/.env` are git-ignored so secrets never get committed.

### 2. Run the installer

```powershell
powershell -ExecutionPolicy Bypass -File scripts\install.ps1
```

Pipeline steps (each printed as it runs):
1. **Fetch workbook** — downloads the latest `.xlsm` asset from the [Releases page](https://github.com/ElsaCounteragent/clan-ops-analytics-tool/releases) (or pass `-Workbook C:\path\to\file.xlsm` to use a local copy).
2. **Inject config** — `scripts/inject_config.py` replaces the placeholder constants in all `vba/*.bas` copies (`--check` flag does a dry run first).
3. **Bot setup** — creates `bot\.venv`, installs `requirements.txt`, writes `bot\.env`.
4. **Import modules** — automates Excel via a small VBScript to import every configured `.bas` into the workbook and save (needs *Trust access to the VBA project object model* under File → Options → Trust Center; skip with `-NoImport` and import manually via Alt+F11 → File → Import File).
5. Prints the install folder layout and next steps.

Everything lands in `.\clanops-install\` — the original repo files stay untouched.

### 3. Updating

Pull the new code and re-run the same command:

```powershell
git pull
powershell -ExecutionPolicy Bypass -File scripts\install.ps1
```

Your `config.env` is reused, so an update takes seconds and can't drift between
modules. A Linux/macOS helper (`scripts/install.sh`) does steps 1–3 for preparing
the configured modules to carry to a Windows machine.

### 4. Quick demo / smoke test

```powershell
# Preview what would be injected without touching anything:
python scripts\inject_config.py --config config.env --check

# Workbook: open clanops-install\ClanOps_*.xlsm, enable macros, run AutoScanLiveWar
#   -> should pull live war data from the CoC API into the WarTracker sheet.

# Bot: start it and post the verification panel in a test channel:
cd clanops-install\bot ; .\.venv\Scripts\python verify_bot.py
#   -> !spawn_verify (admin), then click "Verify Account" and complete the modal.

# Webhooks: sanity-check them before wiring into the sheets:
curl -X POST -H "Content-Type: application/json" -d "{\"content\":\"ClanOps test ping\"}" <your-webhook-url>
```

Expected results: the tracker sheet fills with attack data within the API rate
budget, the bot DMs an ephemeral success message and applies the verified role,
and each webhook posts exactly one grouped message.

---

## Repository Structure

```text
├── vba/                          # VBA modules (imported into the release workbook)
├── bot/
│   ├── verify_bot.py             # Discord verification bot (Python)
│   └── requirements.txt          # Bot dependencies
├── scripts/
│   ├── install.ps1               # Windows one-shot installer/updater
│   ├── install.sh                # Linux/macOS prep helper
│   └── inject_config.py          # Single-source config injector for .bas + bot/.env
├── config.example.env            # Template: set every variable ONCE here
├── .env.example                  # Raw bot env template (used if you skip the installer)
└── README.md
```
