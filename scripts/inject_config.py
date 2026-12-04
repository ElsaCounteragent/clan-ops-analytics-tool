#!/usr/bin/env python3
"""
inject_config.py -- single-source-of-truth config injector for ClanOps.

Reads a filled-in config.env KEY=VALUE file and substitutes the placeholder
constants inside vba/*.bas modules and writes bot/.env for verify_bot.py.

Variables that are repeated across modules (e.g. the Supercell API token in
AutoScanLiveWar.bas AND SyncCWLLiveData.bas, or the announcement webhook in
SendPingsToDiscord.bas AND PublishToDiscord.bas) are set once in config.env
and injected everywhere automatically.

Usage:
    python scripts/inject_config.py --config config.env [--vba-dir vba] [--bot-dir bot]
    python scripts/inject_config.py --config config.env --check   # dry run: report only
"""
import argparse
import os
import re
import sys

# ---------------------------------------------------------------------------
# Injection table:  (module file, constant name, config key, transform)
# `transform` normalizes user input to the exact form the module expects.
# ---------------------------------------------------------------------------
def url_tag(v):        # "#ABC12" / "ABC12" -> "%23ABC12" (URL-encoded tag)
    v = v.strip().lstrip("#").upper()
    return "%23" + v

def plain_tag(v):      # "%23ABC12" / "#abc12" -> "ABC12"
    return v.strip().replace("%23", "").lstrip("#").upper()

def join_report(v):    # dir -> dir\Public_War_Log.xlsx
    return v.rstrip("\\/").replace("/", "\\") + "\\Public_War_Log.xlsx"

INJECTIONS = [
    ("AutoScanLiveWar.bas",    "API_TOKEN",                "COC_API_TOKEN",              str.strip),
    ("AutoScanLiveWar.bas",    "CLAN_TAG",                 "CLAN_TAG_ENCODED_OR_TAG",    url_tag),
    ("SyncCWLLiveData.bas",    "API_TOKEN",                "COC_API_TOKEN",              str.strip),
    ("SyncCWLLiveData.bas",    "CLAN_TAG",                 "CLAN_TAG",                   plain_tag),
    ("SendPingsToDiscord.bas", "WEBHOOK_URL_ASSIGNMENTS",  "DISCORD_WEBHOOK_ASSIGNMENTS",str.strip),
    ("SendPingsToDiscord.bas", "WEBHOOK_URL_ANNOUNCEMENT", "DISCORD_WEBHOOK_ANNOUNCEMENTS", str.strip),
    ("SendPingsToDiscord.bas", "DISCORD_ROLE_ID",          "DISCORD_ROLE_ID",            str.strip),
    ("PublishToDiscord.bas",   "DISCORD_WEBHOOK_URL",      "DISCORD_WEBHOOK_ANNOUNCEMENTS", str.strip),
    ("PublishToDiscord.bas",   "PUBLIC_FILE_PATH",         "PUBLIC_REPORT_DIR",          join_report),
]

# Keys written verbatim into bot/.env (consumed by bot/verify_bot.py)
BOT_ENV_KEYS = ["DISCORD_BOT_TOKEN", "COC_API_TOKEN", "VERIFIED_ROLE_ID"]

PLACEHOLDER_VALUES = {  # values that mean "not configured yet"
    "your_supercell_api_key_here", "your_clan_tag_here", "your_discord_bot_token_here",
    "your_discord_webhook_url_here", "your_discord_role_id_here", "%23clantag",
    "your_clantag", "000000000000000000", "https://discord.com/api/webhooks/xxxx/yyyy",
}

def load_config(path):
    cfg = {}
    with open(path, encoding="utf-8-sig") as f:
        for line in f:
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            k, _, v = line.partition("=")
            cfg[k.strip()] = v.strip().strip('"').strip("'")
    # Derive CLAN_TAG_ENCODED from CLAN_TAG when left blank (one value, two forms).
    if not cfg.get("CLAN_TAG_ENCODED"):
        cfg["CLAN_TAG_ENCODED_OR_TAG"] = cfg.get("CLAN_TAG_ENCODED") or cfg.get("CLAN_TAG", "")
    else:
        cfg["CLAN_TAG_ENCODED_OR_TAG"] = cfg["CLAN_TAG_ENCODED"]
    return cfg

def validate(cfg, interactive=False):
    problems = []
    needed = sorted({key for (_, _, key, _) in INJECTIONS if key != "CLAN_TAG_ENCODED_OR_TAG"} | set(BOT_ENV_KEYS))
    for key in needed:
        val = cfg.get(key, "")
        if not val or val.lower() in PLACEHOLDER_VALUES:
            if interactive:
                val = input(f"  Enter value for {key}: ").strip()
                cfg[key] = val
            else:
                problems.append(key)
    return problems

def escape_vba(v):
    return v.replace('"', '""')

def inject_bas(text, const, value):
    """Replace `Private Const <const> As String = "..."` preserving trailing comments."""
    pattern = re.compile(
        r'(Private\s+Const\s+' + re.escape(const) + r'\s+As\s+String\s*=\s*)"[^"]*"',
        re.IGNORECASE)
    new, n = pattern.subn(lambda m: m.group(1) + '"' + escape_vba(value) + '"', text)
    return new, n

def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--config", required=True, help="Filled-in config.env file")
    root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    ap.add_argument("--vba-dir", default=os.path.join(root, "vba"))
    ap.add_argument("--bot-dir", default=os.path.join(root, "bot"))
    ap.add_argument("--check", action="store_true", help="Dry run: report what would change")
    ap.add_argument("--interactive", action="store_true", help="Prompt for missing values")
    args = ap.parse_args()

    cfg = load_config(args.config)
    problems = validate(cfg, interactive=args.interactive)
    if problems:
        print("ERROR: these config.env keys are missing or still placeholders:")
        for p in problems:
            print(f"  - {p}")
        sys.exit(2)

    changed = 0
    for module, const, key, fn in INJECTIONS:
        path = os.path.join(args.vba_dir, module)
        if not os.path.isfile(path):
            print(f"WARN: {module} not found, skipping"); continue
        with open(path, encoding="utf-8") as f:
            text = f.read()
        value = fn(cfg[key]) if cfg[key] else ""
        new_text, n = inject_bas(text, const, value)
        if n == 0:
            print(f"WARN: placeholder for {const} not found in {module} "
                  "(already customized? check manually)")
            continue
        if args.check:
            print(f"would inject  {module:24s} {const:26s} <- {key}")
        else:
            with open(path, "w", encoding="utf-8", newline="") as f:
                f.write(new_text)
            print(f"injected      {module:24s} {const:26s} <- {key}")
        changed += n

    env_path = os.path.join(args.bot_dir, ".env")
    lines = [f"{k}={cfg.get(k, '')}" for k in BOT_ENV_KEYS]
    if args.check:
        print(f"would write     bot/.env ({len(BOT_ENV_KEYS)} keys)")
    else:
        with open(env_path, "w", encoding="utf-8") as f:
            f.write("\n".join(lines) + "\n")
        print(f"wrote           {env_path}")

    print(f"\nDone: {changed} constant replacement(s) applied.")
    if args.check:
        print("(dry run -- nothing was written; drop --check to apply)")

if __name__ == "__main__":
    main()
