#!/usr/bin/env python3
"""
Multi-Provider IMAP Email Manager
Supports: AOL | Outlook | Hotmail | ProtonMail (via Bridge)

Requirements: Python 3.7+  — no third-party libraries needed.

ProtonMail note: install and run ProtonMail Bridge first.
  Bridge IMAP listens on 127.0.0.1:1143 (check Bridge settings for your port).
  Use your Bridge password, not your ProtonMail account password.

AOL / Outlook app-password note:
  If you have 2-Step Verification enabled, generate an App Password:
    AOL     → myaccount.aol.com → Security → Generate app password
    Outlook → account.microsoft.com → Security → App passwords
"""

import imaplib
import email
import ssl
import json
import os
import sys
import re
import getpass
from email.header import decode_header
from datetime import datetime, timedelta
from collections import Counter

# ── Provider presets ─────────────────────────────────────────────────────────
PROVIDERS = {
    "aol":      {"host": "imap.aol.com",             "port": 993,  "ssl": True},
    "outlook":  {"host": "outlook.office365.com",    "port": 993,  "ssl": True},
    "hotmail":  {"host": "outlook.office365.com",    "port": 993,  "ssl": True},
    "proton":   {"host": "127.0.0.1",                "port": 1143, "ssl": False},
    "custom":   {"host": "",                         "port": 993,  "ssl": True},
}

PROFILES_FILE = os.path.join(os.path.dirname(__file__), "email_profiles.json")

# ── Profile helpers ───────────────────────────────────────────────────────────
def load_profiles():
    if os.path.exists(PROFILES_FILE):
        with open(PROFILES_FILE) as f:
            return json.load(f)
    return {}

def save_profiles(profiles):
    with open(PROFILES_FILE, "w") as f:
        json.dump(profiles, f, indent=2)
    print(f"  Profiles saved to {PROFILES_FILE}")

# ── Connection ────────────────────────────────────────────────────────────────
def connect(profile):
    provider = PROVIDERS.get(profile["provider"], {})
    host = profile.get("host") or provider["host"]
    port = int(profile.get("port") or provider["port"])
    use_ssl = profile.get("ssl", provider.get("ssl", True))

    if use_ssl:
        ctx = ssl.create_default_context()
        imap = imaplib.IMAP4_SSL(host, port, ssl_context=ctx)
    else:
        imap = imaplib.IMAP4(host, port)

    imap.login(profile["email"], profile["password"])
    return imap

# ── Decoding ──────────────────────────────────────────────────────────────────
def decode_str(raw):
    if raw is None:
        return ""
    parts = decode_header(raw)
    out = []
    for chunk, enc in parts:
        if isinstance(chunk, bytes):
            out.append(chunk.decode(enc or "utf-8", errors="replace"))
        else:
            out.append(str(chunk))
    return "".join(out)

def extract_address(from_header):
    m = re.search(r"[\w.+\-]+@[\w.\-]+", from_header)
    return m.group().lower() if m else from_header.lower()

# ── Search helpers ────────────────────────────────────────────────────────────
def search_ids(imap, criteria="ALL"):
    status, data = imap.search(None, criteria)
    return data[0].split() if status == "OK" and data[0] else []

def fetch_header(imap, eid):
    _, data = imap.fetch(eid, "(BODY.PEEK[HEADER.FIELDS (FROM SUBJECT DATE)])")
    if not data or not data[0]:
        return None
    msg = email.message_from_bytes(data[0][1])
    return {
        "from":    decode_str(msg.get("From", "")),
        "subject": decode_str(msg.get("Subject", "(no subject)")),
        "date":    msg.get("Date", ""),
    }

# ── Core operations ───────────────────────────────────────────────────────────
def _flag_and_expunge(imap, ids, label="email(s)"):
    count = len(ids)
    if not ids:
        return 0
    for eid in ids:
        imap.store(eid, "+FLAGS", "\\Deleted")
    imap.expunge()
    print(f"  Deleted {count} {label}.")
    return count

def show_stats(imap):
    imap.select("INBOX", readonly=True)
    all_ids  = search_ids(imap, "ALL")
    unread   = search_ids(imap, "UNSEEN")
    print(f"\n  Total in INBOX : {len(all_ids):,}")
    print(f"  Unread         : {len(unread):,}")

    sample = all_ids[-500:] if len(all_ids) > 500 else all_ids
    print(f"\n  Analysing {len(sample)} recent emails for top senders...")
    senders = Counter()
    for eid in sample:
        h = fetch_header(imap, eid)
        if h:
            senders[extract_address(h["from"])] += 1

    print("\n  Top 15 senders:")
    for sender, n in senders.most_common(15):
        print(f"    {n:>4}x  {sender}")

def list_folders(imap):
    _, data = imap.list()
    print("\n  Available folders:")
    for line in data:
        parts = line.decode().split('"/"')
        print(f"    {parts[-1].strip()}")

def delete_by_sender(imap, sender_query):
    imap.select("INBOX")
    ids = search_ids(imap, f'FROM "{sender_query}"')
    if not ids:
        print("  No emails found from that sender.")
        return
    confirm = input(f"  Found {len(ids)} email(s) from '{sender_query}'. Delete? (yes/no): ")
    if confirm.lower() == "yes":
        _flag_and_expunge(imap, ids, "email(s)")

def delete_older_than(imap, days):
    cutoff = (datetime.now() - timedelta(days=days)).strftime("%d-%b-%Y")
    imap.select("INBOX")
    ids = search_ids(imap, f"BEFORE {cutoff}")
    if not ids:
        print(f"  No emails older than {days} days.")
        return
    confirm = input(f"  Found {len(ids)} email(s) older than {days} days. Delete? (yes/no): ")
    if confirm.lower() == "yes":
        _flag_and_expunge(imap, ids)

def delete_by_subject(imap, keyword):
    imap.select("INBOX")
    ids = search_ids(imap, f'SUBJECT "{keyword}"')
    if not ids:
        print(f"  No emails with subject containing '{keyword}'.")
        return
    confirm = input(f"  Found {len(ids)} email(s). Delete? (yes/no): ")
    if confirm.lower() == "yes":
        _flag_and_expunge(imap, ids)

def delete_shopping_emails(imap):
    shopping_subjects = [
        "order confirmation", "your order", "order shipped",
        "shipping confirmation", "delivery update", "receipt",
        "invoice", "purchase confirmation", "payment received",
        "sale", "% off", "unsubscribe", "newsletter",
    ]
    imap.select("INBOX")
    all_ids = set()
    for kw in shopping_subjects:
        ids = search_ids(imap, f'SUBJECT "{kw}"')
        all_ids.update(ids)
    if not all_ids:
        print("  No shopping/promotional emails found.")
        return
    confirm = input(f"  Found {len(all_ids)} shopping/promo email(s). Delete all? (yes/no): ")
    if confirm.lower() == "yes":
        _flag_and_expunge(imap, list(all_ids), "shopping email(s)")

def bulk_unsubscribe_preview(imap):
    """Show senders with many emails so you can decide who to bulk-delete."""
    imap.select("INBOX", readonly=True)
    all_ids = search_ids(imap, "ALL")
    sample  = all_ids[-1000:] if len(all_ids) > 1000 else all_ids
    print(f"  Scanning {len(sample)} emails...")
    senders = Counter()
    for eid in sample:
        h = fetch_header(imap, eid)
        if h:
            senders[extract_address(h["from"])] += 1

    print("\n  High-volume senders (good candidates to bulk-delete):")
    ranked = [(s, n) for s, n in senders.most_common(30) if n >= 3]
    for i, (sender, n) in enumerate(ranked, 1):
        print(f"    {i:>2}. {n:>4}x  {sender}")

    choice = input("\n  Enter sender numbers to delete (comma-separated), or press Enter to skip: ").strip()
    if not choice:
        return
    nums = [int(x.strip()) for x in choice.split(",") if x.strip().isdigit()]
    selected = [ranked[n - 1][0] for n in nums if 1 <= n <= len(ranked)]
    imap.select("INBOX")
    for sender in selected:
        ids = search_ids(imap, f'FROM "{sender}"')
        if ids:
            print(f"  Deleting {len(ids)} from {sender}...")
            _flag_and_expunge(imap, ids)

def move_to_folder(imap):
    imap.select("INBOX")
    print("  IMAP search criteria examples:")
    print('    FROM "amazon.com"  |  SUBJECT "receipt"  |  BEFORE 01-Jan-2024')
    criteria = input("  Search criteria: ").strip()
    folder   = input("  Target folder name: ").strip()
    ids = search_ids(imap, criteria)
    if not ids:
        print("  No matching emails.")
        return
    confirm = input(f"  Move {len(ids)} email(s) to '{folder}'? (yes/no): ")
    if confirm.lower() != "yes":
        return
    for eid in ids:
        result = imap.copy(eid, folder)
        if result[0] == "OK":
            imap.store(eid, "+FLAGS", "\\Deleted")
    imap.expunge()
    print(f"  Moved {len(ids)} email(s).")

def mark_all_read(imap):
    imap.select("INBOX")
    ids = search_ids(imap, "UNSEEN")
    if not ids:
        print("  No unread emails.")
        return
    for eid in ids:
        imap.store(eid, "+FLAGS", "\\Seen")
    print(f"  Marked {len(ids)} email(s) as read.")

def inbox_zero_plan(imap):
    """Suggest a step-by-step plan to reach inbox zero based on current state."""
    imap.select("INBOX", readonly=True)
    all_ids = search_ids(imap, "ALL")
    unread  = search_ids(imap, "UNSEEN")
    cutoff_90 = (datetime.now() - timedelta(days=90)).strftime("%d-%b-%Y")
    old_ids = search_ids(imap, f"BEFORE {cutoff_90}")

    print(f"""
  ╔══════════════════════════════════════════╗
  ║  INBOX ZERO ACTION PLAN                 ║
  ╠══════════════════════════════════════════╣
  ║  Total emails  : {len(all_ids):>6,}               ║
  ║  Unread        : {len(unread):>6,}               ║
  ║  Older than 90d: {len(old_ids):>6,}               ║
  ╚══════════════════════════════════════════╝

  Recommended steps:
  1. Run "Delete shopping / promotional emails"  ← biggest quick win
  2. Run "Bulk sender cleanup"                   ← eliminate high-volume senders
  3. Run "Delete emails older than N days"       ← set 365 days to clear old clutter
  4. Run "Mark all as read"                      ← clear unread badge
  5. Move newsletters to a 'Newsletters' folder
  6. Repeat weekly to stay at zero
""")

# ── Main menu ─────────────────────────────────────────────────────────────────
def main_menu(imap, profile_name):
    while True:
        print(f"\n{'═'*50}")
        print(f"  {profile_name}")
        print("═"*50)
        print("  1.  Inbox stats & top senders")
        print("  2.  List folders")
        print("  3.  Delete all emails from a sender")
        print("  4.  Delete emails older than N days")
        print("  5.  Delete by subject keyword")
        print("  6.  Delete shopping / promotional emails")
        print("  7.  Bulk sender cleanup (top senders review)")
        print("  8.  Move emails to folder")
        print("  9.  Mark all inbox emails as read")
        print("  10. Inbox zero action plan")
        print("  11. Switch mailbox")
        print("  0.  Quit")
        print()
        choice = input("  Choose: ").strip()

        if   choice == "1":  show_stats(imap)
        elif choice == "2":  list_folders(imap)
        elif choice == "3":
            s = input("  Sender email or domain (e.g. amazon.com): ").strip()
            if s: delete_by_sender(imap, s)
        elif choice == "4":
            d = input("  Delete emails older than how many days?: ").strip()
            if d.isdigit(): delete_older_than(imap, int(d))
        elif choice == "5":
            kw = input("  Subject keyword: ").strip()
            if kw: delete_by_subject(imap, kw)
        elif choice == "6":  delete_shopping_emails(imap)
        elif choice == "7":  bulk_unsubscribe_preview(imap)
        elif choice == "8":  move_to_folder(imap)
        elif choice == "9":  mark_all_read(imap)
        elif choice == "10": inbox_zero_plan(imap)
        elif choice == "11": break
        elif choice == "0":
            print("  Goodbye!")
            sys.exit(0)

# ── Profile setup ─────────────────────────────────────────────────────────────
def setup_profile():
    print("\n  Providers: aol | outlook | hotmail | proton | custom")
    provider = input("  Provider: ").strip().lower()
    if provider not in PROVIDERS:
        print("  Unknown provider."); return None, None

    name  = input("  Profile nickname (e.g. 'my-aol'): ").strip()
    email_addr = input("  Email address: ").strip()
    password   = getpass.getpass("  Password (or App Password): ")

    profile = {"provider": provider, "email": email_addr, "password": password}

    if provider == "custom":
        profile["host"] = input("  IMAP host (e.g. imap.example.com): ").strip()
        port = input("  IMAP port [993]: ").strip()
        profile["port"] = int(port) if port.isdigit() else 993
        use_ssl = input("  Use SSL? (yes/no) [yes]: ").strip().lower()
        profile["ssl"] = use_ssl != "no"

    if provider == "proton":
        port = input("  ProtonMail Bridge IMAP port [1143]: ").strip()
        profile["port"] = int(port) if port.isdigit() else 1143
        print("  Note: use your Bridge password, not your ProtonMail password.")

    return name, profile

# ── Entry point ───────────────────────────────────────────────────────────────
def main():
    print("\n" + "═"*52)
    print("  Multi-Provider Email Manager")
    print("  AOL  |  Outlook  |  Hotmail  |  ProtonMail")
    print("═"*52)

    profiles = load_profiles()

    while True:
        names = list(profiles.keys())
        if names:
            print("\n  Saved mailboxes:")
            for i, name in enumerate(names, 1):
                p = profiles[name]
                print(f"    {i}. {name}  ({p['email']} — {p['provider']})")
            print(f"    {len(names)+1}. Add new mailbox")
            print("    0. Quit")
            choice = input("\n  Select: ").strip()
            if choice == "0":
                sys.exit(0)
            elif choice == str(len(names) + 1):
                name, profile = setup_profile()
                if not name:
                    continue
                if input("  Save profile for next time? (yes/no): ").lower() == "yes":
                    profiles[name] = profile
                    save_profiles(profiles)
                _connect_and_run(imap_connect=profile, label=name)
            elif choice.isdigit() and 1 <= int(choice) <= len(names):
                name = names[int(choice) - 1]
                _connect_and_run(imap_connect=profiles[name], label=name)
        else:
            print("\n  No saved profiles yet. Let's add your first mailbox.")
            name, profile = setup_profile()
            if not name:
                continue
            if input("  Save profile? (yes/no): ").lower() == "yes":
                profiles[name] = profile
                save_profiles(profiles)
            _connect_and_run(imap_connect=profile, label=name)

def _connect_and_run(imap_connect, label):
    cfg = PROVIDERS.get(imap_connect["provider"], {})
    host = imap_connect.get("host") or cfg.get("host", "")
    print(f"\n  Connecting to {host}...")
    try:
        imap = connect(imap_connect)
        print("  Connected successfully!")
        main_menu(imap, label)
        imap.logout()
    except imaplib.IMAP4.error as e:
        print(f"  Login failed: {e}")
        print("  Tip: check your password / App Password and try again.")
    except Exception as e:
        print(f"  Connection error: {e}")

if __name__ == "__main__":
    main()
