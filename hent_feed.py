#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
hent_feed.py - henter Itslearning-kalenderfeed og skriver varsler.json.

Kjores automatisk av GitHub Actions hver morgen (varsler.yml).
Feed-URL-en (som innholder PersonId og Guid) er hemmelig:
den ligget i Actions-secrets som ITS_FEED - ALDRI i en fil i repoet.

Logikk, bevisst enkel:
  1. Hent .ics-feeden (webcal:// byttes til https://).
  2. Parse VEVENT-blokkene med bare standardbiblioteket.
  3. Behold hendelser fra i dag og 60 dager frem.
  4. "Nye" = titler som ikke fantes i forrige varsler_state.json.
  5. Skriv varsler.json {checked, new, items} - det appen viser.
  6. Oppdater varsler_state.json med alle titler, sa samme tittel
     aldri telles som ny to ganger.
"""

import json
import os
import re
import sys
import urllib.request
from datetime import date, timedelta

STATE_FILE = "varsler_state.json"
OUT_FILE = "varsler.json"

# vanlige kurskalendertitler som ikke er lekse
NOISE = re.compile(
    r"\b(frav[æa]r|timeplan|felles|samling|møte|planlegging|konferanse|"
    r"elevsamtale|ferie|helg)\b",
    re.IGNORECASE,
)


def fetch(url: str) -> str:
    url = url.replace("webcal://", "https://", 1)
    req = urllib.request.Request(url, headers={"User-Agent": "lekse-varsler/1.0"})
    with urllib.request.urlopen(req, timeout=30) as resp:
        return resp.read().decode("utf-8", "replace")


def unfold(text: str):
    """RFC5545: linjer kan vaere foldet med CRLF + mellomrom."""
    text = text.replace("\r\n", "\n")
    out = []
    for line in text.split("\n"):
        if line[:1] in (" ", "\t") and out:
            out[-1] += line[1:]
        else:
            out.append(line)
    return out


def parse_ics(text: str):
    events = []
    block = None
    for line in unfold(text):
        if line == "BEGIN:VEVENT":
            block = {}
            continue
        if line == "END:VEVENT":
            if block is not None:
                events.append(block)
            block = None
            continue
        if block is None or ":" not in line:
            continue
        key, _, val = line.partition(":")
        key = key.split(";")[0].strip().upper()
        val = (val.replace("\\,", ",").replace("\\;", ";")
                  .replace("\\N", "\n").replace("\\n", "\n"))
        if key == "SUMMARY" and "title" not in block:
            block["title"] = val.strip()
        elif key == "DTSTART" and "dtstart" not in block:
            m = re.search(r"(\d{4})(\d{2})(\d{2})", val)
            if m:
                block["dtstart"] = "{}-{}-{}".format(*m.groups())
        elif key == "DTEND" and "dtend" not in block:
            m = re.search(r"(\d{4})(\d{2})(\d{2})", val)
            if m:
                block["dtend"] = "{}-{}-{}".format(*m.groups())
    return events


def main() -> int:
    url = os.environ.get("ITS_FEED", "")
    if not url:
        print("ITS_FEED er ikke satt - hopper over.", file=sys.stderr)
        print("Lokalt: export ITS_FEED='https://osloskolen.itslearning.com/Calendar/...'", file=sys.stderr)
        return 0  # ikke en feil i Actions

    try:
        text = fetch(url)
    except Exception as exc:
        print("Kunne ikke hente feeden: %r" % (exc,), file=sys.stderr)
        return 1

    events = parse_ics(text)
    today = date.today().isoformat()
    horizon = (date.today() + timedelta(days=60)).isoformat()

    upcoming = [
        ev for ev in events
        if ev.get("dtstart") and today <= ev["dtstart"] <= horizon and ev.get("title")
    ]
    upcoming.sort(key=lambda ev: ev["dtstart"])

    prev_titles = set()
    if os.path.exists(STATE_FILE):
        try:
            with open(STATE_FILE, encoding="utf-8") as fh:
                prev_titles = set(json.load(fh).get("titles", []))
        except Exception:
            prev_titles = set()

    seen_now = set(prev_titles)
    fresh = []
    for ev in upcoming:
        title = ev["title"]
        seen_now.add(title)
        if title not in prev_titles and not NOISE.search(title):
            fresh.append({
                "title": title,
                "due": ev["dtstart"],
                "end": ev.get("dtend", ""),
            })

    out = {
        "checked": today,
        "new": len(fresh),
        "items": fresh[:8],
    }

    with open(OUT_FILE, "w", encoding="utf-8") as fh:
        json.dump(out, fh, ensure_ascii=False, indent=2)
        fh.write("\n")

    with open(STATE_FILE, "w", encoding="utf-8") as fh:
        json.dump({"titles": sorted(seen_now)}, fh, ensure_ascii=False, indent=2)
        fh.write("\n")

    print("varsler.json: %d ny(e) av %d kommende hendelser." % (len(fresh), len(upcoming)))
    return 0


if __name__ == "__main__":
    sys.exit(main())
