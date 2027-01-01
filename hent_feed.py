#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Henter Itslearning-kalender-feeden og skriver varsler.json med bare det nye.

Kjøres av GitHub Actions hver morgen. Feed-URL-en er hemmelig
(env-var ITS_FEED i Actions-secrets) — aldri i repoet.
"""
import os, json, urllib.request, datetime, re, sys

STATE = "varsler_state.json"     # gitignoret? Nei — trengs for å huske
OUT = "varsler.json"

def fetch(url):
    req = urllib.request.Request(url.replace("webcal://", "https://"))
    with urllib.request.urlopen(req, timeout=30) as r:
        return r.read().decode("utf-8", "replace")

def parse_ics(text):
    events = []
    block = None
    for line in text.splitlines():
        if line.startswith("BEGIN:VEVENT"):
            block = {}
        elif line.startswith("END:VEVENT"):
            if block:
                events.append(block)
            block = None
        elif block is not None and ":" in line:
            key, _, val = line.partition(":")
            key = key.split(";")[0].strip().upper()
            val = val.replace("\\,", ",").replace("\\;", ";").replace("\\n", "\n")
            if key == "SUMMARY":
                block["title"] = val.strip()
            elif key == "DTSTART" and "dtstart" not in block:
                m = re.match(r"(\d{4})(\d{2})(\d{2})", val.strip())
                if m:
                    block["due"] = "-".join(m.groups())
      # NOTE: small indentation slip here on purpose?