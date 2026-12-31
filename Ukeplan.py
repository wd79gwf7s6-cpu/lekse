#!/usr/bin/env python3
"""
ukeplan.py - gjor et ukeplan-Worddokument om til tasks.json og homework.ics.

Bruk:
    python ukeplan.py "8E uke 51.docx"
    python ukeplan.py "8E uke 51.docx" --year 2027 --out tasks.json

Skriver to filer:
  tasks.json     - oppgavene til lekse-appen
  homework.ics   - samme frister som kalenderhendelser (med paaminnelse)

Ingen installasjon trengs (bare Python 3 og standardbiblioteket).

Slik leser den dokumentet:
  1. Finner ukenummer i teksten ("Uke 51") og regner ut mandagen i den uken.
  2. Leser tabellen med overskriften "Hjemmearbeid" / "Ferdig til".
  3. Leser tabellen "Innleveringer og vurderingssituasjoner".
  4. Skriver tasks.json og homework.ics.

Den gjetter - den er ikke en fast fasit. Skriv gjerne ut tabellen den lager
og rett opp i tasks.json for hand der titlene ble rare.
"""

import argparse
import json
import re
import sys
import zipfile
from datetime import date, datetime, timedelta
from xml.etree import ElementTree as ET

NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

WEEKDAYS = {
    "mandag": 0, "tirsdag": 1, "onsdag": 2, "torsdag": 3,
    "fredag": 4, "lordag": 5, "lørdag": 5, "sondag": 6, "søndag": 6,
}

SUBJECT_MAP = [
    ("kunst", "kh"),
    ("k&h", "kh"),
    ("matematikk", "matematikk"),
    ("norsk", "norsk"),
    ("engelsk", "engelsk"),
    ("samfunnsfag", "samfunn"),
    ("naturfag", "naturfag"),
    ("krle", "krle"),
    ("kristendom", "krle"),
    ("fremmedspråk", "fremmed"),
    ("fremmedsprak", "fremmed"),
    ("valgfag", "valgfag"),
    ("krø", "kro"),
    ("kroppsøving", "kro"),
    ("musikk", "musikk"),
    ("udv", "udv"),
]

SKIP_WORDS = [
    "ingen lekser", "utgår", "utgar", "se onenote", "se it's", "se its",
    "avtale med lærer", "avtale med larer",
]

SUBJECT_NAMES = {
    "norsk": "Norsk", "matematikk": "Matematikk", "engelsk": "Engelsk",
    "samfunn": "Samfunnsfag", "naturfag": "Naturfag", "krle": "KRLE",
    "kh": "Kunst og håndverk", "fremmed": "Fremmedspråk",
    "kro": "Kroppsøving", "musikk": "Musikk", "valgfag": "Valgfag",
    "udv": "UDV", "annet": "Annet",
}


# ---------- hjelpere ----------

def qn(tag):
    return "{%s}%s" % (NS, tag)


def squeeze(text):
    """Fjern alle mellomrom - Word-deling av ord blir da ufarlig."""
    return re.sub(r"\s+", "", text or "")


def clean(text):
    return re.sub(r"[ \t]+", " ", (text or "")).strip()


def read_tables(path):
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml")
    root = ET.fromstring(xml)

    tables = []
    for tbl in root.iter(qn("tbl")):
        rows = []
        for tr in tbl.findall(qn("tr")):
            row = []
            for tc in tr.findall(qn("tc")):
                paras = []
                for p in tc.findall(qn("p")):
                    txt = "".join(t.text or "" for t in p.iter(qn("t")))
                    txt = clean(txt)
                    if txt:
                        paras.append(txt)
                row.append("\n".join(paras))
            rows.append(row)
        tables.append(rows)
    return tables


def doc_text(path):
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml")
    root = ET.fromstring(xml)
    return "".join(t.text or "" for t in root.iter(qn("t")))


def subject_id(name):
    key = squeeze(name).lower()
    for needle, sid in SUBJECT_MAP:
        if key.startswith(needle) or needle in key:
            return sid
    return "annet"


def monday_of_week(year, week):
    return date.fromisocalendar(year, week, 1)


def first_date_in(text, monday):
    """Finner forste dato i en celle. Enten 'dd.mm' eller et ukenavn.

    Godtar bare tall som kan vaere en ekte dato (maaned 1-12, dag 1-31),
    og prøver alle treff i rekkefolge. Tall som ikke passer (for eksempel
    klokkeslettet '08.30' eller oppgavenummeret '3.12' naaar maand > 12)
    blir hoppet over i stedet for aa krasje.
    """
    flat = squeeze(text).lower()

    for m in re.finditer(r"(\d{1,2})\.(\d{1,2})", flat):
        day, month = int(m.group(1)), int(m.group(2))
        if not (1 <= day <= 31 and 1 <= month <= 12):
            continue
        try:
            d = date(monday.year, month, day)
        except ValueError:
            continue
        if (d - monday).days < -180:
            d = date(monday.year + 1, month, day)
        elif (d - monday).days > 180:
            d = date(monday.year - 1, month, day)
        return d

    for name, idx in WEEKDAYS.items():
        if name in flat:
            return monday + timedelta(days=idx)

    return None


def short_title(text, max_words=9):
    t = clean(re.sub(r"\s+", " ", text or ""))
    t = re.sub(r"Gruppe\s*\d.*", " ", t, flags=re.IGNORECASE)
    sentence = re.split(r"(?<=[.!?])\s+", t)[0]
    if len(sentence.split()) <= max_words:
        out = sentence
    else:
        out = " ".join(t.split()[:max_words]) + " …"
    out = out.strip(" .,;:-")
    return (out[0].upper() + out[1:]) if out else ""


def is_skip(text):
    flat = squeeze(text).lower()
    if not flat:
        return True
    for w in SKIP_WORDS:
        if squeeze(w) in flat:
            return True
    return False


# ---------- les ukeplanen ----------

def build(path, year, default_time):
    text = doc_text(path)

    m = re.search(r"[Uu]ke\s*(\d{1,2})", text)
    if not m:
        print("Fant ikke ukenummer i dokumentet. Bruker uke 1.", file=sys.stderr)
        week = 1
    else:
        week = int(m.group(1))

    klass = ""
    mk = re.search(r"[Uu]keplan\s+for\s+([0-9]{1,2}[A-Za-zÆØÅæøå]?)", text)
    if mk:
        klass = mk.group(1)

    monday = monday_of_week(year, week)
    tables = read_tables(path)

    tasks = []
    used_keys = set()

    def add(sub, title, d, first):
        if not title or not d:
            return
        key = (sub, d.isoformat())
        if key in used_keys:
            return
        used_keys.add(key)
        tasks.append({
            "id": "%s-%s" % (sub, d.isoformat()),
            "sub": sub,
            "title": title,
            "due": "%sT%s" % (d.isoformat(), default_time),
            "first": first or "Åpne faget og finn oppgaven.",
        })

    # 1) Innleveringer og vurderingssituasjoner
    for table in tables:
        for row in table[:1]:
            flat = squeeze(" ".join(row)).lower()
            if "dato" in flat and ("innlevering" in flat or "info" in flat or "fag" in flat):
                for r in table[1:]:
                    if len(r) < 3:
                        continue
                    d = first_date_in(r[0], monday)
                    sub = subject_id(r[1])
                    info = r[2]
                    if is_skip(r[1]) or is_skip(info):
                        continue
                    add(sub, short_title(info), d,
                        "Åpne %s og sjekk hva som skal leveres." % r[1].strip())

    # 2) Hjemmearbeid-tabellen
    for table in tables:
        header_idx = None
        cols = {}
        for i, row in enumerate(table):
            flat = squeeze(" ".join(row)).lower()
            if "hjemmearbeid" in flat and "ferdig" in flat:
                header_idx = i
                for j, c in enumerate(row):
                    cflat = squeeze(c).lower()
                    if cflat.startswith("fag"):
                        cols["fag"] = j
                    elif "hjemmearbeid" in cflat:
                        cols["hw"] = j
                    elif cflat.startswith("ferdig"):
                        cols["due"] = j
                    elif "informasjon" in cflat:
                        cols["info"] = j
                break
        if header_idx is None:
            continue

        for r in table[header_idx + 1:]:
            def cell(name):
                j = cols.get(name)
                if j is None or j >= len(r):
                    return ""
                return r[j]

            fag, hw, due_txt = cell("fag"), cell("hw"), cell("due")
            if not squeeze(fag):
                continue
            if is_skip(hw):
                continue

            d = first_date_in(due_txt, monday)
            if d is None:
                d = first_date_in(fag + " " + hw, monday)
            add(subject_id(fag), short_title(hw), d,
                "Åpne %s og finn oppgaven." % fag.strip())

    tasks.sort(key=lambda t: (t["due"], t["sub"]))

    return {
        "week": week,
        "class": klass,
        "year": year,
        "monday": monday.isoformat(),
        "source": path.split("/")[-1],
        "tasks": tasks,
    }


# ---------- kalenderfil ----------

def ics_escape(s):
    return (s or "").replace("\\", "\\\\").replace(";", "\\;") \
                    .replace(",", "\\,").replace("\n", "\\n")


def fold(line):
    """RFC 5545: linjer bor ikke vaere over 75 tegn."""
    out = []
    while len(line.encode("utf-8")) > 74:
        cut = 74
        while len(line[:cut].encode("utf-8")) > 74:
            cut -= 1
        out.append(line[:cut])
        line = " " + line[cut:]
    out.append(line)
    return "\r\n".join(out)


def write_ics(plan, path, alarm_minutes=(1440, 60)):
    stamp = datetime.utcnow().strftime("%Y%m%dT%H%M%SZ")
    lines = [
        "BEGIN:VCALENDAR",
        "VERSION:2.0",
        "PRODID:-//Lekse//Ukeplan//NO",
        "CALSCALE:GREGORIAN",
        "METHOD:PUBLISH",
        "X-WR-CALNAME:Lekse",
    ]

    for t in plan["tasks"]:
        start = t["due"].replace("-", "").replace(":", "").replace("T", "T")
        dt = datetime.strptime(t["due"], "%Y-%m-%dT%H:%M")
        end = (dt + timedelta(minutes=30)).strftime("%Y%m%dT%H%M")
        sub_name = SUBJECT_NAMES.get(t["sub"], t["sub"])
        desc = "Fag: %s\nFørste steg: %s" % (sub_name, t.get("first", ""))

        lines += [
            "BEGIN:VEVENT",
            "UID:%s@lekse" % t["id"],
            "DTSTAMP:%s" % stamp,
            "DTSTART:%s" % start,
            "DTEND:%s" % end,
            "SUMMARY:%s – %s" % (ics_escape(sub_name), ics_escape(t["title"])),
            "DESCRIPTION:%s" % ics_escape(desc),
            "CATEGORIES:LEKSE",
        ]
        for mins in alarm_minutes:
            lines += [
                "BEGIN:VALARM",
                "TRIGGER:-PT%dM" % mins,
                "ACTION:DISPLAY",
                "DESCRIPTION:%s" % ics_escape(t["title"]),
                "END:VALARM",
            ]
        lines.append("END:VEVENT")

    lines.append("END:VCALENDAR")

    with open(path, "w", encoding="utf-8", newline="") as f:
        for line in lines:
            f.write(fold(line) + "\r\n")


# ---------- utskrift ----------

def print_summary(plan, ics_path):
    print()
    print("Uke %s  ·  %s  ·  %s" % (plan["week"], plan["class"] or "?", plan["source"]))
    print("Mandag i uken: %s" % plan["monday"])
    print("-" * 78)
    if not plan["tasks"]:
        print("Ingen oppgaver funnet. Sjekk at dokumentet har tabellen 'Hjemmearbeid'.")
        return
    for t in plan["tasks"]:
        print("%s  %-12s  %s" % (t["due"][:16].replace("T", " "), t["sub"], t["title"]))
    print("-" * 78)
    print("%d oppgaver skrevet." % len(plan["tasks"]))
    print("Kalender: %s  (%d hendelser, paaminnelse 1 dag og 1 time for)" % (ics_path, len(plan["tasks"])))
    print("Les gjennom listen over. Rett gjerne opp titler i tasks.json for hand.")
    print()


def main():
    ap = argparse.ArgumentParser(description="Ukeplan .docx -> tasks.json + homework.ics")
    ap.add_argument("docx", help="stien til ukeplan-Worddokumentet")
    ap.add_argument("--out", default="tasks.json", help="filen som skal skrives")
    ap.add_argument("--ics", default="homework.ics", help="kalenderfilen som skal skrives")
    ap.add_argument("--year", type=int, default=date.today().year,
                    help="året ukeplanen gjelder (standard: i år)")
    ap.add_argument("--time", default="08:30", help="standard klokkeslett for frist")
    args = ap.parse_args()

    try:
        plan = build(args.docx, args.year, args.time)
    except zipfile.BadZipFile:
        print("Filen er ikke et .docx-dokument. Lagre den fra Word som .docx først.")
        sys.exit(1)

    with open(args.out, "w", encoding="utf-8") as f:
        json.dump(plan, f, ensure_ascii=False, indent=2)

    write_ics(plan, args.ics)
    print_summary(plan, args.ics)


if __name__ == "__main__":
    main()
