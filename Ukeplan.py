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
  4. Leser infoteksten ("Info til eleven og hjemmet") og "Husk"-punktene.
  5. Skriver tasks.json og homework.ics.

Kategorier:
  homework   - fra Hjemmearbeid-tabellen
  deliveries - fra Innleveringer-tabellen
  info       - fra info/Husk-blokkene (ma derfor faar en dato finnes i teksten)

Hvert hovednummer i tittelen boerer vrehe synlig nok for ord som
'oppgave 3.12', 'side 104', 'kapittel 5' osv. for aa beregne antall steg.
Estimatet er en gjetning og boerer justeres av den voksne i tasks.json
eller i appen (felter: steps, minutes, known).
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

# prioritetsliste fra den voksne:
#   1 = norsk, engelsk, matte   2 = naturfag, samfunn, krle
#   3 = kunst og handverk, musikk, kroppsøving, fremmedsprak
#   4 = valgfag, udv
SUBJECT_MAP = [
    ("kunst", "kh"), ("k&h", "kh"),
    ("matematikk", "matematikk"), ("norsk", "norsk"), ("engelsk", "engelsk"),
    ("samfunnsfag", "samfunn"), ("naturfag", "naturfag"),
    ("krle", "krle"), ("kristendom", "krle"),
    ("fremmedspråk", "fremmed"), ("fremmedsprak", "fremmed"),
    ("valgfag", "valgfag"),
    ("krø", "kro"), ("kroppsøving", "kro"),
    ("musikk", "musikk"), ("udv", "udv"),
]

SUBJECT_PRIORITIES = {
    "norsk": 1, "engelsk": 1, "matematikk": 1,
    "naturfag": 2, "samfunn": 2, "krle": 2,
    "kh": 3, "musikk": 3, "kro": 3, "fremmed": 3,
    "valgfag": 4, "udv": 4,
    "annet": 9,
}

SUBJECT_NAMES = {
    "norsk": "Norsk", "matematikk": "Matematikk", "engelsk": "Engelsk",
    "samfunn": "Samfunnsfag", "naturfag": "Naturfag", "krle": "KRLE",
    "kh": "Kunst og håndverk", "fremmed": "Fremmedspråk",
    "kro": "Kroppsøving", "musikk": "Musikk", "valgfag": "Valgfag",
    "udv": "UDV", "annet": "Annet",
}

SKIP_WORDS = [
    "ingen lekser", "utgår", "utgar", "se onenote", "se it's", "se its",
    "avtale med lærer", "avtale med larer",
]


# ---------- hjelpere ----------

def qn(tag):
    return "{%s}%s" % (NS, tag)


def squeeze(text):
    return re.sub(r"\s+", "", text or "")


def clean(text):
    return re.sub(r"[ \t]+", " ", (text or "")).strip()


def read_doc(path):
    """Returnerer (tekst, tabeller, avsnitt) fra et .docx-dokument."""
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

    body_paras = []
    # Gaa gjennom dokumentet i rekkefolge for aa faa avsnitt utenfor tabeller.
    body = root.find(qn("body"))
    for child in body:
        if child.tag == qn("tbl"):
            continue
        for p in child.iter(qn("p")):
            txt = "".join(t.text or "" for t in p.iter(qn("t")))
            txt = clean(txt)
            if txt:
                body_paras.append(txt)

    full_text = "".join(t.text or "" for t in root.iter(qn("t")))
    return full_text, tables, body_paras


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

    Godtar bare dag 1-31 og maaned 1-12, og prover alle treff i rekkefolge.
    Klokkeslett ('08.30'), oppgavenummer ('3.12') og sidetall blir hoppet over.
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


def count_items(text):
    """Tell eksplisitte antall-elementer i teksten."""
    n = 0
    n += len(re.findall(r"oppgave\s*\d+(?:\s*[—–-]\s*\d+)?", text, flags=re.I))
    n += len(re.findall(r"side(?:ne)?\s*\d+\s*[—–-]\s*\d+", text, flags=re.I))
    n += len(re.findall(r"side\s*\d+", text, flags=re.I))
    n += len(re.findall(r"s\.\s*\d+\s*[—–-]\s*\d+", text))
    n += len(re.findall(r"kapittel\s*\d+", text, flags=re.I))
    n += len(re.findall(r"kap\.\s*\d+", text, flags=re.I))
    n += len(re.findall(r"pkt\.?\s*\d+", text, flags=re.I))
    n += len(re.findall(r"\d+\s*(?=\s*spørsmål)", text, flags=re.I))
    if n:
        return n
    return 0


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


def parse_time_time(text):
    """Finner forste klokkeslett 'hh.mm' eller 'hh:mm' i teksten."""
    flat = squeeze(text)
    m = re.search(r"(\d{1,2})[.:](\d{2})", flat)
    if m:
        hh, mm = int(m.group(1)), int(m.group(2))
        if 0 <= hh <= 23 and 0 <= mm <= 59:
            return "%02d:%02d" % (hh, mm)
    return None


def estimate_for(title, text):
    """Gir (steps, minutes, known) basert paa ord i oppgaveteksten.

    Dette er en tommelfingerregel, ikke en vitenskapelig modell.
    Grunnestimater per opgavetype (min):
      lese = 3 min per side      (tempo for en dyslektisk 14-aaring, med oppfolging)
      skriveoppgave/presentasjon = 20 min grunn + litt per ekstra trinn
      repetition/praksis (sprak, tallforstaelse) = 15 min
      ingenting funnet = 20 min standard
    Antall steg = telle-elementer funnet i teksten, minimum 2.
    known: 0 = nytt stoff hvis teksten nevner 'nytt', 'les', 'kapittel',
           'forsta', 'introduksjon' eller lignende, ellers 1.
    """
    flat = (title + " " + text).lower()

    # --- steg ---
    steps = count_items(text)
    if steps <= 0:
        steps = 2 if len(flat) > 120 else 1

    # --- tidsledd ---
    minutes = 20

    sides = re.findall(r"side(?:ne)?\s*(\d+)\s*[—–-]\s*(\d+)", flat)
    if not sides:
        sides = re.findall(r"s\.\s*(\d+)\s*[—–-]\s*(\d+)", flat)
    if sides:
        a, b = int(sides[0][0]), int(sides[0][1])
        lo, hi = min(a, b), max(a, b)
        pages = max(1, hi - lo + 1)
        minutes = max(minutes, pages * 3)
    else:
        singles = re.findall(r"(?:side(?:ne)?|s\.)\s*(\d+)", flat)
        if singles:
            pages = max(1, len(set(singles)))
            minutes = max(minutes, pages * 3)

    if re.search(r"presentasjon|fremføring|fremforing|innspilling|levere|levering|powerpoint", flat):
        minutes += 25
    if re.search(r"skriv|tegn|lage|lag|produser|rapport", flat):
        minutes += 20
    if re.search(r"gjør|gjor|oppgaver|oppgave", flat):
        minutes += 15
    if re.search(r"repeter|hør|hør gjennom|øv|øve|practise|memorer|lær deg", flat):
        minutes = max(minutes, 15)

    # --- nytt eller kjent stoff ---
    known = 1
    if re.search(r"ny(?:tt)?\s+(?:stoff|tema|emne)|kapittel|introduksjon|første gang",
                 flat):
        known = 0
    elif re.search(r"les\b|lese", flat) and not re.search(r"gjennomgå|gjennomgor|gjennom ga", flat):
        known = 0  # fritt lesing av ny tekst telles som nytt stoff

    return steps, round(minutes / 5) * 5, known


def slugify(s):
    t = s.lower()
    for a, b in [("æ", "a"), ("ø", "o"), ("å", "a")]:
        t = t.replace(a, b)
    t = re.sub(r"[^a-z0-9]+", "-", t)
    return t.strip("-")[:40]


# ---------- les ukeplanen ----------

def build(path, year, default_time):
    text, tables, paras = read_doc(path)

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

    tasks = []
    used_keys = set()

    def add(cat, sub, title, d, first, extra=None):
        if not title or not d:
            return
        key = (cat, sub, d.isoformat())
        if key in used_keys:
            return
        used_keys.add(key)
        t = {
            "id": "%s-%s-%s" % (cat, sub, d.isoformat()),
            "cat": cat,
            "sub": sub,
            "title": title,
            "due": "%sT%s" % (d.isoformat(), default_time),
            "first": first or "Åpne faget og finn oppgaven.",
        }
        if extra:
            t.update(extra)
        tasks.append(t)

    # 1) Innleveringer og vurderingssituasjoner  -> cat=deliveries
    for table in tables:
        for row in table[:1]:
            flat = squeeze(" ".join(row)).lower()
            if "dato" in flat and ("innlevering" in flat or "vurdering" in flat):
                for r in table[1:]:
                    if len(r) < 3:
                        continue
                    if is_skip(r[1]) or is_skip(r[2]):
                        continue
                    d = first_date_in(r[0], monday)
                    sub = subject_id(r[1])
                    steps, minutes, known = estimate_for(short_title(r[2]), r[2])
                    extra = {}
                    tt = parse_time_time(r[0])
                    if tt:
                        extra["due"] = "%sT%s" % (d.isoformat(), tt)
                    extra["steps"] = steps
                    extra["minutes"] = minutes
                    extra["known"] = known
                    add("deliveries", sub, short_title(r[2]), d,
                        "Åpne %s og sjekk hva som skal leveres." % r[1].strip(),
                        extra)

    # 2) Hjemmearbeid-tabellen  -> cat=homework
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
            sub = subject_id(fag)
            steps, minutes, known = estimate_for(short_title(hw), hw)
            add("homework", sub, short_title(hw), d,
                "Åpne %s og finn oppgaven." % fag.strip(),
                {"steps": steps, "minutes": minutes, "known": known})

    # 3) Info til eleven og hjemmet + Husk  -> cat=info
    info_lines = []
    collect = False
    for p in paras:
        flat = squeeze(p).lower()
        if "infoeleven" in flat.replace(" ", "") or "infotileleven" in flat.replace(" ", "") \
           or "infoileleven" in flat.replace(" ", "") or "infotilhemmet" in flat.replace(" ", ""):
            collect = True
            continue
        if collect and ("kontaktlærer" in flat or "kontaktlarer" in flat):
            collect = False
            continue
        if collect:
            info_lines.append(p)

    for line in info_lines:
        if is_skip(line):
            continue
        # Tell bare linjer som inneholder en dato/ukedag + et tidspunkt,
        # slik at generelle oppfordringer ("Matpakke og vannflaske") ikke
        # blir til falske kalenderpunkter.
        has_time = bool(re.search(r"\d{1,2}[.:]\d{2}", squeeze(line)))
        d = first_date_in(line, monday)
        if not d or not has_time:
            continue
        tt = parse_time_time(line) or "08:30"
        title = short_title(line, max_words=8)
        add("info", "annet", title, d,
            line,
            {"due": "%sT%s" % (d.isoformat(), tt),
             "info": line, "place": ""})

    tasks.sort(key=lambda t: (t["due"], t["sub"]))
    # Prioritet som nummer paa hvert element.
    for t in tasks:
        t["priority"] = SUBJECT_PRIORITIES.get(t["sub"], 9)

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
        dt = datetime.strptime(t["due"], "%Y-%m-%dT%H:%M")
        start = dt.strftime("%Y%m%dT%H%M")
        end = (dt + timedelta(minutes=30)).strftime("%Y%m%dT%H%M")
        sub_name = SUBJECT_NAMES.get(t["sub"], t["sub"])
        if t.get("cat") == "info":
            summary = "Info – %s" % t["title"]
        else:
            summary = "%s – %s" % (sub_name, t["title"])
        desc_parts = []
        if t.get("info"):
            desc_parts.append(t["info"])
        if t.get("first"):
            desc_parts.append("Første steg: %s" % t["first"])
        desc_parts.append("Anslag: ca %s min" % t.get("minutes", 20))
        desc = "\n".join(desc_parts)

        lines += [
            "BEGIN:VEVENT",
            "UID:%s@lekse" % t["id"],
            "DTSTAMP:%s" % stamp,
            "DTSTART:%s" % start,
            "DTEND:%s" % end,
            "SUMMARY:%s" % ics_escape(summary),
            "DESCRIPTION:%s" % ics_escape(desc),
            "CATEGORIES:%s" % t.get("cat", "homework").upper(),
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
        cat = t.get("cat", "homework")[:4]
        est = t.get("minutes", "")
        st = t.get("steps", "")
        kn = "NY" if t.get("known") == 0 else "  "
        print("%s  %-5s %-12s P%s  %3s min %s steg %s  %s" % (
            t["due"][:16].replace("T", " "), cat, t["sub"],
            t.get("priority", "?"), est, st, kn, t["title"]))
    print("-" * 78)
    print("%d punkter skrevet." % len(plan["tasks"]))
    print("Kalender: %s  (%d hendelser, paaminnelse 1 dag og 1 time for)" % (ics_path, len(plan["tasks"])))
    print("Estimatene er tommelfingerregler - rett 'minutes'/'steps'/'known' i tasks.json")
    print("eller i appen hvis de stemmer dårleg.")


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
