#!/bin/bash
#
# lekse.sh - konverterer en ukeplan til tasks.json + homework.ics
#            og publiserer til GitHub, i ett steg.
#
# Sett opp EN GANG (se steg-for-steg i chatten):
#   1. chmod +x lekse.sh
#   2. Kjoer fra mapperooten til repoet (der index.html og ukeplan.py ligger).
#
# Daglig bruk:
#   ./lekse.sh                          <- sporr etter docx-fil, sporr "ser det riktig ut?"
#   ./lekse.sh "8E uke 52.docx"         <- fast fil
#   ./lekse.sh --auto "8E uke 52.docx"  <- uten spoersmaal (brukes av vakten)
#   ./lekse.sh --watch-install          <- installer mappevakt (kanal 3)
#
# Mappevakten gjor dette: hver gang en .docx legges i mappen Innkommende/,
# konverteres den og pushes automatisk. Loggen havner i auto-publish.log.
#
# Ordbok:
#   tasks.json   - oppgavene til lekse-appen
#   homework.ics - kalenderfilen

# ---------- konfigurasjon ----------
REPO_DIR="$(cd "$(dirname "$0")" && pwd)"
PYTHON="${PYTHON:-/usr/bin/python3}"
CONVERTER="ukeplan.py"
INBOX="$REPO_DIR/Innkommende"
LOG="$REPO_DIR/auto-publish.log"

# ---------- hjelp ----------

die() { echo "FEIL: $*" >&2; exit 1; }

need_convert() {
  [ -f "$CONVERTER" ] || die "Finner ikke $CONVERTER i $REPO_DIR"
  command -v "$PYTHON" >/dev/null || die "Fant ikke python3 ($PYTHON)"
}

need_git() {
  command -v git >/dev/null || die "git er ikke installert (installer Xcode Command Line Tools)"
}

check_remote() {
  git -C "$REPO_DIR" remote get-url origin >/dev/null 2>&1 \
    || die "Mappen er ikke et git-repo med en 'origin'. Klon repoet dit foerst."
}

# Velg nyeste .docx i Innkommende hvis ingen fil er gitt.
pick_docx() {
  if [ -n "$DOCX" ]; then return 0; fi
  [ -d "$INBOX" ] || die "Ingen fil gitt, og mappen $INBOX finnes ikke."
  DOCX=$(ls -t "$INBOX"/*.docx 2>/dev/null | head -1)
  [ -n "$DOCX" ] || die "Ingen .docx-filer i $INBOX."
}

convert() {
  need_convert
  echo "--- Konverterer: $(basename "$DOCX") ---"
  "$PYTHON" "$REPO_DIR/$CONVERTER" "$DOCX" || die "Konvertering feilet."
}

# ---------- publisering ----------

publish() {
  need_git
  check_remote
  cd "$REPO_DIR" || die "Kan ikke ga til $REPO_DIR"
  if git diff --quiet -- tasks.json homework.ics 2>/dev/null \
     && git diff --cached --quiet 2>/dev/null \
     && [ -z "$(git status --porcelain tasks.json homework.ics)" ]; then
    echo "Ingen endringer i tasks.json/homework.ics - ingenting aa pushe."
    return 0
  fi
  git add tasks.json homework.ics || die "git add feilet."
  git commit -m "Ny ukeplan: $(date '+%Y-%m-%d %H:%M')" \
    || die "git commit feilet (har du gjort 'gh auth setup-git'?)."
  git pull --rebase origin main
  git push || die "git push feilet. Proev 'gh auth login' og 'gh auth setup-git'."
  echo "Publisert. GitHub Pages oppdaterer seg i loepet av ca. 1 minutt."
}

# ---------- mappa-vakt (launchd) ----------

install_watch() {
  PLIST_DIR="$HOME/Library/LaunchAgents"
  PLIST="$PLIST_DIR/no.lekse.watch.plist"
  mkdir -p "$INBOX"
  mkdir -p "$PLIST_DIR"

  cat > "$PLIST" <<EOF
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN"
 "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
  <key>Label</key><string>no.lekse.watch</string>
  <key>ProgramArguments</key>
  <array>
    <string>/bin/bash</string>
    <string>$REPO_DIR/lekse.sh</string>
    <string>--watch-fire</string>
  </array>
  <key>WatchPaths</key>
  <array>
    <string>$INBOX</string>
  </array>
</dict>
</plist>
EOF

  launchctl bootout "$PLIST" 2>/dev/null
  launchctl bootstrap gui/$(id -u) "$PLIST" \
    || launchctl load "$PLIST" \
    || die "launchctl feilet - se feilmeldingen over."
  echo "Mappevakt installert."
  echo "Legg ny ukeplan i:  $INBOX"
  echo "Logg fra automatiske kjoringer: $LOG"
}

# Kalles av launchd: finn nyeste docx, konverter og push uten spoersmaal.
watch_fire() {
  {
    echo "===== $(date '+%Y-%m-%d %H:%M:%S') ====="
    DOCX=$(ls -t "$INBOX"/*.docx 2>/dev/null | head -1)
    if [ -z "$DOCX" ]; then
      echo "Ingen .docx i $INBOX - gjor ingenting."
      exit 0
    fi
    convert && publish
    echo "(Kilde: $(basename "$DOCX"))"
  } >> "$LOG" 2>&1
}

# ---------- hoved ----------

DOCX=""
AUTO=0
WATCH_INSTALL=0
WATCH_FIRE=0
PASS_THROUGH=()

for arg in "$@"; do
  case "$arg" in
    --auto)          AUTO=1 ;;
    --watch-install) WATCH_INSTALL=1 ;;
    --watch-fire)    WATCH_FIRE=1 ;;
    *)               PASS_THROUGH+=("$arg") ;;
  esac
done
[ ${#PASS_THROUGH[@]} -gt 0 ] && DOCX="${PASS_THROUGH[0]}"

if [ "$WATCH_INSTALL" -eq 1 ]; then install_watch; exit 0; fi
if [ "$WATCH_FIRE" -eq 1 ];  then watch_fire; exit 0; fi

[ -n "$DOCX" ] || pick_docx
convert

echo
if [ "$AUTO" -eq 1 ]; then
  echo "--auto: pusher uten spoersmaal (sjekk auto-publish.log og GitHub etterpaa)."
  publish
else
  printf "Ser denne listen riktig ut? Da pushes til GitHub. [j/N] "
  read -r ANSWER
  case "$ANSWER" in
    j|J|y|Y|ja) publish ;;
    *) echo "Avbrutt. Rett opp i tasks.json, kjoer sa:'$0 --auto' for aa publisere likevel."; exit 1 ;;
  esac
fi
