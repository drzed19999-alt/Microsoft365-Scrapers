#!/usr/bin/env bash
#
# M365 Lake (OUTLAWS) - one-command setup for macOS (and Linux).
#
# The Windows box uses setup.ps1 / bootstrap.ps1; this is the same thing for a
# Mac. It creates a local .venv, installs the package and the Chromium that
# Playwright needs, and drops a double-clickable run.command launcher. It does
# NOT sign you in - do that afterwards (the extension's Send, or `m365-lake
# login`). Safe to re-run.
#
#   bash setup.sh            # or:  ./setup.sh   after chmod +x
#   bash setup.sh --dev      # also install the test extras
#
set -uo pipefail

DEV=0
NO_PROXY_PROMPT=0
for arg in "$@"; do
  case "$arg" in
    --dev) DEV=1 ;;
    --no-proxy-prompt) NO_PROXY_PROMPT=1 ;;
    *) echo "unknown option: $arg" >&2; exit 2 ;;
  esac
done

# Run from the project root wherever this script lives.
HERE="$(cd "$(dirname "$0")" && pwd)"
cd "$HERE"

step() { printf '\n==> %s\n' "$1"; }
die()  { printf '\n[x] %s\n' "$1" >&2; exit 1; }

# --- 1. find Python 3.11+ --------------------------------------------------
step "Looking for Python 3.11+"
PY=""
for cand in python3 python; do
  if command -v "$cand" >/dev/null 2>&1; then
    if "$cand" -c 'import sys; raise SystemExit(0 if sys.version_info[:2] >= (3, 11) else 1)' 2>/dev/null; then
      PY="$cand"
      printf '    found %s (%s)\n' "$("$cand" --version 2>&1)" "$cand"
      break
    fi
  fi
done
if [ -z "$PY" ]; then
  cat >&2 <<'MSG'

No Python 3.11+ found. Install it, then run this again:
    - from python.org:  https://www.python.org/downloads/macos/
    - or with Homebrew:  brew install python@3.12
MSG
  exit 1
fi

# --- 2. virtual environment ------------------------------------------------
step "Creating .venv"
VPY="$HERE/.venv/bin/python"
# A .venv copied from another path keeps that path baked in; recreate if so.
if [ -f "$HERE/.venv/bin/activate" ] && ! grep -q "$HERE/.venv" "$HERE/.venv/bin/activate" 2>/dev/null; then
  echo "    .venv was moved from another path - recreating in place"
  rm -rf "$HERE/.venv"
fi
if [ ! -x "$VPY" ]; then
  "$PY" -m venv "$HERE/.venv" || die "could not create the virtual environment"
else
  echo "    .venv already exists - reusing"
fi

# --- 3. install the package + browser --------------------------------------
# pip normally honours a proxy in the environment; if that proxy refuses, try
# once more with it bypassed, the same idea as the Windows installer.
pip_install() {
  "$VPY" -m pip "$@" --retries 1 && return 0
  echo "    PyPI refused through the proxy - trying a direct connection"
  NO_PROXY='*' no_proxy='*' "$VPY" -m pip "$@"
}

step "Upgrading pip"
pip_install install --upgrade pip --quiet || true   # an old pip still works

step "Installing m365-lake (editable)"
TARGET="."
[ "$DEV" -eq 1 ] && TARGET=".[dev]"
if ! pip_install install -e "$TARGET"; then
  cat >&2 <<'MSG'

Setup stopped: the packages could not be installed (see the pip errors above).
PyPI was not reachable, through the proxy or directly. Fix the connection,
then run this again - it is safe to re-run.
MSG
  exit 1
fi

step "Downloading the Chromium that Playwright drives"
if ! "$VPY" -m playwright install chromium; then
  echo "    Chromium download didn't finish - re-run setup, or try: .venv/bin/python -m playwright install chromium"
fi

# --- 4. optional M365 browser proxy ----------------------------------------
if [ "$NO_PROXY_PROMPT" -eq 0 ] && [ -t 0 ]; then
  step "Optional M365 browser proxy (only browser login/scrape uses it)"
  "$VPY" -m m365_lake proxy || true
  printf "Proxy for M365 browser (user:pass:host:port, host:port:user:pass, or http://user:pass@host:port; 'clear' to remove; Enter to skip/keep): "
  read -r entered || entered=""
  entered="$(printf '%s' "$entered" | tr -d '[:space:]')"
  if [ -n "$entered" ]; then
    if [ "$(printf '%s' "$entered" | tr '[:upper:]' '[:lower:]')" = "clear" ]; then
      "$VPY" -m m365_lake proxy --clear || true
    else
      "$VPY" -m m365_lake proxy "$entered" --check \
        || echo "    Proxy save/check had an issue - set it later with: m365-lake proxy <proxy> --check"
    fi
  fi
fi

# --- 5. double-clickable launcher ------------------------------------------
# run.command lives in the project; the Desktop copy points back to it.
cat > "$HERE/run.command" <<'LAUNCH'
#!/usr/bin/env bash
cd "$(cd "$(dirname "$0")" && pwd)"
if [ ! -x ".venv/bin/python" ]; then
  echo "Virtual environment not found - running setup.sh first..."
  bash ./setup.sh || { echo; echo "Setup failed."; read -r -p "Press Enter to close. "; exit 1; }
fi
export PYTHONPATH="$(pwd)/src"
exec ".venv/bin/python" -m m365_lake menu
LAUNCH
chmod +x "$HERE/run.command" "$HERE/setup.sh" 2>/dev/null || true

DESKTOP="$HOME/Desktop"
if [ -d "$DESKTOP" ]; then
  LAUNCHER="$DESKTOP/M365-Scraper.command"
  {
    printf '#!/usr/bin/env bash\n'
    printf 'cd %q\n' "$HERE"
    printf 'exec ./run.command\n'
  } > "$LAUNCHER"
  chmod +x "$LAUNCHER" 2>/dev/null || true
  echo ""
  echo "    Desktop launcher created: $LAUNCHER"
fi

# --- 6. done ---------------------------------------------------------------
cat <<MSG

==================================================
 Setup complete.
==================================================

Next steps:

  Easiest - double-click  M365-Scraper.command  on your Desktop.
  (The first time, macOS may ask: right-click it -> Open -> Open.)

  Or from this folder, in Terminal:

  1. Run the menu:
       ./run.command
     (or:  .venv/bin/python -m m365_lake menu )

  2. Sign in: click the browser extension's Send, or run
       .venv/bin/python -m m365_lake login <company> --work

  3. Browse what you scraped:
       .venv/bin/python -m m365_lake viewer

The data lake is stored in:  $HOME/.m365-lake
To put it elsewhere, set M365_LAKE_HOME before running any command.
MSG
