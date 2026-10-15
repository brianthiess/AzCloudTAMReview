#!/bin/bash
# Double-click on a Mac to open the Cloud TAM Cadence Report wizard.
# The first run sets up the report's packages; that takes about a minute.
APP_DIR="$(cd "$(dirname "$0")" && pwd)/report-app"
if [ ! -f "$APP_DIR/launch.py" ]; then
    echo "launch.py wasn't found in the report-app folder next to this file."
    read -r -p "Press Return to close."
    exit 1
fi

# Homebrew's python3 often lacks Tk, and Apple's built-in Python has a Tk too
# old for the wizard, so use the first Python with Tk 8.6 or newer.
TK_CHECK='import sys, tkinter; sys.exit(0 if sys.version_info >= (3, 9) and tkinter.TkVersion >= 8.6 else 1)'
for py in /Library/Frameworks/Python.framework/Versions/Current/bin/python3 \
          /opt/homebrew/bin/python3 /opt/homebrew/bin/python3.1[0-9] \
          /usr/local/bin/python3 /usr/local/bin/python3.1[0-9] python3; do
    if command -v "$py" >/dev/null 2>&1 && "$py" -c "$TK_CHECK" >/dev/null 2>&1; then
        "$py" "$APP_DIR/launch.py" "$@"
        status=$?
        [ $status -ne 0 ] && read -r -p "Press Return to close."
        exit $status
    fi
done

echo "No Python that can open the wizard window was found."
echo "Install Python from https://www.python.org/downloads/macos/"
echo "or, with Homebrew:  brew install python-tk"
echo "then double-click this file again."
read -r -p "Press Return to close."
exit 1
