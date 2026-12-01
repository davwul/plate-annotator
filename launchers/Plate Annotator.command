#!/bin/bash
# Plate Annotator launcher for Mac.
# Double-click to start. Keep the Terminal window open while you use the app; closing it stops the app.
# First time only: right-click this file > Open > Open (macOS asks because it was downloaded).

APP_URL="https://github.com/davwul/plate-annotator/archive/refs/heads/main.zip"
export PATH="$HOME/.local/bin:$PATH"

if ! command -v uv >/dev/null 2>&1; then
    echo "Setting up Plate Annotator (one time only, takes about a minute)..."
    curl -LsSf https://astral.sh/uv/install.sh | sh
    export PATH="$HOME/.local/bin:$PATH"
    if ! command -v uv >/dev/null 2>&1; then
        echo
        echo "Could not install uv. Please check your internet connection."
        read -r -p "Press Enter to close..."
        exit 1
    fi
fi

# Install or update to the latest version on GitHub. If that fails (e.g. offline),
# keep using the version that is already installed.
echo "Checking for updates..."
if ! uv tool install --quiet --reinstall-package plate-annotator --refresh-package plate-annotator \
        "plate-annotator @ $APP_URL" 2>/dev/null; then
    if ! command -v plate-annotator >/dev/null 2>&1; then
        echo
        echo "Could not download Plate Annotator. Please check your internet connection."
        read -r -p "Press Enter to close..."
        exit 1
    fi
    echo "Could not check for updates (offline?). Starting the version you already have."
fi

echo
echo "Starting Plate Annotator... your browser will open in a moment."
echo "Keep this window open while you use the app."
plate-annotator
