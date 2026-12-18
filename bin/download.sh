#!/usr/bin/env bash
# Fetches the pinned binaries here, so the image builds without GitHub.
set -euo pipefail

cd "$(dirname "$0")"

OFFICECLI_VERSION=1.0.165
OFFICECLI_SHA256=cd86f8811322388cbc3790f720aa712271182b467b94b21cc4e32b7d124e9396
LANDRUN_VERSION=0.2.0
LANDRUN_SHA256=2738aa171a83246d98a24ef8afa756512b1f013b6ca7dcc95313276f8d41a8d6

download() {  # name url sha256

    if [ -f "$1" ] && sha256sum --check --status <<< "$3  $1"; then
        echo "$1 is up to date"
        return
    fi

    curl --fail --location --progress-bar --output "$1" "$2"
    sha256sum --check <<< "$3  $1"
    chmod 755 "$1"
}

download officecli \
    "https://github.com/iOfficeAI/OfficeCLI/releases/download/v${OFFICECLI_VERSION}/officecli-linux-x64" \
    "$OFFICECLI_SHA256"
download landrun \
    "https://github.com/Zouuup/landrun/releases/download/v${LANDRUN_VERSION}/landrun-linux-amd64" \
    "$LANDRUN_SHA256"
