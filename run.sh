#!/bin/bash
# Launches the iCloud Mail MCP server with credentials pulled from macOS
# Keychain at start time, so no secret is ever stored in an MCP client's
# config file (e.g. ~/.claude.json).
set -euo pipefail

ICLOUD_EMAIL_ACCOUNT="mikinitaylor@me.com"
KEYCHAIN_SERVICE="icloud-mail-mcp"

export ICLOUD_EMAIL="$ICLOUD_EMAIL_ACCOUNT"
export ICLOUD_APP_PASSWORD="$(security find-generic-password -a "$ICLOUD_EMAIL_ACCOUNT" -s "$KEYCHAIN_SERVICE" -w)"

exec python3 "$(dirname "$0")/server.py"
