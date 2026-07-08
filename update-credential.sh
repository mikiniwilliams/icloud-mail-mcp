#!/bin/bash
# Stores or rotates the iCloud app-specific password in macOS Keychain.
# Run this directly in your own terminal -- the password is read with
# echo disabled and never printed, logged, or sent anywhere else.
set -euo pipefail

ICLOUD_EMAIL_ACCOUNT="mikinitaylor@me.com"
KEYCHAIN_SERVICE="icloud-mail-mcp"

read -r -s -p "iCloud app-specific password for $ICLOUD_EMAIL_ACCOUNT: " ICLOUD_APP_PASSWORD
echo

security add-generic-password -a "$ICLOUD_EMAIL_ACCOUNT" -s "$KEYCHAIN_SERVICE" -w "$ICLOUD_APP_PASSWORD" -U

echo "Stored in Keychain under service '$KEYCHAIN_SERVICE'."
