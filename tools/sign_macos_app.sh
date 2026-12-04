#!/bin/bash
# Sign the macOS .app with the project's own (self-signed) certificate.
#
# Why: an ad-hoc signature is identified by its hash, which changes with every
# build, so macOS forgets privacy permissions (Full Disk Access, needed to read
# Chrome's cookies) after each update. Signing every release with the same
# certificate gives the app a stable identity, so the permission survives updates.
#
# Usage: MACOS_CERT_P12_BASE64=... MACOS_CERT_PASSWORD=... tools/sign_macos_app.sh dist/GandalfOSINT.app
# The certificate (.p12) and its password are kept in the GitHub secrets of the
# same names; a private backup lives outside the repo in ~/.gandalf-osint-signing.
set -euo pipefail

APP="$1"
CERT_NAME="Gandalf OSINT Code Signing"
: "${MACOS_CERT_P12_BASE64:?MACOS_CERT_P12_BASE64 is not set}"
: "${MACOS_CERT_PASSWORD:?MACOS_CERT_PASSWORD is not set}"

WORK=$(mktemp -d)
KEYCHAIN="$WORK/signing.keychain-db"
KEYCHAIN_PASS=$(openssl rand -hex 16)
cleanup() {
  security delete-keychain "$KEYCHAIN" 2>/dev/null || true
  rm -rf "$WORK"
}
trap cleanup EXIT

printf '%s' "$MACOS_CERT_P12_BASE64" | base64 --decode > "$WORK/cert.p12"
security create-keychain -p "$KEYCHAIN_PASS" "$KEYCHAIN"
security set-keychain-settings -lut 3600 "$KEYCHAIN"
security unlock-keychain -p "$KEYCHAIN_PASS" "$KEYCHAIN"
security import "$WORK/cert.p12" -k "$KEYCHAIN" -P "$MACOS_CERT_PASSWORD" -T /usr/bin/codesign >/dev/null
security set-key-partition-list -S apple-tool:,apple:,codesign: -s -k "$KEYCHAIN_PASS" "$KEYCHAIN" >/dev/null

IDENTITY=$(security find-certificate -c "$CERT_NAME" -Z "$KEYCHAIN" | awk '/SHA-1/{print $3}')
[ -n "$IDENTITY" ] || { echo "certificate '$CERT_NAME' not found in the .p12" >&2; exit 1; }

codesign --force --deep --sign "$IDENTITY" --keychain "$KEYCHAIN" "$APP"
codesign --verify --deep --strict "$APP"
echo "Signed $APP with '$CERT_NAME':"
codesign -dr - "$APP" 2>&1 | grep designated
