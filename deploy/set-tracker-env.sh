#!/usr/bin/env bash
# Run on the droplet (DigitalOcean web console is fine), from the parser folder:
#     bash deploy/set-tracker-env.sh
# Adds the shared-order-tracker settings to .env. The service account is the same
# one orderAssistant uses. Input is hidden, nothing is echoed or kept in shell
# history. Press Enter at a prompt to keep the value already in .env.
#
# On your Mac, copy a value without printing it (then paste into the prompt):
#   grep '^GOOGLE_SERVICE_ACCOUNT_EMAIL=' ~/Documents/DEV/orderAssistant/.env.local | cut -d= -f2- | tr -d '"' | pbcopy
#   grep '^GOOGLE_PRIVATE_KEY=' ~/Documents/DEV/orderAssistant/.env.local | cut -d= -f2- | pbcopy
set -euo pipefail
cd "$(dirname "$0")/.."
ENV=.env
touch "$ENV" && chmod 600 "$ENV"

current() { grep -E "^$1=" "$ENV" 2>/dev/null | head -1 | cut -d= -f2- || true; }
setkey() {  # setkey KEY VALUE  — replace the line or append it, without sed escaping issues
  python3 - "$ENV" "$1" "$2" <<'PY'
import sys
path, key, val = sys.argv[1:4]
lines = [l for l in open(path).read().splitlines() if not l.startswith(key + "=")]
lines.append(f"{key}={val}")
open(path, "w").write("\n".join(lines) + "\n")
PY
}

SHEET_ID="1pjTRAuDM7dZmgTPyc6NUuOzkXngM1kDWu3nu5zD52Ws"
setkey TRACKER_SHEET_ID "$SHEET_ID"

read -rsp "GOOGLE_SERVICE_ACCOUNT_EMAIL (hidden, Enter to keep current): " email; echo
read -rsp "GOOGLE_PRIVATE_KEY (hidden, Enter to keep current): " key; echo
[ -n "$email" ] && setkey GOOGLE_SERVICE_ACCOUNT_EMAIL "$email"
[ -n "$key" ] && setkey GOOGLE_PRIVATE_KEY "$key"
chmod 600 "$ENV"

for k in TRACKER_SHEET_ID GOOGLE_SERVICE_ACCOUNT_EMAIL GOOGLE_PRIVATE_KEY; do
  [ -n "$(current $k)" ] && echo "$k: set" || echo "$k: MISSING"
done
echo "Now restart the watcher so it picks up .env."
