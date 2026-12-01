#!/usr/bin/env bash
# Adds the /certify alias to the port-80 vhost, validates the config and reloads Apache.
# Usage: sudo bash /srv/www/certify/deploy/install-apache.sh
set -euo pipefail
CONF=/etc/apache2/sites-enabled/wordpress.conf
SNIPPET="$(dirname "$(readlink -f "$0")")/certify-apache.conf"

[ "$(id -u)" -eq 0 ] || { echo "Run with sudo."; exit 1; }
if grep -q "Alias /certify " "$CONF"; then echo "/certify is already configured in $CONF"; exit 0; fi

BACKUP="$CONF.bak-certify-$(date +%Y%m%d-%H%M%S)"
cp -p "$CONF" "$BACKUP"
echo "Backup: $BACKUP"

# Insert the snippet just before the last </VirtualHost>
python3 - "$CONF" "$SNIPPET" <<'PY'
import sys
conf, snippet = sys.argv[1], open(sys.argv[2]).read()
text = open(conf).read()
i = text.rfind("</VirtualHost>")
if i < 0: sys.exit("No </VirtualHost> found")
open(conf, "w").write(text[:i] + snippet.lstrip("\n") + "\n" + text[i:])
PY

if apache2ctl configtest; then
  systemctl reload apache2
  echo "Done: http://10.127.1.23/certify/"
else
  echo "Config test failed; restoring backup."
  cp -p "$BACKUP" "$CONF"
  exit 1
fi
