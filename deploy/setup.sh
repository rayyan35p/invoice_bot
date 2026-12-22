#!/bin/bash
# Sets up the invoice bot on an Ubuntu server (like a DigitalOcean droplet), next to any
# other bots already running there. Run it as root from anywhere:
#     bash ~/invoice_bot/deploy/setup.sh
# It's safe to run again: it only adds what's missing, then restarts the bot.
set -euo pipefail
cd "$(dirname "$0")/.."
BOT_DIR="$(pwd)"
echo "== Setting up the bot in $BOT_DIR"

# Your private files aren't on GitHub, so they must be copied up first
missing=""
for f in keys.txt template.xlsx menu/template.png; do
    [ -f "$f" ] || missing="$missing $f"
done
if [ -n "$missing" ]; then
    echo "Missing:$missing. Copy them up from your PC first (see README.md)."
    exit 1
fi
chmod 600 keys.txt

# Swap space, so LibreOffice has room next to your other bots on a small droplet
if [ "$(swapon --show | wc -l)" -eq 0 ] && [ "$(free -m | awk '/^Mem:/ {print $2}')" -lt 2000 ]; then
    echo "== Adding 1 GB of swap"
    fallocate -l 1G /swapfile
    chmod 600 /swapfile
    mkswap /swapfile >/dev/null
    swapon /swapfile
    grep -q '^/swapfile' /etc/fstab || echo '/swapfile none swap sw 0 0' >> /etc/fstab
fi

echo "== Installing Python, LibreOffice and fonts (this takes a few minutes the first time)"
export DEBIAN_FRONTEND=noninteractive
apt-get update -q
apt-get install -y -q --no-install-recommends python3-venv libreoffice-calc-nogui \
    fonts-roboto fonts-open-sans fonts-liberation fontconfig curl git
# Arial, which the invoice template uses. Needs Microsoft's font licence accepted.
echo "ttf-mscorefonts-installer msttcorefonts/accepted-mscorefonts-eula select true" | debconf-set-selections
apt-get install -y -q ttf-mscorefonts-installer || echo "Note: Arial didn't install, so invoices use a look-alike."

# The menu's fonts go in menu/fonts, where generate_menu.py looks for them
mkdir -p menu/fonts
[ -f menu/fonts/opensans-semibold.ttf ] || cp /usr/share/fonts/truetype/open-sans/OpenSans-Semibold.ttf menu/fonts/opensans-semibold.ttf
[ -f menu/fonts/montserratsubrayada-bold.ttf ] || curl -fsSL -o menu/fonts/montserratsubrayada-bold.ttf \
    https://raw.githubusercontent.com/google/fonts/main/ofl/montserratsubrayada/MontserratSubrayada-Bold.ttf
[ -f menu/fonts/leelawad.ttf ] || echo "Note: menu/fonts/leelawad.ttf is missing, so menus won't work until you copy it up."

echo "== Installing the bot's Python libraries"
[ -d .venv ] || python3 -m venv .venv
.venv/bin/pip install -q --upgrade pip
.venv/bin/pip install -q -r requirements.txt
.venv/bin/python -m py_compile invoice_bot.py menu/generate_menu.py

echo "== Starting the bot, and checking GitHub for updates every 2 minutes"
for unit in invoicebot.service invoicebot-update.service invoicebot-update.timer; do
    sed "s#@BOT_DIR@#$BOT_DIR#g" "deploy/$unit" > "/etc/systemd/system/$unit"
done
systemctl daemon-reload
systemctl enable -q invoicebot invoicebot-update.timer
systemctl restart invoicebot
systemctl start invoicebot-update.timer
sleep 5
systemctl --no-pager --lines=8 status invoicebot || true
echo
echo "Done. Watch the bot's log with:  journalctl -u invoicebot -f"
