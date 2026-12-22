#!/bin/bash
# Runs every 2 minutes. If there's a newer version of the bot on GitHub, it installs it
# and restarts the bot. If the new version has an error, it keeps the old one running.
set -u
cd "$(dirname "$0")/.."
git fetch -q origin main || exit 0
old=$(git rev-parse HEAD)
new=$(git rev-parse origin/main)
[ "$old" = "$new" ] && exit 0

git reset -q --hard "$new"   # your keys, templates and invoices aren't in git, so they stay
if ! .venv/bin/python -m py_compile invoice_bot.py menu/generate_menu.py; then
    echo "Version ${new:0:7} has an error, so I'm keeping ${old:0:7}"
    git reset -q --hard "$old"
    exit 1
fi
.venv/bin/pip install -q -r requirements.txt
systemctl restart invoicebot
echo "Updated from ${old:0:7} to ${new:0:7}"
