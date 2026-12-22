# Invoice and menu bot

A Discord bot for a catering business, using Claude to read orders and menus.

- **#invoices**: post a photo or PDF of an order (handwritten is fine), or type the order
  as a message. The bot replies with the invoice as a PDF and an Excel file, filled in
  from `template.xlsx`.
- **#menu**: post a photo of the handwritten monthly menu. The bot replies with the menu
  picture, drawn on `menu/template.png` by `menu/generate_menu.py`.

To fix either, reply to the bot's message with what to change.

## What it makes

A typed order like [samples/sample_order.txt](samples/sample_order.txt) becomes this
invoice ([PDF](samples/sample_invoice.pdf)). The customer's address came from one saved
with `!address`:

![Sample invoice](samples/sample_invoice.png)

A handwritten monthly menu becomes a menu picture. This one was drawn from
[samples/sample_menu.csv](samples/sample_menu.csv):

![Sample menu](samples/sample_menu.png)

The samples use made-up customers and the placeholder templates.

## Setup (Windows)

1. Install Python 3.10 or newer, [LibreOffice](https://www.libreoffice.org) (it makes
   the PDFs) and the fonts the templates use: Roboto, Open Sans SemiBold and
   Montserrat Subrayada.
2. In this folder, make a virtual environment and install the libraries:
   ```
   python -m venv .venv
   .\.venv\Scripts\activate
   pip install -r requirements.txt
   ```
3. Copy `keys.example.txt` to `keys.txt` and fill in:
   - a Discord bot token, from the [Discord Developer Portal](https://discord.com/developers/applications).
     Turn on Message Content Intent, and invite the bot with the View Channels, Send
     Messages, Attach Files and Read Message History permissions.
   - a Claude API key, from the [Claude Console](https://platform.claude.com).
4. Copy `template.example.xlsx` to `template.xlsx` and `menu/template.example.png` to
   `menu/template.png`, then put in your own payment details and phone numbers.
   These two copies stay on your computer and out of the repo.
5. Make text channels called `#invoices` and `#menu` in your Discord server.
6. Start it with `python invoice_bot.py`. It works while that window stays open.

## Using it

- Typed orders need two lines or more, or the word "invoice".
- `!address <keyword>` followed by a name and two address lines, each on its own line,
  saves a client's address. `!addresses` lists them, and `!forget <keyword>` removes one.
- `!shortforms` in #menu lists the short forms the bot has learned, like MSK for Masak.
- Prices for the menu are in `menu/prices.csv`. The monthly price is the daily price
  times the days with food.
- Settings, like the Claude model and channel names, are at the top of `invoice_bot.py`.

## Running it on a server

`deploy/` sets the bot up on an Ubuntu server, like a DigitalOcean droplet, as a
background service that starts by itself and keeps running when your PC is off. It
runs fine next to other bots. Every 2 minutes it checks GitHub, and when you push a
new version it installs it and restarts. A version with an error is skipped, and the
last good one keeps running.

Only run the bot in one place at a time. Two copies with the same Discord token would
both answer every message.

1. **On your PC**, in this folder (Command Prompt), pack the files that aren't on GitHub:
   ```
   tar -czf private.tgz keys.txt addresses.json template.xlsx menu/template.png menu/short_forms.txt menu/menus examples output
   scp -i %USERPROFILE%\.ssh\rayai private.tgz C:\Windows\Fonts\leelawad.ttf root@YOUR-DROPLET-IP:~/
   ```
2. **Close the bot on your PC.**
3. **On the server** (`ssh -i %USERPROFILE%\.ssh\rayai root@YOUR-DROPLET-IP`):
   ```
   git clone https://github.com/rayyan35p/invoice_bot.git
   cd invoice_bot
   tar -xzf ~/private.tgz
   mkdir -p menu/fonts && mv ~/leelawad.ttf menu/fonts/
   bash deploy/setup.sh
   ```
   The first run takes a few minutes, since it installs LibreOffice and fonts. When
   `journalctl -u invoicebot -f` shows "Logged in as", the bot is running.

After that:
- **Updating the bot:** commit and push from your PC. The server picks it up within 2 minutes.
  `journalctl -u invoicebot-update -n 20` shows what it did.
- **Invoices and menus** are saved on the server. To copy them to your PC:
  `scp -i %USERPROFILE%\.ssh\rayai -r root@YOUR-DROPLET-IP:~/invoice_bot/output .`
- **Changing a template, prices or keys:** copy the file up with `scp`, then run
  `systemctl restart invoicebot` on the server.

## What isn't in this repo

`.gitignore` keeps out `keys.txt`, your real templates, past menus (`menu/menus/`), saved addresses, past invoices (`examples/`) and
everything the bot makes (`output/`), what it has learned (`menu/short_forms.txt`) and the menu fonts (`menu/fonts/`). Back those up separately.
