# Invoice and menu bot

A Discord bot for a catering business, using Claude to read orders and menus.

- **#invoices**: post a photo or PDF of an order (handwritten is fine), or type the order
  as a message. The bot replies with the invoice as a PDF and an Excel file, filled in
  from `template.xlsx`.
- **#menu**: post a photo of the handwritten monthly menu. The bot replies with the menu
  picture, drawn on `menu/template.png` by `menu/generate_menu.py`.

To fix either, reply to the bot's message with what to change.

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

## What isn't in this repo

`.gitignore` keeps out `keys.txt`, your real templates, past menus (`menu/menus/`), saved addresses, past invoices (`examples/`) and
everything the bot makes (`output/`). Back those up separately.
