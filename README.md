# ROMANTICA
Luxury perfume house website (static). Host via GitHub Pages: Settings > Pages > Deploy from branch > main / root.

## Telegram alerts for new orders

Orders are sent to the Google Apps Script web app configured as `ORDER_URL` in `index.html`. The script in `apps-script.gs` saves each order to the spreadsheet, then sends an email and Telegram alert with the customer's name, phone, address, items, total, and gift details.

To turn on Telegram delivery:

1. In Telegram, create a bot with `@BotFather` and copy its bot token.
2. Open the bot and send it `/start`. Find your numeric chat ID using a Telegram bot/API method you trust.
3. Open the Google Apps Script project behind `ORDER_URL` and add/update the code from `apps-script.gs`. If that project already has a `doPost`, merge in the save-and-notify logic rather than keeping two `doPost` functions.
4. Set `TELEGRAM_BOT_TOKEN` and `TELEGRAM_CHAT_ID` in the Apps Script code.
5. Save, then choose **Deploy > Manage deployments > Edit > New version > Deploy**. Keep the existing web app URL so `ORDER_URL` remains valid.
6. Place a test order on the site and check the Telegram and email alerts.

The bot token belongs in the private Apps Script project, not in this public website code. The current live deployment will not change until the Apps Script is updated and redeployed.
