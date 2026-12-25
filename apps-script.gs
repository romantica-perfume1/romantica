// Deploy this project as a Google Apps Script web app. If you already have a
// doPost order handler, merge the appendRow + notify lines into that handler.
// After edits: Deploy > Manage deployments > Edit > Version: New version.
// Add a tab named "Ratings" with a header row: product id | stars
// product ids: noir, rose, desire, velvet. Enter only ratings real buyers gave you.
const NAMES = {'رومانتيكا نوار':'noir','روز إيتيرنيل':'rose','رغبة منتصف الليل':'desire','زهرة المخمل':'velvet'};

function doGet() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  const sales = [], sum = {}, ratings = {};
  const weekAgo = Date.now() - 7 * 864e5;

  // Orders are read from the first tab. Only product and time leave the sheet.
  book.getSheets()[0].getDataRange().getValues().forEach(row => {
    const date = row.find(c => c instanceof Date);
    const items = row.find(c => String(c).includes(' × '));
    if (!date || !items || date.getTime() < weekAgo) return;
    Object.keys(NAMES).forEach(n => {
      if (String(items).includes(n)) sales.push({id: NAMES[n], t: date.getTime()});
    });
  });

  const tab = book.getSheetByName('Ratings');
  if (tab) tab.getDataRange().getValues().slice(1).forEach(([id, stars]) => {
    const v = Number(stars);
    if (!(v >= 1 && v <= 5)) return;
    sum[id] = sum[id] || {total: 0, count: 0};
    sum[id].total += v;
    sum[id].count++;
  });
  Object.keys(sum).forEach(id => ratings[id] = {avg: sum[id].total / sum[id].count, count: sum[id].count});

  sales.sort((a, b) => b.t - a.t);
  return ContentService.createTextOutput(JSON.stringify({sales: sales.slice(0, 5), ratings: ratings}))
    .setMimeType(ContentService.MimeType.JSON);
}

// Accept the JSON sent by the website, save it, then alert the shop owner.
function doPost(e) {
  try {
    const o = JSON.parse(e.postData.contents);
    if (!o.name || !o.phone || !o.address || !o.items || !o.total) {
      throw new Error('Missing required order fields');
    }

    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    sheet.appendRow([new Date(), o.name, o.phone, o.address, o.items, o.total, o.gift || 'لا']);
    const orderId = sheet.getLastRow();

    // Alert failures must not undo a successfully saved order.
    notify(o);
    return ContentService.createTextOutput('ok:' + orderId)
      .setMimeType(ContentService.MimeType.TEXT);
  } catch (err) {
    console.error(err);
    return ContentService.createTextOutput('error')
      .setMimeType(ContentService.MimeType.TEXT);
  }
}

// ---- Order alerts: email + Telegram ----
const MY_EMAIL = 'kirito.222233334444@gmail.com';
const TELEGRAM_BOT_TOKEN = ''; // token from BotFather; keep private in Apps Script
const TELEGRAM_CHAT_ID = ''; // your Telegram chat ID

function notify(o) {
  const text = 'طلب جديد من رومانتيكا\n' +
    'الاسم: ' + o.name + '\nالموبايل: ' + o.phone + '\nالعنوان: ' + o.address +
    '\n' + o.items + '\nالإجمالي: ' + o.total + '\nهدية: ' + o.gift;

  // Separate try blocks: a failed alert never blocks the order or the other alert
  try {
    MailApp.sendEmail(MY_EMAIL, 'طلب جديد - ' + o.total, text);
  } catch (err) { console.error(err); }

  if (!TELEGRAM_BOT_TOKEN || !TELEGRAM_CHAT_ID) {
    console.warn('Telegram alert skipped: set TELEGRAM_BOT_TOKEN and TELEGRAM_CHAT_ID first.');
    return;
  }
  try {
    const response = UrlFetchApp.fetch('https://api.telegram.org/bot' + TELEGRAM_BOT_TOKEN + '/sendMessage', {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify({chat_id: TELEGRAM_CHAT_ID, text: text}),
      muteHttpExceptions: true
    });
    if (response.getResponseCode() < 200 || response.getResponseCode() >= 300) {
      throw new Error('Telegram returned HTTP ' + response.getResponseCode() + ': ' + response.getContentText());
    }
  } catch (err) { console.error(err); }
}

function testNotify() {
  notify({name: 'تجربة', phone: '-', address: '-', items: '1 × تجربة', total: '$0', gift: 'لا'});
}
