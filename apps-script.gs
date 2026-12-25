// Paste below your existing order code in Apps Script, then
// Deploy > Manage deployments > Edit > Version: New version (keeps the same URL).
// If your script already has a doGet, merge the two.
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

// ---- Order alerts: email + WhatsApp ----
const MY_EMAIL = 'kirito.222233334444@gmail.com';
const MY_WHATSAPP = '+201009815400';
const CALLMEBOT_KEY = ''; // paste the key the CallMeBot bot sends you

function notify(o) {
  const text = 'طلب جديد من رومانتيكا\n' +
    'الاسم: ' + o.name + '\nالموبايل: ' + o.phone + '\nالعنوان: ' + o.address +
    '\n' + o.items + '\nالإجمالي: ' + o.total + '\nهدية: ' + o.gift;

  // Separate try blocks: a failed alert never blocks the order or the other alert
  try {
    MailApp.sendEmail(MY_EMAIL, 'طلب جديد - ' + o.total, text);
  } catch (err) { console.error(err); }

  if (!CALLMEBOT_KEY) return;
  try {
    UrlFetchApp.fetch('https://api.callmebot.com/whatsapp.php?phone=' + encodeURIComponent(MY_WHATSAPP) +
      '&text=' + encodeURIComponent(text) + '&apikey=' + CALLMEBOT_KEY);
  } catch (err) { console.error(err); }
}

function testNotify() {
  notify({name: 'تجربة', phone: '-', address: '-', items: '1 × تجربة', total: '$0', gift: 'لا'});
}
