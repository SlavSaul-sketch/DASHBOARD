// Slav&So: הוצאות גוגל אדס לדאשבורד
// סקריפט של Google Ads (כלים ← פעולות בכמות גדולה ← סקריפטים). רץ פעם ביום, קורא בלבד מחשבון המודעות,
// וכותב לגיליון בדרייב בשם קבוע שורה לכל יום ולכל קמפיין: תאריך, קמפיין, הוצאה, קליקים, חשיפות, המרות.
// בהרצה הראשונה הגיליון נוצר. אחר כך הוא נכתב מחדש כל יום מ-1.6.2026 ועד היום.

var SHEET_NAME = 'Slav&So - הוצאות גוגל (אוטומטי)';
var FROM = '2026-06-01';

function main() {
  var tz = AdsApp.currentAccount().getTimeZone();
  var today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  var files = DriveApp.getFilesByName(SHEET_NAME);
  var ss = files.hasNext() ? SpreadsheetApp.open(files.next()) : SpreadsheetApp.create(SHEET_NAME);
  var sh = ss.getSheets()[0];
  sh.setName('יומי');

  var rows = [['תאריך', 'קמפיין', 'הוצאה', 'קליקים', 'חשיפות', 'המרות']];
  var q = 'SELECT segments.date, campaign.name, metrics.cost_micros, metrics.clicks, metrics.impressions, metrics.conversions ' +
          'FROM campaign WHERE segments.date BETWEEN "' + FROM + '" AND "' + today + '" AND metrics.cost_micros > 0';
  var it = AdsApp.search(q);
  while (it.hasNext()) {
    var r = it.next();
    rows.push([r.segments.date, r.campaign.name, Number(r.metrics.costMicros) / 1e6,
               Number(r.metrics.clicks), Number(r.metrics.impressions), Number(r.metrics.conversions)]);
  }
  sh.clearContents();
  sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  sh.getRange(1, 8).setValue('עודכן');
  sh.getRange(1, 9).setValue(Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm'));
  sh.getRange(2, 8).setValue('מטבע');
  sh.getRange(2, 9).setValue(AdsApp.currentAccount().getCurrencyCode());
  Logger.log('נכתבו ' + (rows.length - 1) + ' שורות לגיליון: ' + ss.getUrl());
}
