function setup() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('sheet')) return;
  const book = SpreadsheetApp.create('ぬい撮りガチャ｜みんなの感想');
  book.setSpreadsheetTimeZone('Asia/Tokyo');
  const sheet = book.getSheets()[0];
  sheet.setName('感想').appendRow(['日時','気持ち','ひとこと','受付番号']);
  sheet.setFrozenRows(1);
  sheet.setColumnWidth(1,165);
  sheet.setColumnWidth(3,360);
  sheet.hideColumns(4);
  props.setProperty('sheet',book.getId());
}

function doPost(e) {
  const reply = ok => ContentService.createTextOutput(JSON.stringify({ok}))
    .setMimeType(ContentService.MimeType.JSON);
  const lock = LockService.getScriptLock();
  try {
    if (e.postData.contents.length > 4096) return reply(false);
    const {id,mood,message} = JSON.parse(e.postData.contents);
    if (typeof id !== 'string' || !/^[a-f0-9-]{36}$/.test(id) ||
        !['','最高！','楽しい','ふつう','いまいち'].includes(mood) ||
        typeof message !== 'string' || message.length > 300 ||
        !(mood || message.trim())) return reply(false);
    lock.waitLock(5000);
    const sheet = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('sheet')).getSheetByName('感想');
    if (!sheet.getRange('D:D').createTextFinder(id).matchEntireCell(true).findNext()) {
      sheet.appendRow([new Date(),mood,message ? "'" + message : '',id]);
      SpreadsheetApp.flush();
    }
    return reply(true);
  } catch (_) { return reply(false); }
  finally { if (lock.hasLock()) lock.releaseLock(); }
}
