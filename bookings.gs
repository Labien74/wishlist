// Брони виш-листа. Вставить в таблицу «Виш-лист: брони»: Расширения → Apps Script.
// Снять бронь = удалить строку в таблице.

const GIFTS = {
  'pocketbook': 'PocketBook Era',
  'sleeping-bag': 'Спальник',
  'allergy': 'Анализ на аллергены',
  'psm-1': 'Экзамен PSM I',
  'psm-ai': 'Экзамен PSM – AI Essentials',
  'pal-1': 'Экзамен PAL I',
};

function sheet_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
}

function taken_() {
  return sheet_().getDataRange().getValues().map(r => String(r[0])).filter(id => Object.hasOwn(GIFTS, id));
}

function reply_(data) {
  return ContentService.createTextOutput(JSON.stringify({...data, known: Object.keys(GIFTS)})).setMimeType(ContentService.MimeType.JSON);
}

// Наружу отдаём только коды занятых подарков, без имён.
function doGet() {
  return reply_({taken: taken_()});
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const {id, who} = JSON.parse(e.postData.contents);
    const taken = taken_();
    if (!Object.hasOwn(GIFTS, id) || taken.includes(id)) return reply_({ok: false, taken});
    // Убираем символы, с которых начинаются формулы
    const name = String(who || '').slice(0, 60).replace(/^[\s=+\-@']+/, '') || 'без имени';
    sheet_().appendRow([id, GIFTS[id], name, new Date()]);
    SpreadsheetApp.flush();
    return reply_({ok: true, taken: [...taken, id]});
  } finally {
    lock.releaseLock();
  }
}
