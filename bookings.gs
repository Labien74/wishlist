// Брони виш-листа. Вставить в таблицу «Виш-лист: брони»: Расширения → Apps Script.
// Снять бронь = удалить строку в таблице.
// Список подарков живёт на странице: чтобы добавить новый, скрипт менять не нужно.

const MAX_ROWS = 200; // защита от мусорных броней
const ID = /^[a-z0-9-]{2,40}$/;

function sheet_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
}

// Код подарка на каждую бронь, с повторами
function taken_() {
  return sheet_().getDataRange().getValues().map(r => String(r[0])).filter(id => ID.test(id));
}

function reply_(data) {
  return ContentService.createTextOutput(JSON.stringify({...data, known: '*'})).setMimeType(ContentService.MimeType.JSON);
}

// Убираем символы, с которых начинаются формулы
function clean_(text) {
  return String(text || '').slice(0, 60).replace(/^[\s=+\-@']+/, '');
}

// Наружу отдаём только коды, без имён.
function doGet() {
  return reply_({taken: taken_()});
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const {id, title, limit, who} = JSON.parse(e.postData.contents);
    const taken = taken_();
    const max = Math.min(5, Math.max(1, Math.floor(Number(limit)) || 1));
    if (!ID.test(id) || !clean_(title) || taken.length >= MAX_ROWS || taken.filter(t => t === id).length >= max) {
      return reply_({ok: false, taken});
    }
    sheet_().appendRow([id, clean_(title), clean_(who) || 'без имени', new Date()]);
    SpreadsheetApp.flush();
    return reply_({ok: true, taken: [...taken, id]});
  } finally {
    lock.releaseLock();
  }
}
