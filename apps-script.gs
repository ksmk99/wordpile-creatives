// Word Pile: сбор голосов за креативы в Google Таблицу.
// Вставить в «Расширения → Apps Script» нужной таблицы, сохранить,
// «Начать развёртывание → Новое развёртывание → Веб-приложение»,
// «Запуск от имени: я», «Доступ: все». Ссылку /exec вписать в BACKEND_URL на сайте.

const SHEET = "Votes";
const HEADER = ["time", "voterId", "voter", "creative", "variant", "vote", "comment"];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.appendRow(HEADER);
    sh.setFrozenRows(1);
  }
  return sh;
}

// Один голос на человека и ролик: повторный голос перезаписывает строку.
function doPost(e) {
  const p = e.parameter || {};
  if (!p.voterId || !p.creative) return json_({ ok: false });
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet_();
    const row = [new Date(), p.voterId, String(p.voter || "").slice(0, 60), p.creative,
                 p.variant || "", p.vote || "", String(p.comment || "").slice(0, 1000)];
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][1] === p.voterId && data[i][3] === p.creative) {
        sh.getRange(i + 1, 1, 1, row.length).setValues([row]);
        return json_({ ok: true });
      }
    }
    sh.appendRow(row);
    return json_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

// Все голоса для сводки на сайте.
function doGet() {
  const data = sheet_().getDataRange().getValues().slice(1);
  return json_({
    rows: data.map(r => ({ voterId: r[1], voter: r[2], creative: r[3], vote: r[5], comment: r[6] }))
  });
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
