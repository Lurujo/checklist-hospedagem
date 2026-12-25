/** @OnlyCurrentDoc */
// Cole em: planilha do checklist > Extensões > Apps Script.
// Implantar > Nova implantação > App da Web > Executar como: eu / Acesso: qualquer pessoa.

const FIRST_TASK_ROW = 3;
const FIRST_STAY_COL = 4;

function doGet() {
  return reply(readAll());
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const body = JSON.parse(e.postData.contents);
    const sheet = getSheet();
    if (body.action === 'toggle') {
      const data = readAll();
      const col = data.stays.findIndex(s => s.name === body.stay);
      const row = data.tasks.findIndex(t => t[1] === body.task);
      if (col < 0 || row < 0) return reply({ error: 'não encontrado' });
      sheet.getRange(FIRST_TASK_ROW + row, FIRST_STAY_COL + col).setValue(body.value === true);
      return reply({ ok: true });
    }
    if (body.action === 'add') {
      addStay(sheet, String(body.name).replace(/^[=+\-@\s]+/, '').slice(0, 60));
      SpreadsheetApp.flush();
      return reply(readAll());
    }
    return reply({ error: 'ação desconhecida' });
  } finally {
    lock.releaseLock();
  }
}

function reply(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSheet() {
  return SpreadsheetApp.getActive().getSheetByName('Checklist');
}

// Colunas "Hospedagem N" são espaços vazios: o site só mostra as que já têm nome.
function readAll() {
  const values = getSheet().getDataRange().getValues();
  const rows = values.slice(FIRST_TASK_ROW - 1).filter(r => r[1] !== '');
  const stays = [];
  for (let c = FIRST_STAY_COL - 1; c < values[0].length; c++) {
    const name = String(values[0][c]);
    if (name === '' || /^Hospedagem \d+$/.test(name)) break;
    stays.push({ name: name, done: rows.map(r => r[c] === true) });
  }
  return { tasks: rows.map(r => [r[0], r[1], r[2]]), stays: stays };
}

function addStay(sheet, name) {
  const data = readAll();
  if (!name || data.stays.some(s => s.name === name)) return;
  const col = FIRST_STAY_COL + data.stays.length;
  const count = data.tasks.length;
  if (col > sheet.getMaxColumns()) sheet.insertColumnAfter(sheet.getMaxColumns());
  const boxes = sheet.getRange(FIRST_TASK_ROW, col, count, 1);
  boxes.insertCheckboxes();
  boxes.uncheck();
  sheet.getRange(1, col).setValue(name).setFontWeight('bold').setWrap(true);
  const range = boxes.getA1Notation();
  sheet.getRange(2, col).setFormula('=COUNTIF(' + range + ',TRUE)&" de '+ count + '"');
}
