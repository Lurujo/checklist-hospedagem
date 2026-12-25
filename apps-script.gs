/** @OnlyCurrentDoc */
// Cole em: planilha de custos > Extensões > Apps Script.
// Implantar > Nova implantação > App da Web > Executar como: eu / Acesso: qualquer pessoa.
// O app só entrega a aba Checklist e o nome e check-out de cada hospedagem.

const FIRST_TASK_ROW = 3;
const FIRST_STAY_COL = 4;

function doGet() {
  return reply(publicData(readAll()));
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const body = JSON.parse(e.postData.contents);
    if (body.action !== 'toggle') return reply({ error: 'ação desconhecida' });
    const data = readAll();
    const stay = data.stays.find(s => s.name === body.stay);
    const row = data.tasks.findIndex(t => t[1] === body.task);
    if (!stay || row < 0) return reply({ error: 'não encontrado' });
    getSheet('Checklist').getRange(FIRST_TASK_ROW + row, stay.col).setValue(body.value === true);
    return reply({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

function reply(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSheet(name) {
  return SpreadsheetApp.getActive().getSheetByName(name);
}

// A coluna D do Checklist é a linha 2 de Reservas, a E é a linha 3, e assim por diante.
function readAll() {
  const values = getSheet('Checklist').getDataRange().getValues();
  const reservas = getSheet('Reservas').getDataRange().getValues();
  const zone = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const rows = values.slice(FIRST_TASK_ROW - 1).filter(r => r[1] !== '');
  const stays = [];
  for (let c = FIRST_STAY_COL - 1; c < values[0].length; c++) {
    const name = String(values[0][c]);
    if (name === '') continue;
    const out = (reservas[c - FIRST_STAY_COL + 2] || [])[2];
    stays.push({
      name: name,
      col: c + 1,
      end: out instanceof Date ? Utilities.formatDate(out, zone, 'yyyy-MM-dd') : '',
      done: rows.map(r => r[c] === true)
    });
  }
  return { tasks: rows.map(r => [r[0], r[1], r[2]]), stays: stays };
}

function publicData(data) {
  return {
    tasks: data.tasks,
    stays: data.stays.map(s => ({ name: s.name, end: s.end, done: s.done }))
  };
}
