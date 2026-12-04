/**
 * Round Diário DGHE – API da planilha (Google Apps Script)
 * Publica as abas da planilha como JSON para o HTML do Google Sites.
 * Os nomes dos responsáveis NÃO são enviados (só "ok" quando preenchido).
 */
const DIAS = 60; // quantos dias (colunas) enviar, contando do último preenchido
const ABAS = ['UPA A PONTE','UPA CAMPO','UPA EM','UPA NH','UPA PUTIM','UPA SFX','HM','HCS','UESM'];

function doGet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const out = { gerado: new Date().toISOString(), abas: {} };
  ABAS.forEach(n => {
    const sh = ss.getSheetByName(n);
    if (sh) out.abas[n] = abaParaCsv_(sh, ss.getSpreadsheetTimeZone());
  });
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

function abaParaCsv_(sh, tz) {
  const ultL = sh.getLastRow(), ultC = sh.getLastColumn();
  if (ultL < 5) return '';
  const vals = sh.getRange(5, 1, ultL - 4, ultC).getValues();       // para ler as datas
  const txt  = sh.getRange(5, 1, ultL - 4, ultC).getDisplayValues(); // valores como aparecem na tela
  const norm = s => String(s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
  const resp = txt.findIndex(r => norm(r[0]).indexOf('responsavel') === 0);

  // último dia com "Responsável" preenchido
  let ult = 2;
  if (resp >= 0) for (let c = 2; c < ultC; c++) if (String(txt[resp][c]).trim() !== '') ult = c;

  // datas do cabeçalho = sequência a partir da 1ª data válida (corrige células quebradas, ex.: ":00")
  let i0 = -1;
  for (let c = 2; c < ultC; c++) if (vals[0][c] instanceof Date) { i0 = c; break; }
  if (i0 < 0) return '';
  const d0 = new Date(vals[0][i0]); d0.setHours(12);
  const cab = c => Utilities.formatDate(new Date(d0.getTime() + (c - i0) * 86400000), tz, 'dd/MM');

  const cols = [];
  for (let c = Math.max(2, ult - DIAS + 1); c <= ult; c++) cols.push(c);
  const q = x => /[",\n\r]/.test(x) ? '"' + String(x).replace(/"/g, '""') + '"' : x;

  return txt.map((r, i) => [q(r[0]), q(r[1])].concat(cols.map(c =>
    i === 0 ? cab(c) : (i === resp ? (String(r[c]).trim() ? 'ok' : '') : q(r[c]))
  )).join(',')).join('\n');
}
