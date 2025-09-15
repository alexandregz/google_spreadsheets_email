function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('✉️ Borradores')
    .addItem('Copiar emails para CCO', 'crearBorradorUnico')
    .addToUi();
}

function getLastDataRow(sheet, col) {
  // col = número de columna (A=1, B=2, etc.)
  const values = sheet.getRange(2, col, sheet.getLastRow()).getValues(); // dende fila 2
  for (let i = values.length - 1; i >= 0; i--) {
    if (values[i][0] && String(values[i][0]).trim() !== '') {
      return i + 2; // +2 porque empezamos na fila 2
    }
  }
  return 1; // só tiña cabeceira
}

function parseEmails_(val) {
  if (!val) return [];
  const raw = String(val).trim();
  if (!raw) return [];
  const parts = raw.split(/[,;\n\r]+/).map(s => s.trim()).filter(Boolean);
  const re = /^[^\s@]+@[^\s@]+\.[^\s@]+$/i;
  return parts.filter(e => re.test(e));
}

function crearBorradorUnico() {
  const sh = SpreadsheetApp.getActiveSheet();
  const lastConTexto = getLastDataRow(sh, 1); // 1 = columna A
  Logger.log("lastConTexto: " + lastConTexto);

  let todos = [];

  for (let r = 2; r <= lastConTexto; r++) {
    const colF = sh.getRange(r, 6).getValue();   // F
    const colJ = sh.getRange(r, 10).getValue();  // J
    if (colF) todos = todos.concat(parseEmails_(colF));
    if (colJ) todos = todos.concat(parseEmails_(colJ));

    // Logger.log("Fila: " + r + " | F: " + colF + " | J: " + colJ);
  }


  const listaFinal = Array.from(new Set(todos)); // quitar duplicados
  SpreadsheetApp.getUi().alert("listaFinal a copiar:\n\n" + listaFinal);
  //Logger.log("Todos acumulados: " + JSON.stringify(todos));
  // Logger.log("Lista final: " + listaFinal.length + " direccións -> " + listaFinal);

  if (listaFinal.length === 0) {
    SpreadsheetApp.getUi().alert('Non se atoparon correos válidos en F nin J.');
    return;
  }

  // aqui creaba unha nova ventana para enviar
/*
  const url =
    'https://mail.google.com/mail/?view=cm&fs=1' +
    '&to=' + encodeURIComponent('Anpa IES Plurilingüe de Ames <anpa.ies.ames@gmail.com>') +
    '&bcc=' + encodeURIComponent(listaFinal.join(',')) +
    '&su=' + encodeURIComponent(' ') +
    '&body=' + encodeURIComponent(' ');

  const html = HtmlService
    .createHtmlOutput('<p>Preme para abrir Gmail coa mensaxe preparada (coa firma):</p>' +
                      '<a target="_top" href="' + url + '">Abrir en Gmail</a>')
    .setWidth(400).setHeight(150);

  SpreadsheetApp.getUi().showModalDialog(html, `Redacción en Gmail con ${listaFinal.length} dirección en CCO.`);
  */

  /*
   noutra versión tamén empregaba:

  GmailApp.createDraft(
    'email_anpa@gmail.com',                   // Para
    ' ',                  // Asunto
    ' ',                  // Corpo
    { bcc: listaFinal.join(',') }
  );

  SpreadsheetApp.getUi().alert(
    `Borrador único creado con ${listaFinal.length} direccións en CCO.`
  );

  pero non creaba ben os emails no CCO
   */
}


