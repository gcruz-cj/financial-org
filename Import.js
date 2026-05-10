// ============================================================
// CSV IMPORT — Upload & parse bank statements
// ============================================================

function showImportDialog() {
  const html = HtmlService.createHtmlOutputFromFile('ImportDialog')
    .setWidth(620).setHeight(540);
  SpreadsheetApp.getUi().showModalDialog(html, '📥 Importar Extrato CSV');
}

// Called from ImportDialog.html with parsed CSV and mapping config
function processImportedCSV(csvText, config) {
  try {
    const rows = _parseCSV(csvText);
    if (rows.length < 2) return { success: false, message: 'CSV vazio ou inválido.' };

    const headerRow  = rows[0];
    const dataRows   = rows.slice(1);
    const mapping    = config.mapping;   // { date, description, amount, currency, type }
    const currency   = config.currency;  // forced currency if CSV is single-currency
    const account    = config.account || '';
    const skipRows   = parseInt(config.skipRows) || 0;
    const amountSign = config.invertSign ? -1 : 1;

    const transactions = [];
    let skipped = 0;

    dataRows.slice(skipRows).forEach(row => {
      if (row.every(cell => !cell)) return; // skip empty rows

      const rawDate   = _getCol(row, mapping.date);
      const desc      = _getCol(row, mapping.description);
      const rawAmount = _getCol(row, mapping.amount);

      if (!rawDate || !desc || !rawAmount) { skipped++; return; }

      const parsedDate = _parseDate(rawDate);
      const parsedAmt  = _parseAmount(rawAmount) * amountSign;

      if (!parsedDate || isNaN(parsedAmt)) { skipped++; return; }

      // Determine type from config or amount sign
      let type = '';
      if (mapping.type && _getCol(row, mapping.type)) {
        type = _inferType(_getCol(row, mapping.type));
      } else {
        type = parsedAmt >= 0 ? 'Entrada' : 'Saída';
      }

      const finalAmt  = Math.abs(parsedAmt);
      const finalCurr = (mapping.currency && _getCol(row, mapping.currency)) || currency || 'BRL';

      transactions.push([
        parsedDate, desc, finalAmt, finalCurr, type,
        '', '', // category, subcategory — left blank for manual fill
        convertToBRL(finalAmt, finalCurr),
        convertToEUR(finalAmt, finalCurr),
        '', 'CSV', account
      ]);
    });

    if (transactions.length === 0) {
      return { success: false, message: `Nenhuma transação válida encontrada. ${skipped} linha(s) ignoradas.` };
    }

    // Write to transactions sheet
    const sheet = getSheet(SHEETS.TRANSACTIONS);
    const insertRow = sheet.getLastRow() + 1;
    sheet.getRange(insertRow, 1, transactions.length, 12).setValues(transactions);
    sheet.getRange(insertRow, 1, transactions.length, 1).setNumberFormat('dd/MM/yyyy');
    sheet.getRange(insertRow, 3, transactions.length, 1).setNumberFormat('#,##0.00');
    sheet.getRange(insertRow, 8, transactions.length, 1).setNumberFormat('R$ #,##0.00');
    sheet.getRange(insertRow, 9, transactions.length, 1).setNumberFormat('€ #,##0.00');

    updateDashboard();

    return {
      success: true,
      message: `✅ ${transactions.length} transações importadas! ${skipped > 0 ? skipped + ' linha(s) ignoradas.' : ''}`
    };
  } catch (err) {
    return { success: false, message: 'Erro: ' + err.message };
  }
}

// Process a CSV file from Drive (if user uploads to Drive first)
function processCSVFromDrive(fileId, config) {
  try {
    const file    = DriveApp.getFileById(fileId);
    const content = file.getBlob().getDataAsString('UTF-8');
    return processImportedCSV(content, config);
  } catch (err) {
    return { success: false, message: 'Erro ao ler arquivo: ' + err.message };
  }
}

// ─── CSV PARSER ──────────────────────────────────────────────

function _parseCSV(text) {
  // Detect delimiter
  const firstLine = text.split('\n')[0];
  const delimiter = firstLine.split(';').length > firstLine.split(',').length ? ';' : ',';

  const rows = [];
  let current = '';
  let inQuotes = false;
  let row = [];

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (ch === '"') {
      if (inQuotes && text[i+1] === '"') { current += '"'; i++; }
      else inQuotes = !inQuotes;
    } else if (ch === delimiter && !inQuotes) {
      row.push(current.trim());
      current = '';
    } else if ((ch === '\n' || ch === '\r') && !inQuotes) {
      if (ch === '\r' && text[i+1] === '\n') i++;
      row.push(current.trim());
      if (row.some(c => c)) rows.push(row);
      row = []; current = '';
    } else {
      current += ch;
    }
  }
  if (current || row.length) { row.push(current.trim()); if (row.some(c => c)) rows.push(row); }
  return rows;
}

function _getCol(row, colIndex) {
  if (colIndex === '' || colIndex === null || colIndex === undefined) return '';
  const idx = parseInt(colIndex);
  return (row[idx] || '').toString().trim();
}

function _parseAmount(raw) {
  if (!raw) return NaN;
  // Remove currency symbols and spaces
  let s = raw.replace(/[R$€£\s]/g, '');
  // Handle Brazilian format: 1.234,56 → 1234.56
  if (/^\d{1,3}(\.\d{3})*(,\d+)?$/.test(s)) {
    s = s.replace(/\./g, '').replace(',', '.');
  } else {
    // Remove thousand separators (comma), keep decimal dot
    s = s.replace(/,(?=\d{3})/g, '').replace(',', '.');
  }
  return parseFloat(s);
}

function _parseDate(raw) {
  if (!raw) return null;
  const s = raw.trim();

  // dd/MM/yyyy or dd-MM-yyyy
  let m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})$/);
  if (m) {
    const day = parseInt(m[1]), mon = parseInt(m[2]), year = parseInt(m[3]);
    const y = year < 100 ? 2000 + year : year;
    return new Date(y, mon - 1, day);
  }

  // yyyy-MM-dd (ISO)
  m = s.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
  if (m) return new Date(parseInt(m[1]), parseInt(m[2])-1, parseInt(m[3]));

  // MM/dd/yyyy (US)
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return new Date(parseInt(m[3]), parseInt(m[1])-1, parseInt(m[2]));

  const d = new Date(s);
  return isNaN(d.getTime()) ? null : d;
}

function _inferType(raw) {
  const lower = raw.toLowerCase();
  if (/créd|crédito|entrada|credit|received|income|recebi/.test(lower)) return 'Entrada';
  if (/déb|débito|saída|debit|payment|gasto|pag/.test(lower)) return 'Saída';
  return 'Saída'; // default
}

// ─── PREVIEW CSV HEADERS ─────────────────────────────────────
// Called from dialog to preview CSV structure before importing
function previewCSVHeaders(csvText) {
  try {
    const rows = _parseCSV(csvText);
    if (rows.length === 0) return { headers: [], sample: [] };
    return {
      headers: rows[0].map((h, i) => ({ index: i, name: h || `Coluna ${i+1}` })),
      sample:  rows.slice(1, 4)
    };
  } catch (e) {
    return { headers: [], sample: [], error: e.message };
  }
}

// ─── SHOW ADD TRANSACTION DIALOG ─────────────────────────────
function showAddTransactionDialog() {
  const html = HtmlService.createHtmlOutputFromFile('AddTransactionDialog')
    .setWidth(480).setHeight(520);
  SpreadsheetApp.getUi().showModalDialog(html, '➕ Nova Transação');
}

function addManualTransaction(data) {
  try {
    const sheet = getSheet(SHEETS.TRANSACTIONS);
    const row = sheet.getLastRow() + 1;

    const date     = data.date ? new Date(data.date) : new Date();
    const amount   = parseFloat(data.amount) || 0;
    const currency = data.currency || 'BRL';

    sheet.getRange(row, 1, 1, 12).setValues([[
      date,
      data.description || '',
      amount,
      currency,
      data.type || 'Saída',
      data.category || '',
      data.subcategory || '',
      convertToBRL(amount, currency),
      convertToEUR(amount, currency),
      data.notes || '',
      'Manual',
      data.account || ''
    ]]);

    sheet.getRange(row, 1).setNumberFormat('dd/MM/yyyy');
    sheet.getRange(row, 3).setNumberFormat('#,##0.00');
    sheet.getRange(row, 8).setNumberFormat('R$ #,##0.00');
    sheet.getRange(row, 9).setNumberFormat('€ #,##0.00');

    return { success: true, message: 'Transação adicionada!' };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

// Returns categories list for dialog dropdowns
function getCategoriesForDialog() {
  const sheet = getSheet(SHEETS.CATEGORIES);
  if (!sheet) return [];
  const data = sheet.getRange('A3:C200').getValues().filter(r => r[0]);
  const map = {};
  data.forEach(r => {
    if (!map[r[0]]) map[r[0]] = [];
    if (r[1] && !map[r[0]].includes(r[1])) map[r[0]].push(r[1]);
  });
  return map;
}
