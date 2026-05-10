// ============================================================
// EXCHANGE RATES
// ============================================================

function updateExchangeRates() {
  const sheet = getSheet(SHEETS.SETTINGS);
  if (!sheet) return;

  // Refresh GOOGLEFINANCE formulas by re-setting them
  sheet.getRange('B4').setFormula('=IFERROR(GOOGLEFINANCE("CURRENCY:EURBRL"),0)');
  sheet.getRange('B5').setFormula('=IFERROR(GOOGLEFINANCE("CURRENCY:GBPBRL"),0)');
  sheet.getRange('B6').setFormula('=IFERROR(GOOGLEFINANCE("CURRENCY:GBPEUR"),0)');
  sheet.getRange('B7').setFormula('=IFERROR(GOOGLEFINANCE("CURRENCY:USDBRL"),0)');

  SpreadsheetApp.flush();
  Utilities.sleep(2000); // allow GOOGLEFINANCE to resolve

  const rates = getRates();
  const ts = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm');
  sheet.getRange('C4').setValue(`Atualizado: ${ts}`);
  sheet.getRange('C5').setValue(`Atualizado: ${ts}`);

  SpreadsheetApp.getActiveSpreadsheet().toast(
    `EUR→BRL: ${rates.EURBRL.toFixed(4)} | GBP→BRL: ${rates.GBPBRL.toFixed(4)}`,
    '✅ Câmbio atualizado',
    4
  );
}

// Returns live rates from Settings sheet
function getRates() {
  const sheet = getSheet(SHEETS.SETTINGS);
  const fallback = { EURBRL: 6.10, GBPBRL: 7.90, GBPEUR: 1.17, USDBRL: 5.70 };
  if (!sheet) return fallback;

  try {
    return {
      EURBRL: sheet.getRange('B4').getValue() || fallback.EURBRL,
      GBPBRL: sheet.getRange('B5').getValue() || fallback.GBPBRL,
      GBPEUR: sheet.getRange('B6').getValue() || fallback.GBPEUR,
      USDBRL: sheet.getRange('B7').getValue() || fallback.USDBRL
    };
  } catch(e) {
    return fallback;
  }
}

function convertToBRL(amount, currency) {
  if (!amount || amount === 0) return 0;
  const r = getRates();
  switch (currency) {
    case 'BRL': return amount;
    case 'EUR': return amount * r.EURBRL;
    case 'GBP': return amount * r.GBPBRL;
    default:    return amount;
  }
}

function convertToEUR(amount, currency) {
  if (!amount || amount === 0) return 0;
  const r = getRates();
  switch (currency) {
    case 'EUR': return amount;
    case 'BRL': return amount / r.EURBRL;
    case 'GBP': return amount * r.GBPEUR;
    default:    return amount;
  }
}

// Recalculates H and I for a given row in Transactions sheet
function recalcConvertedAmounts(row) {
  const sheet = getSheet(SHEETS.TRANSACTIONS);
  if (!sheet || row < 3) return;

  const rowData = sheet.getRange(row, 1, 1, 12).getValues()[0];
  const amount   = rowData[TRANSACTION_COLS.AMOUNT - 1];
  const currency = rowData[TRANSACTION_COLS.CURRENCY - 1];

  if (!amount || !currency) return;

  const brl = convertToBRL(amount, currency);
  const eur = convertToEUR(amount, currency);

  sheet.getRange(row, TRANSACTION_COLS.AMOUNT_BRL).setValue(brl);
  sheet.getRange(row, TRANSACTION_COLS.AMOUNT_EUR).setValue(eur);
}

// Recalculates all rows
function recalcAllConversions() {
  const sheet = getSheet(SHEETS.TRANSACTIONS);
  if (!sheet) return;
  const lastRow = sheet.getLastRow();
  if (lastRow < 3) return;

  const data = sheet.getRange(3, 1, lastRow - 2, 12).getValues();
  const brlVals = [];
  const eurVals = [];

  data.forEach(row => {
    const amount   = row[TRANSACTION_COLS.AMOUNT - 1];
    const currency = row[TRANSACTION_COLS.CURRENCY - 1];
    brlVals.push([currency ? convertToBRL(amount, currency) : '']);
    eurVals.push([currency ? convertToEUR(amount, currency) : '']);
  });

  sheet.getRange(3, TRANSACTION_COLS.AMOUNT_BRL, lastRow - 2, 1).setValues(brlVals);
  sheet.getRange(3, TRANSACTION_COLS.AMOUNT_EUR, lastRow - 2, 1).setValues(eurVals);
  SpreadsheetApp.getActiveSpreadsheet().toast('Conversões recalculadas!', '✅', 3);
}
