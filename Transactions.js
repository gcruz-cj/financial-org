// ============================================================
// TRANSACTIONS — Utility functions
// ============================================================

// Returns all transactions as array of objects
function getAllTransactions() {
  const sheet = getSheet(SHEETS.TRANSACTIONS);
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  if (lastRow < 3) return [];

  const data = sheet.getRange(3, 1, lastRow - 2, 12).getValues();
  return data
    .filter(row => row[0] && row[1])
    .map(row => ({
      date:        row[0],
      description: row[1],
      amount:      row[2],
      currency:    row[3],
      type:        row[4],
      category:    row[5],
      subcategory: row[6],
      amountBRL:   row[7],
      amountEUR:   row[8],
      notes:       row[9],
      source:      row[10],
      account:     row[11]
    }));
}

// Bulk recalc of all conversions — available from menu
function recalcAndRefreshAll() {
  recalcAllConversions();
  updateDashboard();
  SpreadsheetApp.getActiveSpreadsheet().toast('Tudo atualizado!', '✅', 3);
}

// Delete duplicate rows (same date + description + amount)
function removeDuplicates() {
  const sheet = getSheet(SHEETS.TRANSACTIONS);
  const lastRow = sheet.getLastRow();
  if (lastRow < 4) return;

  const data = sheet.getRange(3, 1, lastRow - 2, 12).getValues();
  const seen = new Set();
  const toDelete = [];

  data.forEach((row, i) => {
    const key = `${row[0]}|${row[1]}|${row[2]}|${row[3]}`;
    if (seen.has(key)) {
      toDelete.push(i + 3);
    } else {
      seen.add(key);
    }
  });

  // Delete from bottom up
  toDelete.reverse().forEach(r => sheet.deleteRow(r));

  const msg = toDelete.length > 0
    ? `${toDelete.length} linha(s) duplicada(s) removida(s).`
    : 'Nenhuma duplicata encontrada.';
  SpreadsheetApp.getActiveSpreadsheet().toast(msg, '🧹', 4);
}

// Sort transactions by date descending
function sortByDateDesc() {
  const sheet = getSheet(SHEETS.TRANSACTIONS);
  const lastRow = sheet.getLastRow();
  if (lastRow < 4) return;
  sheet.getRange(3, 1, lastRow - 2, 12).sort({ column: 1, ascending: false });
  SpreadsheetApp.getActiveSpreadsheet().toast('Ordenado por data!', '✅', 2);
}
