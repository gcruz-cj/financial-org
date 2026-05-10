// ============================================================
// FINANCIAL ORGANIZER — Entry point & triggers
// ============================================================

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('💼 Finanças')
    .addItem('🚀 Configurar Planilha (1ª vez)', 'setupSpreadsheet')
    .addSeparator()
    .addItem('📥 Importar Extrato (CSV)', 'showImportDialog')
    .addItem('➕ Adicionar Transação Manual', 'showAddTransactionDialog')
    .addSeparator()
    .addItem('🔄 Atualizar Câmbio', 'updateExchangeRates')
    .addItem('📊 Atualizar Dashboard', 'updateDashboard')
    .addSeparator()
    .addItem('🏠 Adicionar Boleto do Apartamento', 'showAddBoletoDialog')
    .addToUi();
}

// Installable trigger — must be set up via: Edit > Current project triggers
function onEditTrigger(e) {
  const sheet = e.range.getSheet();
  if (sheet.getName() === SHEETS.TRANSACTIONS) {
    recalcConvertedAmounts(e.range.getRow());
  }
}

// ============================================================
// CONSTANTS
// ============================================================
const SHEETS = {
  DASHBOARD:    '📊 Dashboard',
  TRANSACTIONS: '💳 Transações',
  BRL:          '🇧🇷 Gastos BRL',
  EUR:          '🇪🇺 Gastos EUR',
  GBP:          '🇬🇧 Gastos GBP',
  APARTMENT:    '🏠 Apartamento',
  CATEGORIES:   '📁 Categorias',
  SETTINGS:     '⚙️ Configurações',
  IMPORT:       '📥 Importar'
};

const TRANSACTION_COLS = {
  DATE:         1,  // A
  DESCRIPTION:  2,  // B
  AMOUNT:       3,  // C
  CURRENCY:     4,  // D
  TYPE:         5,  // E — Entrada / Saída
  CATEGORY:     6,  // F
  SUBCATEGORY:  7,  // G
  AMOUNT_BRL:   8,  // H
  AMOUNT_EUR:   9,  // I
  NOTES:        10, // J
  SOURCE:       11, // K
  ACCOUNT:      12  // L
};

const CURRENCIES = ['BRL', 'EUR', 'GBP'];
const TYPES      = ['Saída', 'Entrada'];
const COLORS = {
  HEADER_BG:    '#1B4332',
  HEADER_FG:    '#FFFFFF',
  INCOME_BG:    '#D8F3DC',
  EXPENSE_BG:   '#FFE8E8',
  SUBHEADER_BG: '#40916C',
  SUBHEADER_FG: '#FFFFFF',
  ALT_ROW:      '#F8FFF9',
  ACCENT:       '#52B788',
  RED:          '#D62828',
  BLUE:         '#1565C0',
  YELLOW_BG:    '#FFF9C4',
  GRAY_BG:      '#F5F5F5'
};

function getSheet(name) {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
}

function getOrCreateSheet(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}
