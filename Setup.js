// ============================================================
// SETUP — Creates all sheets and initial structure
// ============================================================

function setupSpreadsheet() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.alert(
    '🚀 Configurar Planilha',
    'Isso vai criar/reconfigurar todas as abas. Dados existentes nas abas serão preservados na aba Transações. Continuar?',
    ui.ButtonSet.YES_NO
  );
  if (res !== ui.Button.YES) return;

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  _ensureSheetOrder(ss);
  setupSettingsSheet();
  setupCategoriesSheet();
  setupTransactionsSheet();
  setupCurrencyViews();
  setupApartmentSheet();
  setupImportSheet();
  setupDashboardSheet();
  updateExchangeRates();
  updateDashboard();

  ss.setActiveSheet(ss.getSheetByName(SHEETS.DASHBOARD));
  ui.alert('✅ Pronto!', 'Planilha configurada com sucesso!\n\nPróximos passos:\n1. Adicione seus dados na aba "💳 Transações"\n2. Use o menu 💼 Finanças > Importar Extrato para importar CSVs\n3. Atualize o câmbio quando necessário', ui.ButtonSet.OK);
}

function _ensureSheetOrder(ss) {
  const desired = [
    SHEETS.DASHBOARD, SHEETS.TRANSACTIONS,
    SHEETS.BRL, SHEETS.EUR, SHEETS.GBP,
    SHEETS.APARTMENT, SHEETS.CATEGORIES,
    SHEETS.SETTINGS, SHEETS.IMPORT
  ];
  desired.forEach((name, i) => {
    let sheet = ss.getSheetByName(name);
    if (!sheet) sheet = ss.insertSheet(name);
    ss.setActiveSheet(sheet);
    ss.moveActiveSheet(i + 1);
  });
  // Remove default "Página1" / "Sheet1" if empty
  ['Página1','Sheet1','Plan1'].forEach(n => {
    const s = ss.getSheetByName(n);
    if (s && s.getLastRow() === 0) ss.deleteSheet(s);
  });
}

// ─── SETTINGS ───────────────────────────────────────────────
function setupSettingsSheet() {
  const sheet = getOrCreateSheet(SHEETS.SETTINGS);
  sheet.clear();
  sheet.setColumnWidth(1, 220);
  sheet.setColumnWidth(2, 160);
  sheet.setColumnWidth(3, 300);

  _setHeader(sheet, '⚙️ Configurações & Câmbio', 3);

  const data = [
    ['CÂMBIO (atualizado automaticamente)', '', ''],
    ['EUR → BRL', '', 'Fonte: Google Finance'],
    ['GBP → BRL', '', 'Fonte: Google Finance'],
    ['GBP → EUR', '', 'Fonte: Google Finance'],
    ['USD → BRL', '', 'Fonte: Google Finance'],
    ['', '', ''],
    ['CONTAS', '', ''],
    ['Conta principal EUR', 'Conta Europeia', ''],
    ['Conta principal GBP', 'Conta UK', ''],
    ['Conta principal BRL', 'Conta Brasil', ''],
    ['', '', ''],
    ['CONFIGURAÇÕES', '', ''],
    ['Moeda base do dashboard', 'BRL', 'BRL ou EUR'],
    ['Mês/Ano atual', '', '=TEXT(TODAY(),"MM/YYYY")']
  ];

  const startRow = 3;
  data.forEach((row, i) => {
    const r = startRow + i;
    sheet.getRange(r, 1, 1, 3).setValues([row]);
    if (row[0] === 'CÂMBIO (atualizado automaticamente)' ||
        row[0] === 'CONTAS' || row[0] === 'CONFIGURAÇÕES') {
      sheet.getRange(r, 1, 1, 3)
        .setBackground(COLORS.SUBHEADER_BG)
        .setFontColor(COLORS.SUBHEADER_FG)
        .setFontWeight('bold');
    }
  });

  // GOOGLEFINANCE formulas for exchange rates (rows 4-7)
  sheet.getRange('B4').setFormula('=IFERROR(GOOGLEFINANCE("CURRENCY:EURBRL"),0)');
  sheet.getRange('B5').setFormula('=IFERROR(GOOGLEFINANCE("CURRENCY:GBPBRL"),0)');
  sheet.getRange('B6').setFormula('=IFERROR(GOOGLEFINANCE("CURRENCY:GBPEUR"),0)');
  sheet.getRange('B7').setFormula('=IFERROR(GOOGLEFINANCE("CURRENCY:USDBRL"),0)');

  sheet.getRange('B4:B7')
    .setNumberFormat('#,##0.0000')
    .setBackground(COLORS.YELLOW_BG)
    .setFontWeight('bold');

  _freezeAndFormat(sheet, 2, 0);
}

// ─── CATEGORIES ─────────────────────────────────────────────
function setupCategoriesSheet() {
  const sheet = getOrCreateSheet(SHEETS.CATEGORIES);
  sheet.clear();
  sheet.setColumnWidth(1, 200);
  sheet.setColumnWidth(2, 200);
  sheet.setColumnWidth(3, 100);

  _setHeader(sheet, '📁 Categorias de Gastos', 3);

  const headers = ['Categoria', 'Subcategoria', 'Tipo'];
  sheet.getRange(2, 1, 1, 3).setValues([headers])
    .setBackground(COLORS.SUBHEADER_BG)
    .setFontColor(COLORS.SUBHEADER_FG)
    .setFontWeight('bold');

  const cats = [
    ['Moradia','Aluguel','Saída'],
    ['Moradia','Condomínio','Saída'],
    ['Moradia','IPTU','Saída'],
    ['Moradia','Energia','Saída'],
    ['Moradia','Água/Gás','Saída'],
    ['Moradia','Internet','Saída'],
    ['Apartamento','Entrada','Saída'],
    ['Apartamento','Boleto','Saída'],
    ['Apartamento','Documentação','Saída'],
    ['Alimentação','Supermercado','Saída'],
    ['Alimentação','Restaurante','Saída'],
    ['Alimentação','Delivery','Saída'],
    ['Alimentação','Café/Padaria','Saída'],
    ['Transporte','Combustível','Saída'],
    ['Transporte','Transporte Público','Saída'],
    ['Transporte','Uber/Taxi','Saída'],
    ['Transporte','Estacionamento','Saída'],
    ['Saúde','Farmácia','Saída'],
    ['Saúde','Médico/Dentista','Saída'],
    ['Saúde','Academia','Saída'],
    ['Saúde','Plano de Saúde','Saída'],
    ['Contas','Telefone','Saída'],
    ['Contas','Streaming','Saída'],
    ['Contas','Assinaturas','Saída'],
    ['Lazer','Cinema/Teatro','Saída'],
    ['Lazer','Viagem','Saída'],
    ['Lazer','Hobbies','Saída'],
    ['Lazer','Presentes','Saída'],
    ['Vestuário','Roupas','Saída'],
    ['Vestuário','Calçados','Saída'],
    ['Vestuário','Acessórios','Saída'],
    ['Educação','Cursos','Saída'],
    ['Educação','Livros','Saída'],
    ['Financeiro','Conversão de Moeda','Saída'],
    ['Financeiro','Tarifa Bancária','Saída'],
    ['Financeiro','Imposto','Saída'],
    ['Investimentos','Ações','Saída'],
    ['Outros','Outros','Saída'],
    ['Receita','Salário','Entrada'],
    ['Receita','Venda de Ações','Entrada'],
    ['Receita','Conversão Recebida','Entrada'],
    ['Receita','Outros','Entrada']
  ];

  sheet.getRange(3, 1, cats.length, 3).setValues(cats);

  // Color by type
  cats.forEach((row, i) => {
    const bg = row[2] === 'Entrada' ? COLORS.INCOME_BG : (i % 2 === 0 ? '#FFFFFF' : COLORS.ALT_ROW);
    sheet.getRange(3 + i, 1, 1, 3).setBackground(bg);
  });

  sheet.getRange(3, 3, cats.length, 1).setHorizontalAlignment('center');
  _freezeAndFormat(sheet, 2, 0);
}

// ─── TRANSACTIONS ────────────────────────────────────────────
function setupTransactionsSheet() {
  const sheet = getOrCreateSheet(SHEETS.TRANSACTIONS);

  // Only clear header if sheet is truly new (no data beyond row 2)
  const lastRow = sheet.getLastRow();

  _setHeader(sheet, '💳 Transações', 12);

  const headers = [
    'Data','Descrição','Valor Original','Moeda','Tipo',
    'Categoria','Subcategoria','Valor em BRL','Valor em EUR',
    'Notas','Fonte','Conta'
  ];
  sheet.getRange(2, 1, 1, headers.length)
    .setValues([headers])
    .setBackground(COLORS.SUBHEADER_BG)
    .setFontColor(COLORS.SUBHEADER_FG)
    .setFontWeight('bold');

  // Column widths
  [100,220,110,70,80,140,160,110,110,180,90,130].forEach((w,i) => {
    sheet.setColumnWidth(i+1, w);
  });

  // Number format
  sheet.getRange('C:C').setNumberFormat('#,##0.00');
  sheet.getRange('H:H').setNumberFormat('R$ #,##0.00');
  sheet.getRange('I:I').setNumberFormat('€ #,##0.00');
  sheet.getRange('A:A').setNumberFormat('dd/MM/yyyy');

  // Data validation — Currency
  const currencyRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(CURRENCIES, true).setAllowInvalid(false).build();
  sheet.getRange('D3:D10000').setDataValidation(currencyRule);

  // Data validation — Type
  const typeRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(TYPES, true).setAllowInvalid(false).build();
  sheet.getRange('E3:E10000').setDataValidation(typeRule);

  // Data validation — Category (from Categories sheet)
  const catRule = SpreadsheetApp.newDataValidation()
    .requireValueInRange(getSheet(SHEETS.CATEGORIES).getRange('A3:A200'), true)
    .setAllowInvalid(true).build();
  sheet.getRange('F3:F10000').setDataValidation(catRule);

  // Conditional formatting — Entrada = green bg, Saída = red bg
  const rules = sheet.getConditionalFormatRules();
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Entrada')
      .setBackground(COLORS.INCOME_BG)
      .setRanges([sheet.getRange('A3:L10000')])
      .build()
  );
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Saída')
      .setBackground(COLORS.EXPENSE_BG)
      .setRanges([sheet.getRange('A3:L10000')])
      .build()
  );
  sheet.setConditionalFormatRules(rules);

  _freezeAndFormat(sheet, 2, 1);

  // Add sample data if sheet is new
  if (lastRow <= 2) {
    _addSampleTransactions(sheet);
  }
}

function _addSampleTransactions(sheet) {
  const today = new Date();
  const fmt = d => Utilities.formatDate(d, 'America/Sao_Paulo', 'dd/MM/yyyy');
  const d = (days) => { const x = new Date(today); x.setDate(x.getDate() - days); return fmt(x); };

  const samples = [
    [d(60),'Salário',3200,'EUR','Entrada','Receita','Salário','','','Salário mensal','Manual','Conta Europeia'],
    [d(58),'Venda de Ações',10000,'GBP','Entrada','Receita','Venda de Ações','','','Ações vendidas','Manual','Conta UK'],
    [d(55),'Conversão GBP→BRL',0,'GBP','Saída','Financeiro','Conversão de Moeda','','','Enviado para Brasil','Manual','Conta UK'],
    [d(55),'Recebimento conversão',7200,'BRL','Entrada','Receita','Conversão Recebida','','','Recebido no Brasil','Manual','Conta Brasil'],
    [d(50),'Entrada Apartamento',14700,'BRL','Saída','Apartamento','Entrada','','','Entrada apê na planta','Manual','Conta Brasil'],
    [d(30),'Salário',3200,'EUR','Entrada','Receita','Salário','','','Salário mensal','Manual','Conta Europeia'],
    [d(25),'Aluguel',900,'EUR','Saída','Moradia','Aluguel','','','','Manual','Conta Europeia'],
    [d(20),'Supermercado',85,'EUR','Saída','Alimentação','Supermercado','','','','Manual','Conta Europeia'],
    [d(18),'Academia',45,'EUR','Saída','Saúde','Academia','','','','Manual','Conta Europeia'],
    [d(15),'Telefone',25,'EUR','Saída','Contas','Telefone','','','','Manual','Conta Europeia'],
    [d(12),'Restaurante',42,'EUR','Saída','Alimentação','Restaurante','','','','Manual','Conta Europeia'],
    [d(10),'Uber',8.50,'EUR','Saída','Transporte','Uber/Taxi','','','','Manual','Conta Europeia'],
    [d(8),'Streaming (Netflix/Spotify)',25,'BRL','Saída','Contas','Streaming','','','','Manual','Conta Brasil'],
    [d(5),'Farmácia',38,'BRL','Saída','Saúde','Farmácia','','','','Manual','Conta Brasil'],
    [d(2),'Delivery',55,'BRL','Saída','Alimentação','Delivery','','','','Manual','Conta Brasil']
  ];

  sheet.getRange(3, 1, samples.length, 12).setValues(samples);
  sheet.getRange(3, 1, samples.length, 1).setNumberFormat('dd/MM/yyyy');

  // Recalculate BRL/EUR for sample rows
  for (let i = 0; i < samples.length; i++) {
    recalcConvertedAmounts(3 + i);
  }
}

// ─── CURRENCY VIEWS ──────────────────────────────────────────
function setupCurrencyViews() {
  _setupCurrencyView(SHEETS.BRL, 'BRL', '🇧🇷');
  _setupCurrencyView(SHEETS.EUR, 'EUR', '🇪🇺');
  _setupCurrencyView(SHEETS.GBP, 'GBP', '🇬🇧');
}

function _setupCurrencyView(sheetName, currency, flag) {
  const sheet = getOrCreateSheet(sheetName);
  sheet.clear();

  const transTab = SHEETS.TRANSACTIONS.replace(/'/g, "\\'");
  const headerLabel = `${flag} Transações em ${currency}`;

  _setHeader(sheet, headerLabel, 12);

  // Summary row
  sheet.getRange(2, 1).setValue('RESUMO').setFontWeight('bold').setBackground(COLORS.SUBHEADER_BG).setFontColor(COLORS.SUBHEADER_FG);
  sheet.getRange(2, 2).setFormula(
    `=IFERROR("Total Entradas: "&TEXT(SUMPRODUCT(('💳 Transações'!D$3:D$10000="${currency}")*('💳 Transações'!E$3:E$10000="Entrada")*'💳 Transações'!C$3:C$10000),"#,##0.00"),"0")`
  );
  sheet.getRange(2, 4).setFormula(
    `=IFERROR("Total Saídas: "&TEXT(SUMPRODUCT(('💳 Transações'!D$3:D$10000="${currency}")*('💳 Transações'!E$3:E$10000="Saída")*'💳 Transações'!C$3:C$10000),"#,##0.00"),"0")`
  );
  sheet.getRange(2, 2, 1, 3).setBackground(COLORS.INCOME_BG);
  sheet.getRange(2, 4, 1, 3).setBackground(COLORS.EXPENSE_BG);

  // QUERY for filtered transactions
  const queryFormula = `=IFERROR(QUERY('💳 Transações'!A$2:L$10000,"SELECT A,B,C,D,E,F,G,H,I,J,K,L WHERE D='${currency}' ORDER BY A DESC LABEL A 'Data',B 'Descrição',C 'Valor',D 'Moeda',E 'Tipo',F 'Categoria',G 'Subcategoria',H 'Valor BRL',I 'Valor EUR',J 'Notas',K 'Fonte',L 'Conta'",1),"Sem transações em ${currency}")`;
  sheet.getRange(3, 1).setFormula(queryFormula);

  [100,220,110,70,80,140,160,110,110,180,90,130].forEach((w,i) => sheet.setColumnWidth(i+1, w));
  _freezeAndFormat(sheet, 3, 1);
}

// ─── IMPORT SHEET ────────────────────────────────────────────
function setupImportSheet() {
  const sheet = getOrCreateSheet(SHEETS.IMPORT);
  sheet.clear();
  sheet.setColumnWidth(1, 500);
  sheet.setColumnWidth(2, 200);

  _setHeader(sheet, '📥 Área de Importação de Extratos', 8);

  const info = [
    ['COMO IMPORTAR VIA MENU', ''],
    ['1. Clique em 💼 Finanças > Importar Extrato (CSV)', ''],
    ['2. Selecione o arquivo CSV do seu banco', ''],
    ['3. Configure o mapeamento de colunas', ''],
    ['4. Clique em Importar', ''],
    ['', ''],
    ['FORMATOS SUPORTADOS', ''],
    ['✅ CSV genérico (qualquer banco)', ''],
    ['✅ Nubank (exportar do app)', ''],
    ['✅ Inter (exportar do app)', ''],
    ['✅ Wise / Revolut (exportar)', ''],
    ['', ''],
    ['DICA PARA PDF', ''],
    ['Para bancos que só exportam PDF:', ''],
    ['1. Abra o PDF do extrato', ''],
    ['2. Use smallpdf.com ou Adobe para converter para Excel/CSV', ''],
    ['3. Importe o CSV gerado aqui', ''],
    ['', ''],
    ['ÁREA DE COLA RÁPIDA (CSV)', ''],
    ['Cole seu CSV abaixo e use o menu para processar:', '']
  ];

  info.forEach((row, i) => {
    const r = 3 + i;
    sheet.getRange(r, 1, 1, 2).setValues([row]);
    if (row[0].startsWith('COMO') || row[0].startsWith('FORMATOS') ||
        row[0].startsWith('DICA') || row[0].startsWith('ÁREA')) {
      sheet.getRange(r, 1, 1, 2).setBackground(COLORS.SUBHEADER_BG).setFontColor(COLORS.SUBHEADER_FG).setFontWeight('bold');
    }
  });

  // Paste area
  sheet.getRange(24, 1).setValue('(Cole o conteúdo CSV aqui)').setFontColor('#AAAAAA').setFontStyle('italic');
  sheet.getRange(24, 1, 200, 8).setBorder(true, true, true, true, false, false, '#CCCCCC', SpreadsheetApp.BorderStyle.DASHED);
}

// ─── HELPERS ─────────────────────────────────────────────────
function _setHeader(sheet, title, colSpan) {
  sheet.getRange(1, 1, 1, colSpan)
    .merge()
    .setValue(title)
    .setBackground(COLORS.HEADER_BG)
    .setFontColor(COLORS.HEADER_FG)
    .setFontWeight('bold')
    .setFontSize(13)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 36);
}

function _freezeAndFormat(sheet, rows, cols) {
  if (rows > 0) sheet.setFrozenRows(rows);
  if (cols > 0) sheet.setFrozenColumns(cols);
}
