// ============================================================
// DASHBOARD — Overview sheet
// ============================================================

function setupDashboardSheet() {
  const sheet = getOrCreateSheet(SHEETS.DASHBOARD);
  sheet.clear();

  sheet.setColumnWidth(1, 180);
  sheet.setColumnWidth(2, 160);
  sheet.setColumnWidth(3, 160);
  sheet.setColumnWidth(4, 30);  // spacer
  sheet.setColumnWidth(5, 180);
  sheet.setColumnWidth(6, 160);
  sheet.setColumnWidth(7, 160);

  _buildDashboardLayout(sheet);
  _freezeAndFormat(sheet, 3, 0);
}

function updateDashboard() {
  const sheet = getSheet(SHEETS.DASHBOARD);
  if (!sheet) { setupDashboardSheet(); return; }

  sheet.clear();
  sheet.setColumnWidth(1, 180);
  sheet.setColumnWidth(2, 160);
  sheet.setColumnWidth(3, 160);
  sheet.setColumnWidth(4, 30);
  sheet.setColumnWidth(5, 180);
  sheet.setColumnWidth(6, 160);
  sheet.setColumnWidth(7, 160);

  _buildDashboardLayout(sheet);
  _freezeAndFormat(sheet, 3, 0);

  SpreadsheetApp.getActiveSpreadsheet().toast('Dashboard atualizado!', '✅', 3);
}

function _buildDashboardLayout(sheet) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const name = ss.getName();

  // ── TITLE BAR ──────────────────────────────────────────────
  sheet.getRange(1, 1, 1, 7).merge()
    .setValue('💼 ' + name + ' — Painel Financeiro')
    .setBackground(COLORS.HEADER_BG).setFontColor(COLORS.HEADER_FG)
    .setFontWeight('bold').setFontSize(15)
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.setRowHeight(1, 44);

  // Subtitle with date
  sheet.getRange(2, 1, 1, 4).merge()
    .setFormula('="Atualizado em: "&TEXT(NOW(),"dd/MM/yyyy HH:mm")')
    .setBackground(COLORS.HEADER_BG).setFontColor('#AAAAAA').setFontSize(10)
    .setHorizontalAlignment('left').setVerticalAlignment('middle');
  sheet.getRange(2, 5, 1, 3).merge()
    .setFormula('="Mês atual: "&TEXT(TODAY(),"MMMM/yyyy")')
    .setBackground(COLORS.HEADER_BG).setFontColor('#AAAAAA').setFontSize(10)
    .setHorizontalAlignment('right').setVerticalAlignment('middle');
  sheet.setRowHeight(2, 24);

  let row = 4;

  // ── CÂMBIO ─────────────────────────────────────────────────
  row = _sectionHeader(sheet, row, '💱 Câmbio ao Vivo (Google Finance)', 7);
  const rateLabels = [
    ['EUR → BRL', `='⚙️ Configurações'!B4`, '#,##0.0000'],
    ['GBP → BRL', `='⚙️ Configurações'!B5`, '#,##0.0000'],
    ['GBP → EUR', `='⚙️ Configurações'!B6`, '#,##0.0000'],
    ['USD → BRL', `='⚙️ Configurações'!B7`, '#,##0.0000']
  ];
  rateLabels.forEach((r, i) => {
    const col = 1 + i * 2;
    if (col > 7) return;
    sheet.getRange(row, col).setValue(r[0]).setFontWeight('bold').setBackground(COLORS.GRAY_BG);
    sheet.getRange(row, col + 1).setFormula(r[1]).setNumberFormat(r[2])
      .setBackground(COLORS.YELLOW_BG).setFontWeight('bold').setFontSize(11)
      .setHorizontalAlignment('center');
  });
  sheet.setRowHeight(row, 28);
  row += 2;

  // ── TOTALS: RECEITA × GASTOS ────────────────────────────────
  row = _sectionHeader(sheet, row, '📊 Resumo Geral — Todos os Períodos', 7);

  // Left block: Em BRL
  _card(sheet, row, 1, 3, '🇧🇷 TOTAL EM REAIS (BRL)', COLORS.SUBHEADER_BG, COLORS.SUBHEADER_FG);
  row++;
  _summaryBlock(sheet, row, 1, 'BRL');
  const brlRows = 5;

  // Right block: Em EUR
  _card(sheet, row - 1, 5, 3, '🇪🇺 TOTAL EM EUROS (EUR)', COLORS.SUBHEADER_BG, COLORS.SUBHEADER_FG);
  _summaryBlockEUR(sheet, row, 5);
  row += brlRows + 1;

  // ── GASTOS POR MOEDA ────────────────────────────────────────
  row = _sectionHeader(sheet, row, '💵 Gastos por Moeda (Saídas)', 7);

  const currencies = [
    { code: 'BRL', flag: '🇧🇷', col: 1 },
    { code: 'EUR', flag: '🇪🇺', col: 3 },
    { code: 'GBP', flag: '🇬🇧', col: 5 }
  ];
  currencies.forEach(c => {
    _currencyBlock(sheet, row, c.col, c.code, c.flag);
  });
  row += 7;

  // ── GASTOS POR CATEGORIA ────────────────────────────────────
  row = _sectionHeader(sheet, row, '🏷️ Gastos por Categoria (em BRL equiv.)', 7);
  row = _categoryBreakdown(sheet, row);
  row++;

  // ── MÊS ATUAL ───────────────────────────────────────────────
  row = _sectionHeader(sheet, row, '📅 Mês Atual', 7);
  row = _currentMonthBlock(sheet, row);
  row++;

  // ── APARTAMENTO QUICK SUMMARY ───────────────────────────────
  row = _sectionHeader(sheet, row, '🏠 Apartamento — Resumo', 7);
  _apartmentSummaryOnDashboard(sheet, row);
}

// ─── HELPERS ─────────────────────────────────────────────────

function _sectionHeader(sheet, row, title, span) {
  sheet.getRange(row, 1, 1, span).merge()
    .setValue(title)
    .setBackground(COLORS.SUBHEADER_BG)
    .setFontColor(COLORS.SUBHEADER_FG)
    .setFontWeight('bold').setFontSize(11)
    .setHorizontalAlignment('left')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(row, 28);
  return row + 1;
}

function _card(sheet, row, col, span, label, bg, fg) {
  sheet.getRange(row, col, 1, span).merge()
    .setValue(label).setBackground(bg).setFontColor(fg)
    .setFontWeight('bold').setHorizontalAlignment('center');
  sheet.setRowHeight(row, 26);
}

function _summaryBlock(sheet, row, col, currency) {
  const txSheet = SHEETS.TRANSACTIONS;
  const lines = [
    ['Total Entradas (BRL)',
     `=IFERROR(SUMPRODUCT(('💳 Transações'!D$3:D$10000="BRL")*('💳 Transações'!E$3:E$10000="Entrada")*'💳 Transações'!C$3:C$10000),0)`,
     'R$ #,##0.00', COLORS.INCOME_BG],
    ['Total Saídas (BRL)',
     `=IFERROR(SUMPRODUCT(('💳 Transações'!D$3:D$10000="BRL")*('💳 Transações'!E$3:E$10000="Saída")*'💳 Transações'!C$3:C$10000),0)`,
     'R$ #,##0.00', COLORS.EXPENSE_BG],
    ['Saídas (BRL equiv. de EUR)',
     `=IFERROR(SUMPRODUCT(('💳 Transações'!D$3:D$10000="EUR")*('💳 Transações'!E$3:E$10000="Saída")*'💳 Transações'!H$3:H$10000),0)`,
     'R$ #,##0.00', COLORS.EXPENSE_BG],
    ['Saídas (BRL equiv. de GBP)',
     `=IFERROR(SUMPRODUCT(('💳 Transações'!D$3:D$10000="GBP")*('💳 Transações'!E$3:E$10000="Saída")*'💳 Transações'!H$3:H$10000),0)`,
     'R$ #,##0.00', COLORS.EXPENSE_BG],
    ['TOTAL SAÍDAS (BRL equiv.)',
     `=IFERROR(SUMPRODUCT(('💳 Transações'!E$3:E$10000="Saída")*'💳 Transações'!H$3:H$10000),0)`,
     'R$ #,##0.00', '#FFD6D6']
  ];
  lines.forEach((line, i) => {
    sheet.getRange(row + i, col).setValue(line[0]).setBackground(line[3]).setFontSize(10);
    sheet.getRange(row + i, col + 1, 1, 2).merge()
      .setFormula(line[1]).setNumberFormat(line[2])
      .setBackground(line[3]).setFontWeight(i === 4 ? 'bold' : 'normal')
      .setHorizontalAlignment('right');
    sheet.setRowHeight(row + i, 24);
  });
}

function _summaryBlockEUR(sheet, row, col) {
  const lines = [
    ['Total Entradas (EUR)',
     `=IFERROR(SUMPRODUCT(('💳 Transações'!D$3:D$10000="EUR")*('💳 Transações'!E$3:E$10000="Entrada")*'💳 Transações'!C$3:C$10000),0)`,
     '€ #,##0.00', COLORS.INCOME_BG],
    ['Total Saídas (EUR)',
     `=IFERROR(SUMPRODUCT(('💳 Transações'!D$3:D$10000="EUR")*('💳 Transações'!E$3:E$10000="Saída")*'💳 Transações'!C$3:C$10000),0)`,
     '€ #,##0.00', COLORS.EXPENSE_BG],
    ['Saídas (EUR equiv. de BRL)',
     `=IFERROR(SUMPRODUCT(('💳 Transações'!D$3:D$10000="BRL")*('💳 Transações'!E$3:E$10000="Saída")*'💳 Transações'!I$3:I$10000),0)`,
     '€ #,##0.00', COLORS.EXPENSE_BG],
    ['Saídas (EUR equiv. de GBP)',
     `=IFERROR(SUMPRODUCT(('💳 Transações'!D$3:D$10000="GBP")*('💳 Transações'!E$3:E$10000="Saída")*'💳 Transações'!I$3:I$10000),0)`,
     '€ #,##0.00', COLORS.EXPENSE_BG],
    ['TOTAL SAÍDAS (EUR equiv.)',
     `=IFERROR(SUMPRODUCT(('💳 Transações'!E$3:E$10000="Saída")*'💳 Transações'!I$3:I$10000),0)`,
     '€ #,##0.00', '#FFD6D6']
  ];
  lines.forEach((line, i) => {
    sheet.getRange(row + i, col).setValue(line[0]).setBackground(line[3]).setFontSize(10);
    sheet.getRange(row + i, col + 1, 1, 2).merge()
      .setFormula(line[1]).setNumberFormat(line[2])
      .setBackground(line[3]).setFontWeight(i === 4 ? 'bold' : 'normal')
      .setHorizontalAlignment('right');
    sheet.setRowHeight(row + i, 24);
  });
}

function _currencyBlock(sheet, row, col, currency, flag) {
  sheet.getRange(row, col, 1, 2).merge()
    .setValue(`${flag} ${currency}`)
    .setBackground(COLORS.SUBHEADER_BG).setFontColor(COLORS.SUBHEADER_FG)
    .setFontWeight('bold').setHorizontalAlignment('center');

  const entradaFormula = `=IFERROR(SUMPRODUCT(('💳 Transações'!D$3:D$10000="${currency}")*('💳 Transações'!E$3:E$10000="Entrada")*'💳 Transações'!C$3:C$10000),0)`;
  const saidaFormula   = `=IFERROR(SUMPRODUCT(('💳 Transações'!D$3:D$10000="${currency}")*('💳 Transações'!E$3:E$10000="Saída")*'💳 Transações'!C$3:C$10000),0)`;
  const fmt = currency === 'BRL' ? 'R$ #,##0.00' : (currency === 'EUR' ? '€ #,##0.00' : '£ #,##0.00');

  const items = [
    ['Entradas', entradaFormula, fmt, COLORS.INCOME_BG],
    ['Saídas',   saidaFormula,   fmt, COLORS.EXPENSE_BG],
    ['Saldo',
     `=IFERROR(SUMPRODUCT(('💳 Transações'!D$3:D$10000="${currency}")*IF('💳 Transações'!E$3:E$10000="Entrada",1,-1)*'💳 Transações'!C$3:C$10000),0)`,
     fmt, COLORS.YELLOW_BG],
    ['Qtd. transações',
     `=IFERROR(COUNTIF('💳 Transações'!D$3:D$10000,"${currency}"),0)`,
     '#,##0', COLORS.GRAY_BG],
    ['Último lançamento',
     `=IFERROR(TEXT(MAXIFS('💳 Transações'!A$3:A$10000,'💳 Transações'!D$3:D$10000,"${currency}"),"dd/MM/yyyy"),"—")`,
     '@', COLORS.GRAY_BG]
  ];

  items.forEach((item, i) => {
    sheet.getRange(row + 1 + i, col).setValue(item[0]).setBackground(item[3]).setFontSize(10);
    sheet.getRange(row + 1 + i, col + 1).setFormula(item[1]).setNumberFormat(item[2])
      .setBackground(item[3]).setFontWeight(i === 2 ? 'bold' : 'normal')
      .setHorizontalAlignment('right');
    sheet.setRowHeight(row + 1 + i, 24);
  });
}

function _categoryBreakdown(sheet, row) {
  const catSheet = getSheet(SHEETS.CATEGORIES);
  if (!catSheet) return row + 1;

  const cats = catSheet.getRange('A3:A200').getValues().flat().filter(c => c && c !== '');
  const unique = [...new Set(cats)].filter(c => c !== 'Receita');

  const headers = ['Categoria', 'Saídas (BRL equiv.)', 'Saídas (EUR equiv.)', '', 'Categoria', 'Saídas (BRL equiv.)', 'Saídas (EUR equiv.)'];
  sheet.getRange(row, 1, 1, 7).setValues([headers])
    .setBackground(COLORS.GRAY_BG).setFontWeight('bold').setFontSize(10);
  row++;

  const half = Math.ceil(unique.length / 2);
  for (let i = 0; i < half; i++) {
    // Left column
    const cat1 = unique[i];
    const brlF1 = `=IFERROR(SUMPRODUCT(('💳 Transações'!E$3:E$10000="Saída")*('💳 Transações'!F$3:F$10000="${cat1}")*'💳 Transações'!H$3:H$10000),0)`;
    const eurF1 = `=IFERROR(SUMPRODUCT(('💳 Transações'!E$3:E$10000="Saída")*('💳 Transações'!F$3:F$10000="${cat1}")*'💳 Transações'!I$3:I$10000),0)`;

    sheet.getRange(row + i, 1).setValue(cat1).setBackground(i % 2 === 0 ? '#FFFFFF' : COLORS.ALT_ROW).setFontSize(10);
    sheet.getRange(row + i, 2).setFormula(brlF1).setNumberFormat('R$ #,##0.00').setHorizontalAlignment('right').setBackground(i % 2 === 0 ? COLORS.EXPENSE_BG : '#FFD0D0').setFontSize(10);
    sheet.getRange(row + i, 3).setFormula(eurF1).setNumberFormat('€ #,##0.00').setHorizontalAlignment('right').setBackground(i % 2 === 0 ? COLORS.EXPENSE_BG : '#FFD0D0').setFontSize(10);
    sheet.setRowHeight(row + i, 22);

    // Right column
    if (i + half < unique.length) {
      const cat2 = unique[i + half];
      const brlF2 = `=IFERROR(SUMPRODUCT(('💳 Transações'!E$3:E$10000="Saída")*('💳 Transações'!F$3:F$10000="${cat2}")*'💳 Transações'!H$3:H$10000),0)`;
      const eurF2 = `=IFERROR(SUMPRODUCT(('💳 Transações'!E$3:E$10000="Saída")*('💳 Transações'!F$3:F$10000="${cat2}")*'💳 Transações'!I$3:I$10000),0)`;

      sheet.getRange(row + i, 5).setValue(cat2).setBackground(i % 2 === 0 ? '#FFFFFF' : COLORS.ALT_ROW).setFontSize(10);
      sheet.getRange(row + i, 6).setFormula(brlF2).setNumberFormat('R$ #,##0.00').setHorizontalAlignment('right').setBackground(i % 2 === 0 ? COLORS.EXPENSE_BG : '#FFD0D0').setFontSize(10);
      sheet.getRange(row + i, 7).setFormula(eurF2).setNumberFormat('€ #,##0.00').setHorizontalAlignment('right').setBackground(i % 2 === 0 ? COLORS.EXPENSE_BG : '#FFD0D0').setFontSize(10);
    }
  }
  return row + half;
}

function _currentMonthBlock(sheet, row) {
  const items = [
    ['Mês/Ano', `=TEXT(TODAY(),"MMMM/yyyy")`, '@'],
    ['Entradas do mês (BRL)',
     `=IFERROR(SUMPRODUCT((MONTH('💳 Transações'!A$3:A$10000)=MONTH(TODAY()))*(YEAR('💳 Transações'!A$3:A$10000)=YEAR(TODAY()))*('💳 Transações'!E$3:E$10000="Entrada")*'💳 Transações'!H$3:H$10000),0)`,
     'R$ #,##0.00'],
    ['Saídas do mês (BRL equiv.)',
     `=IFERROR(SUMPRODUCT((MONTH('💳 Transações'!A$3:A$10000)=MONTH(TODAY()))*(YEAR('💳 Transações'!A$3:A$10000)=YEAR(TODAY()))*('💳 Transações'!E$3:E$10000="Saída")*'💳 Transações'!H$3:H$10000),0)`,
     'R$ #,##0.00'],
    ['Saídas do mês (EUR equiv.)',
     `=IFERROR(SUMPRODUCT((MONTH('💳 Transações'!A$3:A$10000)=MONTH(TODAY()))*(YEAR('💳 Transações'!A$3:A$10000)=YEAR(TODAY()))*('💳 Transações'!E$3:E$10000="Saída")*'💳 Transações'!I$3:I$10000),0)`,
     '€ #,##0.00'],
    ['Qtd. de lançamentos no mês',
     `=IFERROR(SUMPRODUCT((MONTH('💳 Transações'!A$3:A$10000)=MONTH(TODAY()))*(YEAR('💳 Transações'!A$3:A$10000)=YEAR(TODAY()))*('💳 Transações'!A$3:A$10000<>"")),0)`,
     '#,##0']
  ];

  const bgs = [COLORS.GRAY_BG, COLORS.INCOME_BG, COLORS.EXPENSE_BG, COLORS.EXPENSE_BG, COLORS.GRAY_BG];

  items.forEach((item, i) => {
    sheet.getRange(row + i, 1, 1, 2).setValues([[item[0], '']]);
    sheet.getRange(row + i, 1).setBackground(bgs[i]).setFontSize(10).setFontWeight(i === 0 ? 'bold' : 'normal');
    sheet.getRange(row + i, 2).setFormula(item[1]).setNumberFormat(item[2])
      .setBackground(bgs[i]).setHorizontalAlignment('right').setFontSize(10);
    sheet.getRange(row + i, 3, 1, 5).merge().setBackground(bgs[i]);
    sheet.setRowHeight(row + i, 24);
  });

  return row + items.length;
}

function _apartmentSummaryOnDashboard(sheet, row) {
  const items = [
    ['Entrada paga', `=IFERROR('🏠 Apartamento'!B4,0)`, 'R$ #,##0.00', COLORS.EXPENSE_BG],
    ['Total de boletos', `=IFERROR('🏠 Apartamento'!B5,0)`, '#,##0', COLORS.GRAY_BG],
    ['Boletos pagos', `=IFERROR('🏠 Apartamento'!B6,0)`, '#,##0', COLORS.INCOME_BG],
    ['Boletos pendentes', `=IFERROR('🏠 Apartamento'!B7,0)`, '#,##0', COLORS.YELLOW_BG],
    ['Total pago (boletos BRL)', `=IFERROR('🏠 Apartamento'!B8,0)`, 'R$ #,##0.00', COLORS.INCOME_BG],
    ['Total a pagar (BRL)', `=IFERROR('🏠 Apartamento'!B9,0)`, 'R$ #,##0.00', COLORS.EXPENSE_BG]
  ];

  const half = Math.ceil(items.length / 2);
  for (let i = 0; i < half; i++) {
    const item1 = items[i];
    sheet.getRange(row + i, 1).setValue(item1[0]).setBackground(item1[3]).setFontSize(10);
    sheet.getRange(row + i, 2, 1, 2).merge().setFormula(item1[1]).setNumberFormat(item1[2])
      .setBackground(item1[3]).setFontWeight('bold').setHorizontalAlignment('right');
    sheet.setRowHeight(row + i, 24);

    if (i + half < items.length) {
      const item2 = items[i + half];
      sheet.getRange(row + i, 5).setValue(item2[0]).setBackground(item2[3]).setFontSize(10);
      sheet.getRange(row + i, 6, 1, 2).merge().setFormula(item2[1]).setNumberFormat(item2[2])
        .setBackground(item2[3]).setFontWeight('bold').setHorizontalAlignment('right');
    }
  }

  const noteRow = row + half + 1;
  sheet.getRange(noteRow, 1, 1, 7).merge()
    .setValue('👉 Veja detalhes completos na aba 🏠 Apartamento')
    .setFontStyle('italic').setFontColor(COLORS.ACCENT).setFontSize(10);
}
