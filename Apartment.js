// ============================================================
// APARTMENT TRACKING
// ============================================================

const APT = {
  TOTAL_VALUE_ROW:    4,   // B4 — entrada paga
  TOTAL_BOLETOS_ROW:  5,   // B5
  PAID_BOLETOS_ROW:   6,   // B6
  PENDING_BOLETOS_ROW:7,   // B7
  TOTAL_PAID_ROW:     8,   // B8
  TOTAL_PENDING_ROW:  9,   // B9
  BOLETOS_START:      14   // first boleto data row
};

function setupApartmentSheet() {
  const sheet = getOrCreateSheet(SHEETS.APARTMENT);
  sheet.clear();

  sheet.setColumnWidth(1, 200);
  sheet.setColumnWidth(2, 150);
  sheet.setColumnWidth(3, 150);
  sheet.setColumnWidth(4, 110);
  sheet.setColumnWidth(5, 110);
  sheet.setColumnWidth(6, 110);
  sheet.setColumnWidth(7, 200);

  _setHeader(sheet, '🏠 Acompanhamento do Apartamento', 7);

  // ── OVERVIEW ───────────────────────────────────────────────
  sheet.getRange(2, 1, 1, 7).merge()
    .setValue('RESUMO DO APARTAMENTO')
    .setBackground(COLORS.SUBHEADER_BG).setFontColor(COLORS.SUBHEADER_FG)
    .setFontWeight('bold').setHorizontalAlignment('center');

  const summaryData = [
    ['Entrada paga (BRL)', 14700, 'R$ #,##0.00', COLORS.EXPENSE_BG],
    ['Total de boletos', `=COUNTA(C${APT.BOLETOS_START}:C10000)-1`, '#,##0', COLORS.GRAY_BG],
    ['Boletos pagos', `=COUNTIF(E${APT.BOLETOS_START}:E10000,"Pago")`, '#,##0', COLORS.INCOME_BG],
    ['Boletos pendentes', `=COUNTIF(E${APT.BOLETOS_START}:E10000,"Pendente")`, '#,##0', COLORS.YELLOW_BG],
    ['Total pago (boletos BRL)', `=IFERROR(SUMIF(E${APT.BOLETOS_START}:E10000,"Pago",C${APT.BOLETOS_START}:C10000),0)`, 'R$ #,##0.00', COLORS.INCOME_BG],
    ['Total a pagar (BRL)', `=IFERROR(SUMIF(E${APT.BOLETOS_START}:E10000,"Pendente",C${APT.BOLETOS_START}:C10000),0)`, 'R$ #,##0.00', COLORS.EXPENSE_BG]
  ];

  summaryData.forEach((row, i) => {
    const r = 3 + i;
    sheet.getRange(r, 1).setValue(row[0]).setBackground(row[3]).setFontWeight('bold');
    const valCell = sheet.getRange(r, 2);
    if (typeof row[1] === 'string' && row[1].startsWith('=')) {
      valCell.setFormula(row[1]);
    } else {
      valCell.setValue(row[1]);
    }
    valCell.setNumberFormat(row[2]).setBackground(row[3]).setFontWeight('bold').setHorizontalAlignment('right');
    sheet.getRange(r, 3, 1, 5).merge().setBackground(row[3]);
    sheet.setRowHeight(r, 26);
  });

  // ── PROGRESS BAR AREA ──────────────────────────────────────
  sheet.getRange(10, 1, 1, 7).merge()
    .setFormula(`="Progresso: "&TEXT(IFERROR(COUNTIF(E${APT.BOLETOS_START}:E10000,"Pago")/COUNTA(C${APT.BOLETOS_START}:C10000),0),"0%")&" dos boletos pagos"`)
    .setBackground(COLORS.YELLOW_BG).setFontWeight('bold')
    .setHorizontalAlignment('center').setFontSize(11);
  sheet.setRowHeight(10, 30);

  // ── NOTES ──────────────────────────────────────────────────
  sheet.getRange(11, 1, 1, 7).merge()
    .setValue('Notas / observações sobre o apartamento:')
    .setBackground(COLORS.GRAY_BG).setFontStyle('italic');
  sheet.getRange(12, 1, 1, 7).merge().setBorder(true,true,true,true,false,false,'#CCCCCC', SpreadsheetApp.BorderStyle.DASHED);
  sheet.setRowHeight(12, 50);

  // ── BOLETOS TABLE ──────────────────────────────────────────
  sheet.getRange(APT.BOLETOS_START - 1, 1, 1, 7).merge()
    .setValue('📋 BOLETOS')
    .setBackground(COLORS.SUBHEADER_BG).setFontColor(COLORS.SUBHEADER_FG)
    .setFontWeight('bold').setHorizontalAlignment('center');

  const boletoHeaders = ['Nº','Descrição','Valor (BRL)','Vencimento','Status','Data de Pagamento','Observações'];
  sheet.getRange(APT.BOLETOS_START, 1, 1, 7)
    .setValues([boletoHeaders])
    .setBackground('#333333').setFontColor('#FFFFFF')
    .setFontWeight('bold').setHorizontalAlignment('center');
  sheet.setRowHeight(APT.BOLETOS_START, 26);

  // Status validation
  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Pendente', 'Pago', 'Vencido', 'Cancelado'], true)
    .setAllowInvalid(false).build();
  sheet.getRange(APT.BOLETOS_START + 1, 5, 200, 1).setDataValidation(statusRule);
  sheet.getRange(APT.BOLETOS_START + 1, 3, 200, 1).setNumberFormat('R$ #,##0.00');
  sheet.getRange(APT.BOLETOS_START + 1, 4, 200, 1).setNumberFormat('dd/MM/yyyy');
  sheet.getRange(APT.BOLETOS_START + 1, 6, 200, 1).setNumberFormat('dd/MM/yyyy');

  // Conditional formatting for boleto rows
  const boletoRange = sheet.getRange(`A${APT.BOLETOS_START+1}:G1000`);
  const cfRules = [
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(`=$E${APT.BOLETOS_START+1}="Pago"`)
      .setBackground(COLORS.INCOME_BG).setRanges([boletoRange]).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(`=$E${APT.BOLETOS_START+1}="Vencido"`)
      .setBackground('#FFB3B3').setRanges([boletoRange]).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(`=$E${APT.BOLETOS_START+1}="Pendente"`)
      .setBackground(COLORS.YELLOW_BG).setRanges([boletoRange]).build()
  ];
  sheet.setConditionalFormatRules(cfRules);

  // Add sample boleto data
  const sampleBoletos = [
    [1, 'Boleto entrada parcela 1', 2450, new Date(2024, 0, 15), 'Pago', new Date(2024, 0, 14), ''],
    [2, 'Boleto mensal jan/2024', 1200, new Date(2024, 1, 10), 'Pago', new Date(2024, 1, 9), ''],
    [3, 'Boleto mensal fev/2024', 1200, new Date(2024, 2, 10), 'Pago', new Date(2024, 2, 10), ''],
    [4, 'Boleto mensal mar/2024', 1200, new Date(2024, 3, 10), 'Pendente', '', 'Edite conforme necessário'],
    [5, 'Boleto mensal abr/2024', 1200, new Date(2024, 4, 10), 'Pendente', '', '']
  ];

  sampleBoletos.forEach((b, i) => {
    const r = APT.BOLETOS_START + 1 + i;
    sheet.getRange(r, 1, 1, 7).setValues([b]);
    sheet.getRange(r, 3).setNumberFormat('R$ #,##0.00');
    sheet.getRange(r, 4).setNumberFormat('dd/MM/yyyy');
    if (b[5]) sheet.getRange(r, 6).setNumberFormat('dd/MM/yyyy');
    sheet.setRowHeight(r, 22);
  });

  _freezeAndFormat(sheet, 2, 0);
}

// ─── ADD BOLETO DIALOG ───────────────────────────────────────
function showAddBoletoDialog() {
  const html = HtmlService.createHtmlOutputFromFile('AddBoletoDialog')
    .setWidth(420).setHeight(380);
  SpreadsheetApp.getUi().showModalDialog(html, '🏠 Adicionar Boleto do Apartamento');
}

function addBoleto(data) {
  const sheet = getSheet(SHEETS.APARTMENT);
  const lastRow = Math.max(
    sheet.getLastRow(),
    APT.BOLETOS_START
  );

  // Find next boleto number
  const boletoCount = lastRow - APT.BOLETOS_START;
  const nextNum = boletoCount <= 0 ? 1 : (sheet.getRange(lastRow, 1).getValue() || boletoCount) + 1;

  const row = lastRow + 1;
  const venc = data.vencimento ? new Date(data.vencimento) : '';

  sheet.getRange(row, 1, 1, 7).setValues([[
    nextNum,
    data.descricao || '',
    parseFloat(data.valor) || 0,
    venc,
    data.status || 'Pendente',
    '',
    data.obs || ''
  ]]);

  sheet.getRange(row, 3).setNumberFormat('R$ #,##0.00');
  sheet.getRange(row, 4).setNumberFormat('dd/MM/yyyy');
  sheet.setRowHeight(row, 22);

  return { success: true, message: `Boleto #${nextNum} adicionado com sucesso!` };
}

function markBoletoPaid(boletoNum) {
  const sheet = getSheet(SHEETS.APARTMENT);
  const data = sheet.getRange(APT.BOLETOS_START, 1, sheet.getLastRow() - APT.BOLETOS_START + 1, 7).getValues();

  for (let i = 0; i < data.length; i++) {
    if (data[i][0] == boletoNum) {
      const row = APT.BOLETOS_START + i;
      sheet.getRange(row, 5).setValue('Pago');
      sheet.getRange(row, 6).setValue(new Date()).setNumberFormat('dd/MM/yyyy');
      return { success: true };
    }
  }
  return { success: false, message: 'Boleto não encontrado' };
}
