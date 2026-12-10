function configurarPlanilha() {
  const ss = getFinanceSpreadsheet_();
  ss.setSpreadsheetTimeZone(FINANCE_AI.TIMEZONE);

  const tx = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.TRANSACTIONS);
  const accounts = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.ACCOUNTS);
  const cards = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.CARDS);
  const categories = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.CATEGORIES);
  const balances = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.BALANCES);
  const invoices = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.INVOICES);
  const cardPayments = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.CARD_PAYMENTS);
  const transfers = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.TRANSFERS);
  const budgets = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.BUDGETS);
  const budgetSummary = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.BUDGET_SUMMARY);
  const recurrences = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.RECURRENCES);
  const categoryRules = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.CATEGORY_RULES);
  const subscriptions = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.SUBSCRIPTIONS);
  const subscriptionSummary = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.SUBSCRIPTION_SUMMARY);
  const goals = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.GOALS);
  const goalContributions = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.GOAL_CONTRIBUTIONS);
  const goalSummary = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.GOAL_SUMMARY);
  const analytics = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.ANALYTICS);
  const patterns = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.PATTERNS);
  const insights = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.INSIGHTS);
  const alerts = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.ALERTS);
  const alertHistory = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.ALERT_HISTORY);
  const forecasts = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.FORECASTS);
  const reports = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.REPORTS);
  const conversations = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.AI_CONVERSATIONS);
  const dashboard = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.DASHBOARD);
  const audit = getOrCreateSheet_(ss, FINANCE_AI.SHEETS.AUDIT);

  configurarTransacoes_(tx);
  configurarContas_(accounts);
  configurarCartoes_(cards);
  configurarCategorias_(categories);
  configurarSaldos_(balances);
  configurarFaturas_(invoices);
  configurarPagamentosFatura_(cardPayments);
  configurarTransferencias_(transfers);
  configurarOrcamentos_(budgets);
  configurarResumoOrcamentos_(budgetSummary);
  configurarRecorrencias_(recurrences);
  configurarRegrasCategorias_(categoryRules);
  configurarAssinaturas_(subscriptions);
  configurarResumoAssinaturas_(subscriptionSummary);
  configurarMetas_(goals);
  configurarAportesMetas_(goalContributions);
  configurarResumoMetas_(goalSummary);
  configurarAnalises_(analytics);
  configurarPadroes_(patterns);
  configurarInsights_(insights);
  configurarAlertas_(alerts);
  configurarHistoricoAlertas_(alertHistory);
  configurarPrevisoes_(forecasts);
  configurarRelatorios_(reports);
  configurarConversasIA_(conversations);
  configurarAuditoria_(audit);

  configurarDashboard_(dashboard);

  cadastrarAssinaturasIniciais_(subscriptions);
  sincronizarAssinaturasRecorrencias_();
  atualizarResumoFinanceiro_();

  SpreadsheetApp.getUi().alert(
    'Finance AI Lite',
    'Etapa 4 pronta: camada conversacional, relatorios inteligentes e ponte com NotebookLM ativadas.',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

function configurarTransacoes_(sheet) {
  const headers = [
    'ID',
    'Data',
    'Tipo',
    'Descricao',
    'Categoria',
    'Valor',
    'Conta',
    'Meio de pagamento',
    'Cartao',
    'Parcelas',
    'Observacao',
    'Texto original',
    'Registrado em',
    'Parcela atual',
    'Grupo parcelamento',
    'Data da compra',
    'Favorecido'
  ];

  // Reaplica os cabeçalhos para também migrar planilhas já existentes.
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

  formatHeader_(sheet.getRange(1, 1, 1, headers.length));
  sheet.setFrozenRows(1);

  sheet.getRange('B:B').setNumberFormat('dd/MM/yyyy');
  sheet.getRange('F:F').setNumberFormat('R$ #,##0.00');
  sheet.getRange('M:M').setNumberFormat('dd/MM/yyyy HH:mm');
  sheet.getRange('P:P').setNumberFormat('dd/MM/yyyy');

  const widths = [
    150, 95, 110, 180, 150, 100, 130, 150,
    130, 75, 220, 320, 145, 90, 180, 105, 200
  ];

  widths.forEach((width, index) => {
    sheet.setColumnWidth(index + 1, width);
  });
}

function configurarContas_(sheet) {
  const headers = [
    'Conta',
    'Tipo',
    'Instituicao',
    'Ativa',
    'Saldo inicial',
    'Data saldo inicial'
  ];

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

  if (sheet.getLastRow() === 1) {
    sheet.getRange(2, 1, 1, headers.length).setValues([
      [
        'Santander',
        'Conta corrente',
        'Santander',
        'Sim',
        0,
        ''
      ]
    ]);
  }

  formatHeader_(sheet.getRange(1, 1, 1, headers.length));
  sheet.setFrozenRows(1);

  sheet.getRange('E:E').setNumberFormat('R$ #,##0.00');
  sheet.getRange('F:F').setNumberFormat('dd/MM/yyyy');

  sheet.setColumnWidth(1, 150);
  sheet.setColumnWidth(2, 150);
  sheet.setColumnWidth(3, 150);
  sheet.setColumnWidth(4, 80);
  sheet.setColumnWidth(5, 120);
  sheet.setColumnWidth(6, 130);
}

function configurarCartoes_(sheet) {
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, 7).setValues([
      [
        'Cartao',
        'Instituicao',
        'Conta vinculada',
        'Limite',
        'Dia fechamento',
        'Dia vencimento',
        'Ativo'
      ]
    ]);
  }

  formatHeader_(sheet.getRange(1, 1, 1, 7));
  sheet.setFrozenRows(1);
  sheet.getRange('D:D').setNumberFormat('R$ #,##0.00');

  sheet.setColumnWidth(1, 150);
  sheet.setColumnWidth(2, 150);
  sheet.setColumnWidth(3, 160);
  sheet.setColumnWidth(4, 120);
  sheet.setColumnWidth(5, 110);
  sheet.setColumnWidth(6, 110);
  sheet.setColumnWidth(7, 80);
}

function configurarCategorias_(sheet) {
  if (sheet.getLastRow() === 0) {
    const rows = [
      ['Tipo', 'Categoria', 'Ativa', 'Palavras-chave'],
      ['Receita', 'Salario', 'Sim', 'salario, pagamento, holerite'],
      ['Receita', 'Freelance', 'Sim', 'freela, freelance, cache'],
      ['Receita', 'Reembolso', 'Sim', 'reembolso, devolucao, estorno'],
      ['Receita', 'Rendimentos', 'Sim', 'rendimento, dividendo, jcp, cdb, tesouro, selic, fii, poupanca'],
      ['Receita', 'Vendas', 'Sim', 'venda, vendi, desapego, olx, mercado livre, enjoei'],
      ['Receita', 'Outras receitas', 'Sim', ''],
      ['Despesa', 'Mercado', 'Sim', 'mercado, supermercado, hipermercado, hortifruti, acougue, padaria, atacadao, assai, carrefour, pao de acucar'],
      ['Despesa', 'Restaurantes e delivery', 'Sim', 'restaurante, lanche, lanchonete, ifood, rappi, 99food, hamburguer, pizza, cafe, cafeteria, almoco, jantar'],
      ['Despesa', 'Alimentacao', 'Sim', 'alimentacao, marmita, refeicao, feira'],
      ['Despesa', 'Transporte', 'Sim', 'uber, 99app, 99 pop, corrida 99, onibus, trem, metro, gasolina, estacionamento, pedagio, ipva, mecanico'],
      ['Despesa', 'Moradia', 'Sim', 'aluguel, condominio, iptu'],
      ['Despesa', 'Contas da casa', 'Sim', 'internet, luz, energia, agua, gas, telefone, celular'],
      ['Despesa', 'Saude', 'Sim', 'farmacia, drogaria, medico, consulta, exame, dentista, psicologo, terapia'],
      ['Despesa', 'Lazer', 'Sim', 'cinema, bar, festa, show, ingresso, teatro, parque'],
      ['Despesa', 'Vestuario e cuidados', 'Sim', 'roupa, tenis, calcado, camiseta, calca, barbearia, cabeleireiro, salao, cosmetico, perfume'],
      ['Despesa', 'Compras', 'Sim', 'eletronico, eletrodomestico, movel, acessorio, amazon, shopee'],
      ['Despesa', 'Educacao', 'Sim', 'faculdade, uninter, curso, livro, mensalidade escolar'],
      ['Despesa', 'Assinaturas', 'Sim', 'assinatura, plano, mensalidade, streaming, spotify, netflix, prime, youtube, icloud, google one'],
      ['Despesa', 'Pets', 'Sim', 'pet, petshop, racao, veterinario, banho e tosa, cobasi, petz'],
      ['Despesa', 'Presentes e doacoes', 'Sim', 'presente, aniversario, doacao, mimo, floricultura'],
      ['Despesa', 'Viagens', 'Sim', 'viagem, hotel, pousada, airbnb, passagem, hospedagem, booking'],
      ['Despesa', 'Investimentos e reserva', 'Sim', 'investimento, aporte, corretora, tesouro direto, cdb, acoes, fii, cripto, reserva'],
      ['Despesa', 'Impostos e tarifas', 'Sim', 'tarifa, imposto, taxa, iof, anuidade, multa'],
      ['Despesa', 'Música', 'Sim', 'gravadora, subliminal senses, distribuidora musical, distribuicao musical, masterizacao'],
      ['Despesa', 'Outros', 'Sim', ''],
      ['Transferencia', 'Transferencia entre contas', 'Sim', 'transferi, transferencia']
    ];

    sheet.getRange(1, 1, rows.length, 4).setValues(rows);
  }

  formatHeader_(sheet.getRange(1, 1, 1, 4));
  sheet.setFrozenRows(1);
  sheet.setColumnWidth(1, 120);
  sheet.setColumnWidth(2, 180);
  sheet.setColumnWidth(3, 90);
  sheet.setColumnWidth(4, 330);
}

function configurarSaldos_(sheet) {
  sheet.clear();

  const headers = [
    'Conta',
    'Saldo inicial',
    'Receitas',
    'Despesas imediatas',
    'Pagamentos de fatura',
    'Transferencias recebidas',
    'Transferencias enviadas',
    'Saldo calculado',
    'Data de referencia'
  ];

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  formatHeader_(sheet.getRange(1, 1, 1, headers.length));
  sheet.setFrozenRows(1);

  sheet.getRange('B:H').setNumberFormat('R$ #,##0.00');
  sheet.getRange('I:I').setNumberFormat('dd/MM/yyyy');

  sheet.setColumnWidth(1, 160);
  sheet.setColumnWidth(2, 120);
  sheet.setColumnWidth(3, 120);
  sheet.setColumnWidth(4, 140);
  sheet.setColumnWidth(5, 150);
  sheet.setColumnWidth(6, 165);
  sheet.setColumnWidth(7, 155);
  sheet.setColumnWidth(8, 130);
  sheet.setColumnWidth(9, 130);
}

function configurarFaturas_(sheet) {
  sheet.clear();

  const headers = [
    'Cartao',
    'Competencia',
    'Vencimento',
    'Valor previsto',
    'Valor pago',
    'Saldo fatura',
    'Status',
    'Lancamentos',
    'Ultimo pagamento'
  ];

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  formatHeader_(sheet.getRange(1, 1, 1, headers.length));
  sheet.setFrozenRows(1);

  sheet.getRange('B:B').setNumberFormat('@');
  sheet.getRange('C:C').setNumberFormat('dd/MM/yyyy');
  sheet.getRange('D:F').setNumberFormat('R$ #,##0.00');
  sheet.getRange('I:I').setNumberFormat('dd/MM/yyyy');

  sheet.setColumnWidth(1, 160);
  sheet.setColumnWidth(2, 110);
  sheet.setColumnWidth(3, 120);
  sheet.setColumnWidth(4, 130);
  sheet.setColumnWidth(5, 120);
  sheet.setColumnWidth(6, 120);
  sheet.setColumnWidth(7, 100);
  sheet.setColumnWidth(8, 100);
  sheet.setColumnWidth(9, 130);
}

function configurarPagamentosFatura_(sheet) {
  const headers = [
    'ID',
    'Data pagamento',
    'Cartao',
    'Conta',
    'Competencia',
    'Valor pago',
    'Texto original',
    'Registrado em'
  ];

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  } else {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  }

  formatHeader_(sheet.getRange(1, 1, 1, headers.length));
  sheet.setFrozenRows(1);

  sheet.getRange('B:B').setNumberFormat('dd/MM/yyyy');
  sheet.getRange('F:F').setNumberFormat('R$ #,##0.00');
  sheet.getRange('H:H').setNumberFormat('dd/MM/yyyy HH:mm');

  sheet.setColumnWidth(1, 150);
  sheet.setColumnWidth(2, 120);
  sheet.setColumnWidth(3, 160);
  sheet.setColumnWidth(4, 150);
  sheet.setColumnWidth(5, 110);
  sheet.setColumnWidth(6, 120);
  sheet.setColumnWidth(7, 320);
  sheet.setColumnWidth(8, 145);
}

function configurarTransferencias_(sheet) {
  const headers = [
    'ID',
    'Data',
    'Conta origem',
    'Conta destino',
    'Valor',
    'Observacao',
    'Texto original',
    'Registrado em'
  ];

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

  formatHeader_(sheet.getRange(1, 1, 1, headers.length));
  sheet.setFrozenRows(1);

  sheet.getRange('B:B').setNumberFormat('dd/MM/yyyy');
  sheet.getRange('E:E').setNumberFormat('R$ #,##0.00');
  sheet.getRange('H:H').setNumberFormat('dd/MM/yyyy HH:mm');

  sheet.setColumnWidth(1, 150);
  sheet.setColumnWidth(2, 110);
  sheet.setColumnWidth(3, 150);
  sheet.setColumnWidth(4, 150);
  sheet.setColumnWidth(5, 120);
  sheet.setColumnWidth(6, 220);
  sheet.setColumnWidth(7, 320);
  sheet.setColumnWidth(8, 145);
}

function configurarOrcamentos_(sheet) {
  const headers = [
    'Categoria',
    'Limite mensal',
    'Ativo'
  ];

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  formatHeader_(sheet.getRange(1, 1, 1, headers.length));
  sheet.setFrozenRows(1);

  sheet.getRange('B:B').setNumberFormat('R$ #,##0.00');

  sheet.setColumnWidth(1, 190);
  sheet.setColumnWidth(2, 130);
  sheet.setColumnWidth(3, 80);

  sincronizarCategoriasOrcamento_(sheet);
}

function sincronizarCategoriasOrcamento_(sheet) {
  const ss = getFinanceSpreadsheet_();

  const categoriesSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.CATEGORIES
    );

  if (
    !categoriesSheet ||
    categoriesSheet.getLastRow() < 2
  ) {
    return;
  }

  const categoryRows =
    categoriesSheet
      .getRange(
        2,
        1,
        categoriesSheet.getLastRow() - 1,
        4
      )
      .getValues();

  const expenseCategories =
    categoryRows
      .filter(row => {
        return (
          String(row[0] || '') === 'Despesa' &&
          normalizarTexto_(row[2]) !== 'nao'
        );
      })
      .map(row => String(row[1] || '').trim())
      .filter(Boolean);

  const existing = {};

  if (sheet.getLastRow() >= 2) {
    const values =
      sheet
        .getRange(
          2,
          1,
          sheet.getLastRow() - 1,
          3
        )
        .getValues();

    values.forEach(row => {
      const key =
        normalizarTexto_(row[0]);

      if (key) {
        existing[key] = {
          categoria: String(row[0] || ''),
          limite: Number(row[1] || 0),
          ativo:
            String(row[2] || '').trim() || 'Sim'
        };
      }
    });
  }

  const rows =
    expenseCategories.map(categoria => {
      const key =
        normalizarTexto_(categoria);

      if (existing[key]) {
        return [
          categoria,
          existing[key].limite,
          existing[key].ativo
        ];
      }

      return [
        categoria,
        0,
        'Sim'
      ];
    });

  if (sheet.getLastRow() >= 2) {
    sheet
      .getRange(
        2,
        1,
        sheet.getLastRow() - 1,
        3
      )
      .clearContent();
  }

  if (rows.length) {
    sheet
      .getRange(
        2,
        1,
        rows.length,
        3
      )
      .setValues(rows);
  }
}


function obterSeparadorFormula_() {
  const locale =
    String(
      getFinanceSpreadsheet_()
        .getSpreadsheetLocale() || ''
    )
      .trim()
      .toLowerCase();

  // No Finance AI a localidade de producao e pt-BR.
  // Google Sheets usa ";" como separador de argumentos nesse locale.
  if (
    locale === 'pt_br' ||
    locale === 'pt-br' ||
    locale === 'pt' ||
    locale.startsWith('pt_') ||
    locale.startsWith('pt-')
  ) {
    return ';';
  }

  return ',';
}

function formulaInicioMesAtual_() {
  const s =
    obterSeparadorFormula_();

  return (
    '=DATE(YEAR(TODAY())' +
    s +
    'MONTH(TODAY())' +
    s +
    '1)'
  );
}

function formulaDashboardMovimentoMes_(
  tipo,
  categoriaCell
) {
  const s =
    obterSeparadorFormula_();

  let formula =
    '=SUMIFS(' +
    'Transacoes!F:F' + s +
    'Transacoes!C:C' + s +
    '"' + tipo + '"' + s;

  if (categoriaCell) {
    formula +=
      'Transacoes!E:E' + s +
      categoriaCell + s;
  }

  formula +=
    'Transacoes!B:B' + s +
    '">="&B3' + s +
    'Transacoes!B:B' + s +
    '"<"&DATE(YEAR(B3)' +
    s +
    'MONTH(B3)+1' +
    s +
    '1))';

  return formula;
}

function formulaCountIf_(rangeA1, criterio) {
  const s =
    obterSeparadorFormula_();

  return (
    '=COUNTIF(' +
    rangeA1 +
    s +
    '"' +
    criterio +
    '")'
  );
}

function aplicarFormulasDashboardLocalidade_(sheet) {
  if (!sheet) {
    return false;
  }

  const titulo =
    String(
      sheet
        .getRange('A1')
        .getDisplayValue() || ''
    );

  // O Dashboard v2 é calculado deterministicamente pelo Apps Script.
  // Não reintroduzir fórmulas legadas nem sobrescrever o mês escolhido.
  if (
    normalizarTexto_(
      titulo
    ).includes(
      'dashboard v2'
    )
  ) {
    return true;
  }

  sheet
    .getRange('B3')
    .setFormula(
      formulaInicioMesAtual_()
    )
    .setNumberFormat(
      'mmmm/yyyy'
    );

  sheet
    .getRange('B6')
    .setFormula(
      formulaDashboardMovimentoMes_(
        'Receita',
        ''
      )
    );

  sheet
    .getRange('B7')
    .setFormula(
      formulaDashboardMovimentoMes_(
        'Despesa',
        ''
      )
    );

  sheet
    .getRange('B8')
    .setFormula(
      '=B6-B7'
    );

  sheet
    .getRange('E9')
    .setFormula(
      formulaCountIf_(
        'ResumoOrcamentos!F6:F',
        'Acima do limite'
      )
    );

  for (
    let row = 12;
    row <= 21;
    row++
  ) {
    sheet
      .getRange(
        row,
        2
      )
      .setFormula(
        formulaDashboardMovimentoMes_(
          'Despesa',
          'A' + row
        )
      );
  }

  return true;
}

function corrigirFormulasLocalidade_() {
  const ss =
    getFinanceSpreadsheet_();

  const locale =
    String(
      ss.getSpreadsheetLocale() ||
      ''
    );

  const dashboard =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.DASHBOARD
    );

  const budgetSummary =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.BUDGET_SUMMARY
    );

  const analytics =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.ANALYTICS
    );

  let corrigidas = 0;

  if (dashboard) {
    aplicarFormulasDashboardLocalidade_(
      dashboard
    );
    corrigidas++;
  }

  if (budgetSummary) {
    budgetSummary
      .getRange('B3')
      .setFormula(
        formulaInicioMesAtual_()
      )
      .setNumberFormat(
        'mmmm/yyyy'
      );
    corrigidas++;
  }

  if (analytics) {
    analytics
      .getRange('B3')
      .setFormula(
        formulaInicioMesAtual_()
      )
      .setNumberFormat(
        'mmmm/yyyy'
      );
    corrigidas++;
  }

  SpreadsheetApp.flush();

  return {
    ok: true,
    locale: locale,
    separador:
      obterSeparadorFormula_(),
    abasCorrigidas:
      corrigidas
  };
}

function corrigirFormulasLocalidade() {
  const resultado =
    corrigirFormulasLocalidade_();

  SpreadsheetApp
    .getUi()
    .alert(
      'Finance AI Lite v1.2',
      'Formulas corrigidas para a localidade ' +
        resultado.locale +
        '. Separador usado: ' +
        resultado.separador +
        '. Abas ajustadas: ' +
        resultado.abasCorrigidas +
        '.',
      SpreadsheetApp
        .getUi()
        .ButtonSet
        .OK
    );

  return resultado;
}

function configurarResumoOrcamentos_(sheet) {
  sheet.clear();

  sheet.getRange('A1:G1').merge();
  sheet.getRange('A1').setValue('Finance AI Lite - Acompanhamento de Orcamentos');
  sheet.getRange('A1:G1')
    .setBackground('#D9EAF7')
    .setFontColor('#17365D')
    .setFontWeight('bold')
    .setFontSize(14);

  sheet.getRange('A3:B3').setValues([
    ['Mes de referencia', new Date()]
  ]);

  sheet
    .getRange('B3')
    .setFormula(
      formulaInicioMesAtual_()
    );

  sheet
    .getRange('B3')
    .setNumberFormat('mmmm/yyyy');

  const headers = [
    'Categoria',
    'Orcamento',
    'Gasto',
    'Restante',
    'Uso',
    'Status'
  ];

  sheet
    .getRange(5, 1, 1, headers.length)
    .setValues([headers]);

  formatHeader_(
    sheet.getRange(
      5,
      1,
      1,
      headers.length
    )
  );

  sheet.setFrozenRows(5);

  sheet.getRange('B:D').setNumberFormat('R$ #,##0.00');
  sheet.getRange('E:E').setNumberFormat('0.0%');

  sheet.setColumnWidth(1, 190);
  sheet.setColumnWidth(2, 120);
  sheet.setColumnWidth(3, 120);
  sheet.setColumnWidth(4, 120);
  sheet.setColumnWidth(5, 90);
  sheet.setColumnWidth(6, 110);
}

function configurarRecorrencias_(sheet) {
  const headers = [
    'ID',
    'Descricao',
    'Tipo',
    'Categoria',
    'Valor',
    'Conta',
    'Meio de pagamento',
    'Cartao',
    'Dia do mes',
    'Inicio',
    'Fim',
    'Ativa',
    'Ultima geracao',
    'Texto original',
    'Criado em'
  ];

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

  formatHeader_(sheet.getRange(1, 1, 1, headers.length));
  sheet.setFrozenRows(1);

  sheet.getRange('E:E').setNumberFormat('R$ #,##0.00');
  sheet.getRange('J:K').setNumberFormat('dd/MM/yyyy');
  sheet.getRange('M:M').setNumberFormat('dd/MM/yyyy');
  sheet.getRange('O:O').setNumberFormat('dd/MM/yyyy HH:mm');

  const widths = [
    150, 180, 110, 160, 110,
    140, 150, 140, 90, 110,
    110, 80, 120, 320, 145
  ];

  widths.forEach((width, index) => {
    sheet.setColumnWidth(index + 1, width);
  });
}

function configurarRegrasCategorias_(sheet) {
  const headers = [
    'Prioridade',
    'Texto contem',
    'Categoria',
    'Ativa'
  ];

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

  // Se ainda nao houver regras, cria alguns exemplos iniciais.
  if (sheet.getLastRow() === 1) {
    const exemplos = [
      [100, 'uber', 'Transporte', 'Sim'],
      [100, '99app', 'Transporte', 'Sim'],
      [100, '99 pop', 'Transporte', 'Sim'],
      [100, 'ifood', 'Restaurantes e delivery', 'Sim'],
      [100, 'rappi', 'Restaurantes e delivery', 'Sim'],
      [100, 'carrefour', 'Mercado', 'Sim'],
      [100, 'assai', 'Mercado', 'Sim'],
      [100, 'atacadao', 'Mercado', 'Sim'],
      [100, 'spotify', 'Assinaturas', 'Sim'],
      [100, 'netflix', 'Assinaturas', 'Sim'],
      [100, 'youtube premium', 'Assinaturas', 'Sim'],
      [95, 'petz', 'Pets', 'Sim'],
      [95, 'cobasi', 'Pets', 'Sim'],
      [95, 'airbnb', 'Viagens', 'Sim'],
      [90, 'gravadora', 'Música', 'Sim'],
      [90, 'subliminal senses', 'Música', 'Sim'],
      [90, 'distribuidora musical', 'Música', 'Sim'],
      [90, 'distribuicao musical', 'Música', 'Sim'],
      [90, 'masterizacao', 'Música', 'Sim']
    ];

    sheet
      .getRange(
        2,
        1,
        exemplos.length,
        exemplos[0].length
      )
      .setValues(exemplos);
  }

  formatHeader_(sheet.getRange(1, 1, 1, headers.length));
  sheet.setFrozenRows(1);

  sheet.setColumnWidth(1, 100);
  sheet.setColumnWidth(2, 220);
  sheet.setColumnWidth(3, 180);
  sheet.setColumnWidth(4, 80);
}

function configurarAssinaturas_(sheet) {
  const headers = [
    'ID',
    'Servico',
    'Plano',
    'Categoria',
    'Valor',
    'Frequencia',
    'Dia cobranca',
    'Meio pagamento',
    'Cartao',
    'Status',
    'Inicio',
    'Proxima cobranca',
    'Recorrencia ID',
    'Observacao',
    'Criado em'
  ];

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

  formatHeader_(sheet.getRange(1, 1, 1, headers.length));
  sheet.setFrozenRows(1);

  sheet.getRange('E:E').setNumberFormat('R$ #,##0.00');
  sheet.getRange('K:L').setNumberFormat('dd/MM/yyyy');
  sheet.getRange('O:O').setNumberFormat('dd/MM/yyyy HH:mm');

  const widths = [
    150, 190, 150, 170, 110,
    110, 100, 145, 145, 100,
    110, 125, 180, 230, 145
  ];

  widths.forEach((width, index) => {
    sheet.setColumnWidth(index + 1, width);
  });
}

function configurarResumoAssinaturas_(sheet) {
  sheet.clear();

  sheet.getRange('A1:G1').merge();
  sheet.getRange('A1').setValue(
    'Finance AI Lite - Resumo de Assinaturas'
  );

  sheet.getRange('A1:G1')
    .setBackground('#D9EAF7')
    .setFontColor('#17365D')
    .setFontWeight('bold')
    .setFontSize(14);

  sheet.getRange('A3:B7').setValues([
    ['Indicador', 'Valor'],
    ['Assinaturas ativas', 0],
    ['Custo mensal equivalente', 0],
    ['Custo anual projetado', 0],
    ['Cobrancas nos proximos 7 dias', 0]
  ]);

  formatHeader_(sheet.getRange('A3:B3'));

  sheet.getRange('B5:B7').setNumberFormat('R$ #,##0.00');

  sheet.getRange('D3:E5').setValues([
    ['Proxima cobranca', 'Valor'],
    ['Servico', ''],
    ['Data', '']
  ]);

  formatHeader_(sheet.getRange('D3:E3'));
  sheet.getRange('E5').setNumberFormat('dd/MM/yyyy');

  const headers = [
    'Servico',
    'Categoria',
    'Valor',
    'Frequencia',
    'Equiv. mensal',
    'Projecao anual',
    'Proxima cobranca'
  ];

  sheet
    .getRange(10, 1, 1, headers.length)
    .setValues([headers]);

  formatHeader_(
    sheet.getRange(
      10,
      1,
      1,
      headers.length
    )
  );

  sheet.setFrozenRows(10);

  sheet.getRange('C:C').setNumberFormat('R$ #,##0.00');
  sheet.getRange('E:F').setNumberFormat('R$ #,##0.00');
  sheet.getRange('G:G').setNumberFormat('dd/MM/yyyy');

  const widths = [
    190, 170, 110, 110, 125, 125, 130
  ];

  widths.forEach((width, index) => {
    sheet.setColumnWidth(index + 1, width);
  });
}

function cadastrarAssinaturasIniciais_(sheet) {
  const hoje = new Date();

  const inicio = new Date(
    hoje.getFullYear(),
    hoje.getMonth(),
    hoje.getDate(),
    12,
    0,
    0
  );

  const padroes = [
    {
      servico: 'Claro Internet Banda Larga',
      plano: '',
      categoria: 'Contas da casa',
      valor: 117.90,
      frequencia: 'Mensal',
      dia: 9,
      meio: 'Credito',
      cartao: 'Carrefour',
      observacao: ''
    },
    {
      servico: 'Amazon Prime',
      plano: '',
      categoria: 'Assinaturas',
      valor: 19.90,
      frequencia: 'Mensal',
      dia: 10,
      meio: 'Credito',
      cartao: 'Carrefour',
      observacao: ''
    },
    {
      servico: 'Smart Fit',
      plano: '',
      categoria: 'Saude',
      valor: 149.90,
      frequencia: 'Mensal',
      dia: 20,
      meio: 'Credito',
      cartao: 'Carrefour',
      observacao: ''
    },
    {
      servico: 'Claro Flex',
      plano: '',
      categoria: 'Contas da casa',
      valor: 69.90,
      frequencia: 'Mensal',
      dia: 4,
      meio: 'Credito',
      cartao: 'Carrefour',
      observacao: ''
    },
    {
      servico: 'SoundCloud',
      plano: '',
      categoria: 'Assinaturas',
      valor: 28.99,
      frequencia: 'Mensal',
      dia: 21,
      meio: 'Credito',
      cartao: 'Carrefour',
      observacao: 'IOF da transacao internacional deve ser lancado separadamente.'
    },
    {
      servico: 'iCloud',
      plano: '',
      categoria: 'Assinaturas',
      valor: 5.90,
      frequencia: 'Mensal',
      dia: 27,
      meio: 'Credito',
      cartao: 'Carrefour',
      observacao: ''
    },
    {
      servico: 'Google One',
      plano: '',
      categoria: 'Assinaturas',
      valor: 9.99,
      frequencia: 'Mensal',
      dia: 19,
      meio: 'Credito',
      cartao: 'Carrefour',
      observacao: ''
    },
    {
      servico: 'Apple Music',
      plano: '',
      categoria: 'Assinaturas',
      valor: 12.90,
      frequencia: 'Mensal',
      dia: 7,
      meio: 'Credito',
      cartao: 'Carrefour',
      observacao: ''
    },
    {
      servico: 'YouTube Premium',
      plano: '',
      categoria: 'Assinaturas',
      valor: 16.90,
      frequencia: 'Mensal',
      dia: 13,
      meio: 'Credito',
      cartao: 'Carrefour',
      observacao: ''
    }
  ];

  const existentes = new Set();

  if (sheet.getLastRow() >= 2) {
    const values =
      sheet
        .getRange(
          2,
          2,
          sheet.getLastRow() - 1,
          1
        )
        .getValues();

    values.forEach(row => {
      const nome =
        normalizarTexto_(row[0]);

      if (nome) {
        existentes.add(nome);
      }
    });
  }

  const rows =
    padroes
      .filter(item =>
        !existentes.has(
          normalizarTexto_(item.servico)
        )
      )
      .map(item => [
        Utilities.getUuid(),
        item.servico,
        item.plano,
        item.categoria,
        item.valor,
        item.frequencia,
        item.dia,
        item.meio,
        item.cartao,
        'Ativa',
        inicio,
        '',
        '',
        item.observacao,
        new Date()
      ]);

  if (!rows.length) {
    return;
  }

  const startRow =
    sheet.getLastRow() + 1;

  sheet
    .getRange(
      startRow,
      1,
      rows.length,
      15
    )
    .setValues(rows);

  sheet
    .getRange(
      startRow,
      5,
      rows.length,
      1
    )
    .setNumberFormat('R$ #,##0.00');

  sheet
    .getRange(
      startRow,
      11,
      rows.length,
      2
    )
    .setNumberFormat('dd/MM/yyyy');

  sheet
    .getRange(
      startRow,
      15,
      rows.length,
      1
    )
    .setNumberFormat('dd/MM/yyyy HH:mm');
}

function configurarMetas_(sheet) {
  const headers = [
    'ID',
    'Meta',
    'Valor alvo',
    'Valor inicial',
    'Data alvo',
    'Prioridade',
    'Status',
    'Conta referencia',
    'Observacao',
    'Criado em'
  ];

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

  formatHeader_(sheet.getRange(1, 1, 1, headers.length));
  sheet.setFrozenRows(1);

  sheet.getRange('C:D').setNumberFormat('R$ #,##0.00');
  sheet.getRange('E:E').setNumberFormat('dd/MM/yyyy');
  sheet.getRange('J:J').setNumberFormat('dd/MM/yyyy HH:mm');

  const widths = [
    150, 220, 125, 125, 115,
    100, 105, 150, 260, 145
  ];

  widths.forEach((width, index) => {
    sheet.setColumnWidth(index + 1, width);
  });
}

function configurarAportesMetas_(sheet) {
  const headers = [
    'ID',
    'Data',
    'Meta ID',
    'Meta',
    'Valor',
    'Conta origem',
    'Observacao',
    'Texto original',
    'Registrado em'
  ];

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

  formatHeader_(sheet.getRange(1, 1, 1, headers.length));
  sheet.setFrozenRows(1);

  sheet.getRange('B:B').setNumberFormat('dd/MM/yyyy');
  sheet.getRange('E:E').setNumberFormat('R$ #,##0.00');
  sheet.getRange('I:I').setNumberFormat('dd/MM/yyyy HH:mm');

  const widths = [
    150, 110, 160, 220, 120,
    150, 250, 320, 145
  ];

  widths.forEach((width, index) => {
    sheet.setColumnWidth(index + 1, width);
  });
}

function configurarResumoMetas_(sheet) {
  sheet.clear();

  sheet.getRange('A1:I1').merge();
  sheet.getRange('A1').setValue(
    'Finance AI Lite - Metas Financeiras'
  );

  sheet.getRange('A1:I1')
    .setBackground('#D9EAF7')
    .setFontColor('#17365D')
    .setFontWeight('bold')
    .setFontSize(14);

  sheet.getRange('A3:B8').setValues([
    ['Indicador', 'Valor'],
    ['Metas ativas', 0],
    ['Valor alvo total', 0],
    ['Valor acumulado', 0],
    ['Valor restante', 0],
    ['Aporte mensal necessario', 0]
  ]);

  formatHeader_(sheet.getRange('A3:B3'));

  sheet.getRange('B5:B8').setNumberFormat('R$ #,##0.00');

  const headers = [
    'Meta',
    'Valor alvo',
    'Acumulado',
    'Restante',
    'Progresso',
    'Data alvo',
    'Dias restantes',
    'Aporte mensal necessario',
    'Situacao'
  ];

  sheet
    .getRange(
      10,
      1,
      1,
      headers.length
    )
    .setValues([headers]);

  formatHeader_(
    sheet.getRange(
      10,
      1,
      1,
      headers.length
    )
  );

  sheet.setFrozenRows(10);

  sheet.getRange('B:D').setNumberFormat('R$ #,##0.00');
  sheet.getRange('E:E').setNumberFormat('0.0%');
  sheet.getRange('F:F').setNumberFormat('dd/MM/yyyy');
  sheet.getRange('H:H').setNumberFormat('R$ #,##0.00');

  const widths = [
    220, 125, 125, 125, 100,
    115, 110, 170, 130
  ];

  widths.forEach((width, index) => {
    sheet.setColumnWidth(index + 1, width);
  });
}

function configurarAnalises_(sheet) {
  sheet.clear();

  sheet
    .getRange(
      1,
      1,
      sheet.getMaxRows(),
      sheet.getMaxColumns()
    )
    .breakApart();

  sheet.getRange('A1:F1').merge();
  sheet.getRange('A1').setValue(
    'Finance AI Lite - Analise Inteligente'
  );

  sheet.getRange('A1:F1')
    .setBackground('#D9EAF7')
    .setFontColor('#17365D')
    .setFontWeight('bold')
    .setFontSize(14);

  sheet.getRange('A3:B3').setValues([
    ['Mes de referencia', new Date()]
  ]);

  sheet
    .getRange('B3')
    .setFormula(
      formulaInicioMesAtual_()
    )
    .setNumberFormat('mmmm/yyyy');

  sheet.getRange('A5:B14').setValues([
    ['Indicador', 'Valor'],
    ['Receitas do mes', 0],
    ['Despesas do mes', 0],
    ['Resultado do mes', 0],
    ['Taxa de poupanca', 0],
    ['Saldo total em contas', 0],
    ['Faturas em aberto', 0],
    ['Assinaturas mensais', 0],
    ['Aporte mensal para metas', 0],
    ['Orcamentos acima do limite', 0]
  ]);

  formatHeader_(sheet.getRange('A5:B5'));

  sheet.getRange('B6:B8').setNumberFormat('R$ #,##0.00');
  sheet.getRange('B9').setNumberFormat('0.0%');
  sheet.getRange('B10:B13').setNumberFormat('R$ #,##0.00');

  sheet.getRange('D5:E11').setValues([
    ['Insight', 'Valor'],
    ['Maior categoria de despesa', ''],
    ['Valor da maior categoria', 0],
    ['Despesas futuras no mes', 0],
    ['Despesas registradas - proximos 30 dias', 0],
    ['Faturas abertas - proximos 30 dias', 0],
    ['Situacao geral', '']
  ]);

  formatHeader_(sheet.getRange('D5:E5'));
  sheet.getRange('E7:E10').setNumberFormat('R$ #,##0.00');

  sheet.getRange('A17:E17').merge();
  sheet.getRange('A17').setValue('Insights automaticos');
  formatHeader_(sheet.getRange('A17:E17'));

  sheet.setColumnWidth(1, 220);
  sheet.setColumnWidth(2, 140);
  sheet.setColumnWidth(4, 280);
  sheet.setColumnWidth(5, 260);
}

function configurarPadroes_(sheet) {
  sheet.clear();

  sheet
    .getRange(
      1,
      1,
      sheet.getMaxRows(),
      sheet.getMaxColumns()
    )
    .breakApart();

  sheet.getRange('A1:M1').merge();
  sheet.getRange('A1').setValue(
    'Finance AI Lite - Padroes e Anomalias'
  );

  sheet.getRange('A1:M1')
    .setBackground('#D9EAF7')
    .setFontColor('#17365D')
    .setFontWeight('bold')
    .setFontSize(14);

  sheet.getRange('A3:B9').setValues([
    ['Indicador', 'Valor'],
    ['Despesa atual ate hoje', 0],
    ['Mes anterior - mesmo periodo', 0],
    ['Variacao mensal comparavel', 0],
    ['Anomalias detectadas', 0],
    ['Orcamentos em ritmo acelerado', 0],
    ['Tendencia da fatura', '']
  ]);

  formatHeader_(sheet.getRange('A3:B3'));

  sheet.getRange('B4:B5').setNumberFormat('R$ #,##0.00');
  sheet.getRange('B6').setNumberFormat('0.0%');

  sheet.getRange('A12:F12').setValues([[
    'Categoria',
    'Atual ate hoje',
    'Anterior ate mesmo dia',
    'Diferenca',
    'Variacao',
    'Sinal'
  ]]);

  formatHeader_(sheet.getRange('A12:F12'));
  sheet.getRange('B:D').setNumberFormat('R$ #,##0.00');
  sheet.getRange('E:E').setNumberFormat('0.0%');

  sheet.getRange('H3:M3').setValues([[
    'Criterio',
    'Data',
    'Descricao',
    'Categoria',
    'Valor',
    'Referencia'
  ]]);

  formatHeader_(sheet.getRange('H3:M3'));
  sheet.getRange('I:I').setNumberFormat('dd/MM/yyyy');
  sheet.getRange('L:M').setNumberFormat('R$ #,##0.00');

  sheet.getRange('H12:M12').setValues([[
    'Orcamento',
    'Limite',
    'Gasto ate hoje',
    'Uso',
    'Ritmo esperado',
    'Status'
  ]]);

  formatHeader_(sheet.getRange('H12:M12'));
  sheet.getRange('I:J').setNumberFormat('R$ #,##0.00');
  sheet.getRange('K:L').setNumberFormat('0.0%');

  sheet.getRange('A30:D30').setValues([[
    'Competencia',
    'Fatura conhecida',
    'Variacao',
    'Observacao'
  ]]);

  formatHeader_(sheet.getRange('A30:D30'));
  sheet.getRange('B:B').setNumberFormat('R$ #,##0.00');
  sheet.getRange('C:C').setNumberFormat('0.0%');

  const widths = {
    1: 190, 2: 135, 3: 150, 4: 130, 5: 100, 6: 145,
    8: 145, 9: 105, 10: 190, 11: 150, 12: 120, 13: 145
  };

  Object.keys(widths).forEach(col => {
    sheet.setColumnWidth(
      Number(col),
      widths[col]
    );
  });
}


// ===================================================================
// FINANCE AI LITE v1.2 - FASE 3.1
// Motor deterministico de Insights
// IA interpreta; codigo financeiro decide.
// ===================================================================

function configurarInsights_(
  sheet
) {
  if (!sheet) {
    return;
  }

  sheet.clear();

  sheet
    .getRange(
      1,
      1,
      sheet.getMaxRows(),
      sheet.getMaxColumns()
    )
    .breakApart();

  sheet
    .getRange(
      'A1:L1'
    )
    .merge()
    .setValue(
      'Finance AI Lite - Insights Deterministicos'
    )
    .setBackground(
      '#0F172A'
    )
    .setFontColor(
      '#FFFFFF'
    )
    .setFontWeight(
      'bold'
    )
    .setFontSize(
      15
    )
    .setHorizontalAlignment(
      'center'
    );

  sheet
    .getRange(
      'A2:L2'
    )
    .merge()
    .setValue(
      'Padroes, anomalias, ritmo de gastos e recomendacoes baseadas apenas nos dados financeiros.'
    )
    .setBackground(
      '#E2E8F0'
    )
    .setFontColor(
      '#475569'
    )
    .setFontStyle(
      'italic'
    )
    .setHorizontalAlignment(
      'center'
    );

  const headers = [
    'ID',
    'Gerado em',
    'Prioridade',
    'Score',
    'Tipo',
    'Titulo',
    'Insight',
    'Evidencia',
    'Recomendacao',
    'Fonte',
    'Referencia',
    'Status'
  ];

  sheet
    .getRange(
      4,
      1,
      1,
      headers.length
    )
    .setValues([
      headers
    ]);

  formatHeader_(
    sheet.getRange(
      4,
      1,
      1,
      headers.length
    )
  );

  sheet.setFrozenRows(
    4
  );

  sheet
    .getRange(
      'B:B'
    )
    .setNumberFormat(
      'dd/MM/yyyy HH:mm'
    );

  sheet
    .getRange(
      'D:D'
    )
    .setNumberFormat(
      '0'
    );

  const widths = [
    150,
    145,
    95,
    70,
    125,
    220,
    360,
    320,
    360,
    140,
    180,
    90
  ];

  widths.forEach(
    (
      width,
      index
    ) => {
      sheet.setColumnWidth(
        index + 1,
        width
      );
    }
  );

  sheet
    .getRange(
      'F:L'
    )
    .setWrap(
      true
    );
}

function normalizarPrioridadeInsightV31_(
  prioridade
) {
  const p =
    normalizarTexto_(
      prioridade
    );

  if (
    p ===
      'alta'
  ) {
    return 'Alta';
  }

  if (
    p ===
      'media'
  ) {
    return 'Media';
  }

  return 'Baixa';
}

function scorePrioridadeInsightV31_(
  prioridade
) {
  const p =
    normalizarPrioridadeInsightV31_(
      prioridade
    );

  if (
    p ===
      'Alta'
  ) {
    return 300;
  }

  if (
    p ===
      'Media'
  ) {
    return 200;
  }

  return 100;
}

function arredondarInsightV31_(
  valor
) {
  return (
    Math.round(
      Number(
        valor || 0
      ) * 100
    ) / 100
  );
}

function formatarDinheiroInsightV31_(
  valor
) {
  return (
    'R$ ' +
    arredondarInsightV31_(
      valor
    )
      .toFixed(
        2
      )
      .replace(
        '.',
        ','
      )
  );
}

function formatarPercentualInsightV31_(
  valor
) {
  if (
    valor === null ||
    valor === undefined ||
    !Number.isFinite(
      Number(
        valor
      )
    )
  ) {
    return 'sem base';
  }

  return (
    (
      Number(
        valor
      ) * 100
    )
      .toFixed(
        1
      )
      .replace(
        '.',
        ','
      ) +
    '%'
  );
}

function hashCurtoInsightV31_(
  texto
) {
  const bytes =
    Utilities.computeDigest(
      Utilities
        .DigestAlgorithm
        .SHA_256,
      String(
        texto || ''
      ),
      Utilities
        .Charset
        .UTF_8
    );

  return bytes
    .slice(
      0,
      8
    )
    .map(byte => {
      const normalized =
        (
          byte +
          256
        ) %
        256;

      return normalized
        .toString(
          16
        )
        .padStart(
          2,
          '0'
        );
    })
    .join('')
    .toUpperCase();
}

function criarIdInsightV31_(
  tipo,
  referencia,
  titulo
) {
  return (
    'INS-' +
    hashCurtoInsightV31_(
      [
        tipo,
        referencia,
        titulo
      ].join(
        '|'
      )
    )
  );
}

function criarInsightV31_(
  data
) {
  const prioridade =
    normalizarPrioridadeInsightV31_(
      data.prioridade
    );

  const scoreBase =
    scorePrioridadeInsightV31_(
      prioridade
    );

  const ajuste =
    Math.max(
      0,
      Math.min(
        99,
        Math.round(
          Number(
            data.ajusteScore ||
            0
          )
        )
      )
    );

  const insight = {
    id:
      '',
    geradoEm:
      new Date(),
    prioridade:
      prioridade,
    score:
      scoreBase +
      ajuste,
    tipo:
      String(
        data.tipo ||
        'Geral'
      ),
    titulo:
      String(
        data.titulo ||
        'Insight financeiro'
      ),
    insight:
      String(
        data.insight ||
        ''
      ),
    evidencia:
      String(
        data.evidencia ||
        ''
      ),
    recomendacao:
      String(
        data.recomendacao ||
        ''
      ),
    fonte:
      String(
        data.fonte ||
        'Finance AI'
      ),
    referencia:
      String(
        data.referencia ||
        ''
      ),
    status:
      'Ativo'
  };

  insight.id =
    criarIdInsightV31_(
      insight.tipo,
      insight.referencia,
      insight.titulo
    );

  return insight;
}

function montarContextoInsightsV31_() {
  const agora =
    new Date();

  const mesAtual =
    new Date(
      agora.getFullYear(),
      agora.getMonth(),
      1,
      12,
      0,
      0
    );

  const padroes =
    calcularPadroesFinanceiros_();

  const metricas =
    metricasDashboardV2_(
      mesAtual,
      {}
    );

  const comparativo =
    comparativoDashboardV22_(
      mesAtual,
      {}
    );

  return {
    agora:
      agora,
    mesReferencia:
      mesAtual,
    padroes:
      padroes,
    metricas:
      metricas,
    comparativo:
      comparativo
  };
}

function gerarInsightsDeterministicosV31_(
  contexto
) {
  const ctx =
    contexto || {};

  const padroes =
    ctx.padroes || {};

  const metricas =
    ctx.metricas || {};

  const comparativo =
    ctx.comparativo || {};

  const insights = [];

  // -------------------------------------------------------
  // 1. Resultado / taxa de poupanca
  // -------------------------------------------------------
  const resultado =
    Number(
      metricas.resultado || 0
    );

  const receitas =
    Number(
      metricas.receitas || 0
    );

  const despesas =
    Number(
      metricas.despesas || 0
    );

  const taxaPoupanca =
    Number(
      metricas.taxaPoupanca || 0
    );

  if (
    receitas > 0 &&
    resultado < 0
  ) {
    const deficit =
      Math.abs(
        resultado
      );

    insights.push(
      criarInsightV31_({
        prioridade:
          'Alta',
        ajusteScore:
          Math.min(
            90,
            deficit /
              Math.max(
                1,
                receitas
              ) *
              100
          ),
        tipo:
          'Resultado',
        titulo:
          'Mes com resultado negativo',
        insight:
          'As despesas registradas superam as receitas da competencia.',
        evidencia:
          'Receitas ' +
          formatarDinheiroInsightV31_(
            receitas
          ) +
          ' • Despesas ' +
          formatarDinheiroInsightV31_(
            despesas
          ) +
          ' • Resultado ' +
          formatarDinheiroInsightV31_(
            resultado
          ),
        recomendacao:
          'Priorize os gastos discricionarios e revise as categorias com maior participacao no mes.',
        fonte:
          'Dashboard',
        referencia:
          'resultado-mensal'
      })
    );
  } else if (
    receitas > 0 &&
    taxaPoupanca >= 0.20
  ) {
    insights.push(
      criarInsightV31_({
        prioridade:
          'Baixa',
        ajusteScore:
          Math.min(
            90,
            taxaPoupanca *
              100
          ),
        tipo:
          'Positivo',
        titulo:
          'Taxa de poupanca saudavel',
        insight:
          'A competencia apresenta margem positiva relevante entre receitas e despesas.',
        evidencia:
          'Taxa de poupanca ' +
          formatarPercentualInsightV31_(
            taxaPoupanca
          ) +
          ' • Resultado ' +
          formatarDinheiroInsightV31_(
            resultado
          ),
        recomendacao:
          'Mantenha o ritmo e avalie direcionar parte do resultado positivo para metas prioritarias.',
        fonte:
          'Dashboard',
        referencia:
          'taxa-poupanca'
      })
    );
  } else if (
    receitas > 0 &&
    taxaPoupanca >= 0 &&
    taxaPoupanca < 0.10
  ) {
    insights.push(
      criarInsightV31_({
        prioridade:
          'Media',
        ajusteScore:
          Math.max(
            0,
            10 -
            taxaPoupanca *
              100
          ),
        tipo:
          'Poupanca',
        titulo:
          'Margem mensal reduzida',
        insight:
          'A diferenca entre receitas e despesas esta positiva, mas com pouca folga.',
        evidencia:
          'Taxa de poupanca ' +
          formatarPercentualInsightV31_(
            taxaPoupanca
          ) +
          ' • Resultado ' +
          formatarDinheiroInsightV31_(
            resultado
          ),
        recomendacao:
          'Busque elevar gradualmente a margem mensal antes de assumir novos compromissos recorrentes.',
        fonte:
          'Dashboard',
        referencia:
          'taxa-poupanca'
      })
    );
  }

  // -------------------------------------------------------
  // 2. Ritmo total de despesas
  // -------------------------------------------------------
  const gastoAtual =
    Number(
      padroes.gastoAtual || 0
    );

  const gastoAnterior =
    Number(
      padroes
        .gastoAnteriorComparavel ||
      0
    );

  const variacaoTotal =
    padroes.variacaoTotal;

  if (
    gastoAnterior > 0 &&
    variacaoTotal !== null &&
    Number(
      variacaoTotal
    ) >= 0.25 &&
    gastoAtual -
      gastoAnterior >= 100
  ) {
    insights.push(
      criarInsightV31_({
        prioridade:
          'Alta',
        ajusteScore:
          Math.min(
            90,
            Number(
              variacaoTotal
            ) * 100
          ),
        tipo:
          'Ritmo',
        titulo:
          'Ritmo de gastos acima do mes anterior',
        insight:
          'O gasto acumulado ate hoje esta significativamente acima do mesmo periodo do mes anterior.',
        evidencia:
          'Atual ' +
          formatarDinheiroInsightV31_(
            gastoAtual
          ) +
          ' • Anterior ' +
          formatarDinheiroInsightV31_(
            gastoAnterior
          ) +
          ' • Variacao ' +
          formatarPercentualInsightV31_(
            variacaoTotal
          ),
        recomendacao:
          'Revise os aumentos por categoria antes que o ritmo se consolide no fechamento do mes.',
        fonte:
          'Padroes',
        referencia:
          'ritmo-total'
      })
    );
  } else if (
    gastoAnterior > 0 &&
    variacaoTotal !== null &&
    Number(
      variacaoTotal
    ) <= -0.15 &&
    gastoAnterior -
      gastoAtual >= 50
  ) {
    insights.push(
      criarInsightV31_({
        prioridade:
          'Baixa',
        ajusteScore:
          Math.min(
            90,
            Math.abs(
              Number(
                variacaoTotal
              )
            ) * 100
          ),
        tipo:
          'Positivo',
        titulo:
          'Reducao do ritmo de gastos',
        insight:
          'O gasto acumulado esta abaixo do mesmo periodo do mes anterior.',
        evidencia:
          'Atual ' +
          formatarDinheiroInsightV31_(
            gastoAtual
          ) +
          ' • Anterior ' +
          formatarDinheiroInsightV31_(
            gastoAnterior
          ) +
          ' • Variacao ' +
          formatarPercentualInsightV31_(
            variacaoTotal
          ),
        recomendacao:
          'Mantenha o comportamento que reduziu o gasto e valide se a melhora permanece ate o fechamento.',
        fonte:
          'Padroes',
        referencia:
          'ritmo-total'
      })
    );
  }

  // -------------------------------------------------------
  // 3. Orcamentos
  // -------------------------------------------------------
  (
    padroes.alertasOrcamento ||
    []
  ).forEach(item => {
    const uso =
      Number(
        item.uso || 0
      );

    const acima =
      uso > 1;

    const prioridade =
      acima
        ? 'Alta'
        : 'Media';

    insights.push(
      criarInsightV31_({
        prioridade:
          prioridade,
        ajusteScore:
          Math.min(
            99,
            uso * 50
          ),
        tipo:
          'Orcamento',
        titulo:
          acima
            ? (
                'Orcamento excedido: ' +
                item.categoria
              )
            : (
                'Orcamento em atencao: ' +
                item.categoria
              ),
        insight:
          acima
            ? 'O gasto da categoria ja ultrapassou o limite mensal definido.'
            : 'A categoria esta proxima do limite ou consumindo o orcamento mais rapido que o esperado.',
        evidencia:
          'Gasto ' +
          formatarDinheiroInsightV31_(
            item.gasto
          ) +
          ' • Limite ' +
          formatarDinheiroInsightV31_(
            item.limite
          ) +
          ' • Uso ' +
          formatarPercentualInsightV31_(
            uso
          ) +
          ' • ' +
          item.status,
        recomendacao:
          acima
            ? 'Suspenda ou reduza novos gastos nessa categoria e reavalie o limite apenas se ele estiver estruturalmente defasado.'
            : 'Acompanhe os proximos lancamentos e reduza o ritmo para evitar ultrapassar o limite.',
        fonte:
          'Padroes/Orcamentos',
        referencia:
          normalizarTexto_(
            item.categoria
          )
      })
    );
  });

  // -------------------------------------------------------
  // 4. Anomalias
  // -------------------------------------------------------
  (
    padroes.anomalias ||
    []
  )
    .slice(
      0,
      5
    )
    .forEach(item => {
      const valor =
        Number(
          item.valor || 0
        );

      const referencia =
        Number(
          item.referencia || 0
        );

      const fator =
        referencia > 0
          ? valor /
            referencia
          : 0;

      insights.push(
        criarInsightV31_({
          prioridade:
            (
              fator >= 3 ||
              valor -
                referencia >=
                150
            )
              ? 'Alta'
              : 'Media',
          ajusteScore:
            Math.min(
              99,
              fator * 20
            ),
          tipo:
            'Anomalia',
          titulo:
            'Gasto fora do padrao: ' +
            item.descricao,
          insight:
            'Este lancamento esta acima do comportamento historico usado como referencia.',
          evidencia:
            'Valor ' +
            formatarDinheiroInsightV31_(
              valor
            ) +
            ' • Referencia ' +
            formatarDinheiroInsightV31_(
              referencia
            ) +
            ' • Criterio ' +
            item.criterio,
          recomendacao:
            'Confirme se o lancamento e esperado e, se for recorrente, considere ajustar o orcamento ou a regra de planejamento.',
          fonte:
            'Padroes/Anomalias',
          referencia:
            [
              item.descricao,
              item.categoria
            ].join(
              ' | '
            )
        })
      );
    });

  // -------------------------------------------------------
  // 5. Mudancas por categoria
  // -------------------------------------------------------
  (
    padroes.mudancasCategorias ||
    []
  )
    .filter(
      item =>
        item.sinal ===
          'Aumento' ||
        item.sinal ===
          'Novo gasto'
    )
    .slice(
      0,
      5
    )
    .forEach(item => {
      const diferenca =
        Number(
          item.diferenca || 0
        );

      const variacao =
        item.variacao;

      const grande =
        diferenca >= 150 ||
        (
          variacao !== null &&
          Number(
            variacao
          ) >= 0.50 &&
          diferenca >= 75
        );

      insights.push(
        criarInsightV31_({
          prioridade:
            grande
              ? 'Alta'
              : 'Media',
          ajusteScore:
            Math.min(
              90,
              Math.abs(
                diferenca
              ) /
              5
            ),
          tipo:
            'Categoria',
          titulo:
            (
              item.sinal ===
                'Novo gasto'
            )
              ? (
                  'Nova pressao de gasto: ' +
                  item.categoria
                )
              : (
                  'Categoria em alta: ' +
                  item.categoria
                ),
          insight:
            item.sinal ===
              'Novo gasto'
              ? 'A categoria passou a ter gasto relevante sem base comparavel no periodo anterior.'
              : 'A categoria aumentou de forma material frente ao mesmo periodo do mes anterior.',
          evidencia:
            'Atual ' +
            formatarDinheiroInsightV31_(
              item.atual
            ) +
            ' • Anterior ' +
            formatarDinheiroInsightV31_(
              item.anterior
            ) +
            ' • Diferenca ' +
            formatarDinheiroInsightV31_(
              diferenca
            ) +
            (
              variacao === null
                ? ''
                : (
                    ' • Variacao ' +
                    formatarPercentualInsightV31_(
                      variacao
                    )
                  )
            ),
          recomendacao:
            'Abra o detalhamento da categoria e identifique quais lancamentos explicam a variacao.',
          fonte:
            'Padroes/Categorias',
          referencia:
            normalizarTexto_(
              item.categoria
            )
        })
      );
    });

  // -------------------------------------------------------
  // 6. Concentracao em uma categoria
  // -------------------------------------------------------
  const maiorCategoria =
    comparativo.maiorCategoria ||
    null;

  const participacao =
    Number(
      comparativo
        .participacaoMaiorCategoria ||
      0
    );

  if (
    maiorCategoria &&
    despesas > 0 &&
    participacao >= 0.45 &&
    Number(
      maiorCategoria.valor || 0
    ) >= 100
  ) {
    insights.push(
      criarInsightV31_({
        prioridade:
          participacao >= 0.60
            ? 'Media'
            : 'Baixa',
        ajusteScore:
          Math.min(
            90,
            participacao * 100
          ),
        tipo:
          'Concentracao',
        titulo:
          'Despesa concentrada em ' +
          maiorCategoria.categoria,
        insight:
          'Uma unica categoria representa parcela relevante das despesas da competencia.',
        evidencia:
          maiorCategoria.categoria +
          ' representa ' +
          formatarPercentualInsightV31_(
            participacao
          ) +
          ' das despesas, com ' +
          formatarDinheiroInsightV31_(
            maiorCategoria.valor
          ),
        recomendacao:
          'Use o detalhamento para validar se a concentracao e estrutural ou pontual.',
        fonte:
          'Dashboard',
        referencia:
          normalizarTexto_(
            maiorCategoria.categoria
          )
      })
    );
  }

  // -------------------------------------------------------
  // 7. Tendencia de cartao
  // -------------------------------------------------------
  const tendenciaFatura =
    String(
      padroes
        .tendenciaFatura ||
      ''
    );

  if (
    [
      'Crescimento por 3 meses',
      'Alta no ultimo mes'
    ].includes(
      tendenciaFatura
    )
  ) {
    insights.push(
      criarInsightV31_({
        prioridade:
          tendenciaFatura ===
            'Crescimento por 3 meses'
            ? 'Alta'
            : 'Media',
        ajusteScore:
          tendenciaFatura ===
            'Crescimento por 3 meses'
            ? 60
            : 30,
        tipo:
          'Cartao',
        titulo:
          'Fatura em tendencia de alta',
        insight:
          'Os gastos conhecidos no credito apresentam tendencia de crescimento.',
        evidencia:
          tendenciaFatura,
        recomendacao:
          'Revise compras no credito e compromissos parcelados antes de ampliar novos gastos no cartao.',
        fonte:
          'Padroes/Faturas',
        referencia:
          'tendencia-fatura'
      })
    );
  }

  // -------------------------------------------------------
  // Deduplicacao + ordenacao
  // -------------------------------------------------------
  const seen = {};

  const unicos =
    insights.filter(item => {
      if (
        seen[
          item.id
        ]
      ) {
        return false;
      }

      seen[
        item.id
      ] =
        true;

      return true;
    });

  unicos.sort(
    (
      a,
      b
    ) => {
      if (
        b.score !==
        a.score
      ) {
        return (
          b.score -
          a.score
        );
      }

      return String(
        a.titulo
      ).localeCompare(
        String(
          b.titulo
        )
      );
    }
  );

  if (
    !unicos.length
  ) {
    unicos.push(
      criarInsightV31_({
        prioridade:
          'Baixa',
        ajusteScore:
          0,
        tipo:
          'Geral',
        titulo:
          'Nenhum alerta relevante detectado',
        insight:
          'Os criterios deterministicos atuais nao identificaram anomalias ou pressoes relevantes.',
        evidencia:
          'Analise baseada nos dados disponiveis no momento da atualizacao.',
        recomendacao:
          'Continue registrando as movimentacoes para aumentar a qualidade historica das analises.',
        fonte:
          'Finance AI',
        referencia:
          'sem-alertas'
      })
    );
  }

  return unicos;
}

function estiloPrioridadeInsightV31_(
  sheet,
  row,
  prioridade
) {
  const p =
    normalizarPrioridadeInsightV31_(
      prioridade
    );

  const range =
    sheet.getRange(
      row,
      3
    );

  if (
    p ===
      'Alta'
  ) {
    range
      .setBackground(
        '#FEE2E2'
      )
      .setFontColor(
        '#991B1B'
      );
  } else if (
    p ===
      'Media'
  ) {
    range
      .setBackground(
        '#FEF3C7'
      )
      .setFontColor(
        '#92400E'
      );
  } else {
    range
      .setBackground(
        '#DCFCE7'
      )
      .setFontColor(
        '#166534'
      );
  }

  range.setFontWeight(
    'bold'
  );
}

function escreverInsightsV31_(
  sheet,
  insights
) {
  configurarInsights_(
    sheet
  );

  const rows =
    insights.map(item => [
      item.id,
      item.geradoEm,
      item.prioridade,
      item.score,
      item.tipo,
      item.titulo,
      item.insight,
      item.evidencia,
      item.recomendacao,
      item.fonte,
      item.referencia,
      item.status
    ]);

  if (
    rows.length
  ) {
    sheet
      .getRange(
        5,
        1,
        rows.length,
        12
      )
      .setValues(
        rows
      );

    sheet
      .getRange(
        5,
        2,
        rows.length,
        1
      )
      .setNumberFormat(
        'dd/MM/yyyy HH:mm'
      );

    for (
      let i = 0;
      i < rows.length;
      i++
    ) {
      estiloPrioridadeInsightV31_(
        sheet,
        5 + i,
        rows[i][2]
      );

      if (
        i % 2 ===
          1
      ) {
        sheet
          .getRange(
            5 + i,
            1,
            1,
            12
          )
          .setBackground(
            '#F8FAFC'
          );

        estiloPrioridadeInsightV31_(
          sheet,
          5 + i,
          rows[i][2]
        );
      }
    }
  }

  sheet
    .getRange(
      'A3:F3'
    )
    .merge()
    .setValue(
      'Insights ativos: ' +
      insights.length +
      ' • Prioridades altas: ' +
      insights.filter(
        item =>
          item.prioridade ===
          'Alta'
      ).length
    )
    .setBackground(
      '#F1F5F9'
    )
    .setFontColor(
      '#334155'
    )
    .setFontWeight(
      'bold'
    );

  sheet
    .getRange(
      'G3:L3'
    )
    .merge()
    .setValue(
      'Atualizado em ' +
      Utilities.formatDate(
        new Date(),
        FINANCE_AI.TIMEZONE,
        'dd/MM/yyyy HH:mm'
      )
    )
    .setBackground(
      '#F1F5F9'
    )
    .setFontColor(
      '#64748B'
    )
    .setHorizontalAlignment(
      'right'
    );

  return rows.length;
}

function atualizarInsights_() {
  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.INSIGHTS
    );

  const contexto =
    montarContextoInsightsV31_();

  const insights =
    gerarInsightsDeterministicosV31_(
      contexto
    );

  const gravados =
    escreverInsightsV31_(
      sheet,
      insights
    );

  SpreadsheetApp.flush();

  return {
    ok: true,
    versao:
      FINANCE_AI.VERSION,
    total:
      gravados,
    altas:
      insights.filter(
        item =>
          item.prioridade ===
          'Alta'
      ).length,
    medias:
      insights.filter(
        item =>
          item.prioridade ===
          'Media'
      ).length,
    baixas:
      insights.filter(
        item =>
          item.prioridade ===
          'Baixa'
      ).length,
    insights:
      insights
  };
}

function atualizarInsights() {
  const result =
    atualizarInsights_();

  SpreadsheetApp
    .getUi()
    .alert(
      'Finance AI Lite v1.2 - Insights',
      'Insights atualizados.\n\n' +
        'Total: ' +
        result.total +
        '\nAlta: ' +
        result.altas +
        '\nMedia: ' +
        result.medias +
        '\nBaixa: ' +
        result.baixas,
      SpreadsheetApp
        .getUi()
        .ButtonSet
        .OK
    );

  return result;
}

function configurarPrevisoes_(sheet) {
  sheet.clear();

  sheet
    .getRange(
      1,
      1,
      sheet.getMaxRows(),
      sheet.getMaxColumns()
    )
    .breakApart();

  sheet.getRange('A1:J1').merge();
  sheet.getRange('A1').setValue(
    'Finance AI Lite - Forecast Financeiro'
  );

  sheet.getRange('A1:J1')
    .setBackground('#D9EAF7')
    .setFontColor('#17365D')
    .setFontWeight('bold')
    .setFontSize(14);

  sheet.getRange('A3:B9').setValues([
    ['Premissa', 'Valor'],
    ['Horizonte', '3 meses'],
    ['Media variavel historica', 0],
    ['Ritmo variavel projetado do mes', 0],
    ['Meses historicos uteis', 0],
    ['Confianca', ''],
    ['Saldo atual em contas', 0]
  ]);

  formatHeader_(sheet.getRange('A3:B3'));

  sheet.getRange('B5:B6').setNumberFormat('R$ #,##0.00');
  sheet.getRange('B9').setNumberFormat('R$ #,##0.00');

  const headers = [
    'Competencia',
    'Receitas conhecidas',
    'Despesas conhecidas',
    'Recorrencias futuras',
    'Variavel adicional estimada',
    'Despesa total estimada',
    'Resultado estimado',
    'Faturas previstas',
    'Saldo apos compromissos conhecidos',
    'Confianca'
  ];

  sheet
    .getRange(
      12,
      1,
      1,
      headers.length
    )
    .setValues([headers]);

  formatHeader_(
    sheet.getRange(
      12,
      1,
      1,
      headers.length
    )
  );

  sheet.setFrozenRows(12);

  sheet.getRange('B:I').setNumberFormat('R$ #,##0.00');

  const widths = [
    115, 145, 145, 145, 175,
    165, 145, 145, 190, 105
  ];

  widths.forEach((width, index) => {
    sheet.setColumnWidth(index + 1, width);
  });

  sheet.getRange('A18:J18').merge();
  sheet.getRange('A18').setValue(
    'Observacao: o saldo projetado usa apenas entradas, saidas imediatas e faturas conhecidas/projetadas. O gasto variavel estimado fica separado porque seu meio de pagamento futuro ainda e desconhecido.'
  );

  sheet.getRange('A18:J18')
    .setWrap(true)
    .setFontStyle('italic');
}

function configurarRelatorios_(sheet) {
  const headers = [
    'ID',
    'Gerado em',
    'Tipo',
    'Periodo',
    'Titulo',
    'Conteudo',
    'Modelo',
    'Origem'
  ];

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  formatHeader_(sheet.getRange(1, 1, 1, headers.length));
  sheet.setFrozenRows(1);

  sheet.getRange('B:B').setNumberFormat('dd/MM/yyyy HH:mm');

  const widths = [
    150, 145, 150, 120,
    240, 650, 170, 150
  ];

  widths.forEach((width, index) => {
    sheet.setColumnWidth(index + 1, width);
  });

  sheet.getRange('F:F').setWrap(true);
}

function configurarConversasIA_(sheet) {
  const headers = [
    'ID',
    'Data',
    'Pergunta',
    'Resposta',
    'Tipo',
    'Modelo'
  ];

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  formatHeader_(sheet.getRange(1, 1, 1, headers.length));
  sheet.setFrozenRows(1);

  sheet.getRange('B:B').setNumberFormat('dd/MM/yyyy HH:mm');

  const widths = [
    150, 145, 380, 650, 145, 170
  ];

  widths.forEach((width, index) => {
    sheet.setColumnWidth(index + 1, width);
  });

  sheet.getRange('C:D').setWrap(true);
}


function inicioMesDashboardV2_(date) {
  const base =
    date instanceof Date &&
    !isNaN(
      date.getTime()
    )
      ? date
      : new Date();

  return new Date(
    base.getFullYear(),
    base.getMonth(),
    1,
    12,
    0,
    0
  );
}

function fimMesDashboardV2_(date) {
  const inicio =
    inicioMesDashboardV2_(
      date
    );

  return new Date(
    inicio.getFullYear(),
    inicio.getMonth() + 1,
    0,
    12,
    0,
    0
  );
}

function dataIsoDashboardV2_(date) {
  return Utilities.formatDate(
    date,
    FINANCE_AI.TIMEZONE,
    'yyyy-MM-dd'
  );
}

function mesReferenciaDashboardV2_(sheet) {
  if (sheet) {
    const value =
      sheet
        .getRange('B3')
        .getValue();

    if (
      value instanceof Date &&
      !isNaN(
        value.getTime()
      )
    ) {
      return inicioMesDashboardV2_(
        value
      );
    }
  }

  return inicioMesDashboardV2_(
    new Date()
  );
}

function transacoesMesDashboardV2_(
  mesReferencia
) {
  const inicio =
    inicioMesDashboardV2_(
      mesReferencia
    );

  const fim =
    fimMesDashboardV2_(
      mesReferencia
    );

  return localizarTransacoes_({
    dataInicio:
      dataIsoDashboardV2_(
        inicio
      ),
    dataFim:
      dataIsoDashboardV2_(
        fim
      )
  });
}

function metricasDashboardV2_(
  mesReferencia,
  filtros
) {
  const filtrosAtivos =
    normalizarFiltrosDashboardV23_(
      filtros
    );

  const transacoes =
    aplicarFiltrosTransacoesDashboardV23_(
      transacoesMesDashboardV2_(
        mesReferencia
      ),
      filtrosAtivos
    );

  let receitas = 0;
  let despesas = 0;

  const categoriasMap = {};

  transacoes.forEach(tx => {
    const tipo =
      normalizarTexto_(
        tx.tipo
      );

    const valor =
      Number(
        tx.valor || 0
      );

    if (
      tipo ===
      'receita'
    ) {
      receitas += valor;
    }

    if (
      tipo ===
      'despesa'
    ) {
      despesas += valor;

      const categoria =
        String(
          tx.categoria ||
          'Outros'
        ).trim() ||
        'Outros';

      categoriasMap[
        categoria
      ] =
        (
          categoriasMap[
            categoria
          ] || 0
        ) +
        valor;
    }
  });

  receitas =
    Math.round(
      receitas * 100
    ) / 100;

  despesas =
    Math.round(
      despesas * 100
    ) / 100;

  const resultado =
    Math.round(
      (
        receitas -
        despesas
      ) * 100
    ) / 100;

  const taxaPoupanca =
    receitas > 0
      ? resultado /
        receitas
      : 0;

  const saldos =
    obterSaldosSnapshot_();

  const saldosConsiderados =
    filtrosAtivos.conta
      ? saldos.filter(
          item =>
            normalizarTexto_(
              item.conta
            ) ===
            normalizarTexto_(
              filtrosAtivos.conta
            )
        )
      : saldos;

  const saldoTotal =
    Math.round(
      saldosConsiderados.reduce(
        (sum, item) =>
          sum +
          Number(
            item.saldoCalculado ||
            0
          ),
        0
      ) * 100
    ) / 100;

  const categorias =
    Object.keys(
      categoriasMap
    )
      .map(categoria => ({
        categoria:
          categoria,
        valor:
          Math.round(
            categoriasMap[
              categoria
            ] * 100
          ) / 100
      }))
      .sort(
        (a, b) =>
          b.valor -
          a.valor
      );

  const faturas =
    obterFaturasSnapshot_();

  const hojeKey =
    dataIsoDashboardV2_(
      new Date()
    );

  const futuras =
    faturas
      .filter(item =>
        item.vencimento &&
        item.vencimento >=
          hojeKey &&
        Number(
          item.saldo || 0
        ) > 0 &&
        (
          !filtrosAtivos.cartao ||
          normalizarTexto_(
            item.cartao
          ) ===
          normalizarTexto_(
            filtrosAtivos.cartao
          )
        )
      )
      .sort(
        (a, b) =>
          String(
            a.vencimento
          ).localeCompare(
            String(
              b.vencimento
            )
          )
      );

  const proximaFatura =
    futuras.length
      ? futuras[0]
      : null;

  return {
    mesReferencia:
      inicioMesDashboardV2_(
        mesReferencia
      ),
    receitas:
      receitas,
    despesas:
      despesas,
    resultado:
      resultado,
    taxaPoupanca:
      taxaPoupanca,
    saldoTotal:
      saldoTotal,
    proximaFatura:
      proximaFatura,
    categorias:
      categorias,
    transacoes:
      transacoes,
    filtros:
      filtrosAtivos
  };
}

function historicoMensalDashboardV2_(
  mesReferencia,
  quantidade,
  filtros
) {
  const quantidadeMeses =
    Math.max(
      1,
      Number(
        quantidade || 6
      )
    );

  const referencia =
    inicioMesDashboardV2_(
      mesReferencia
    );

  const inicio =
    new Date(
      referencia.getFullYear(),
      referencia.getMonth() -
        (
          quantidadeMeses -
          1
        ),
      1,
      12,
      0,
      0
    );

  const fim =
    fimMesDashboardV2_(
      referencia
    );

  const txs =
    aplicarFiltrosTransacoesDashboardV23_(
      localizarTransacoes_({
        dataInicio:
          dataIsoDashboardV2_(
            inicio
          ),
        dataFim:
          dataIsoDashboardV2_(
            fim
          )
      }),
      filtros
    );

  const map = {};

  for (
    let i = 0;
    i <
      quantidadeMeses;
    i++
  ) {
    const date =
      new Date(
        inicio.getFullYear(),
        inicio.getMonth() + i,
        1,
        12,
        0,
        0
      );

    const key =
      Utilities.formatDate(
        date,
        FINANCE_AI.TIMEZONE,
        'yyyy-MM'
      );

    map[key] = {
      competencia:
        date,
      receitas: 0,
      despesas: 0
    };
  }

  txs.forEach(tx => {
    if (
      !(tx.data instanceof Date)
    ) {
      return;
    }

    const key =
      Utilities.formatDate(
        tx.data,
        FINANCE_AI.TIMEZONE,
        'yyyy-MM'
      );

    if (!map[key]) {
      return;
    }

    const valor =
      Number(
        tx.valor || 0
      );

    const tipo =
      normalizarTexto_(
        tx.tipo
      );

    if (
      tipo ===
      'receita'
    ) {
      map[key].receitas +=
        valor;
    }

    if (
      tipo ===
      'despesa'
    ) {
      map[key].despesas +=
        valor;
    }
  });

  return Object.keys(
    map
  )
    .sort()
    .map(key => {
      const item =
        map[key];

      const receitas =
        Math.round(
          item.receitas * 100
        ) / 100;

      const despesas =
        Math.round(
          item.despesas * 100
        ) / 100;

      return {
        competencia:
          item.competencia,
        receitas:
          receitas,
        despesas:
          despesas,
        resultado:
          Math.round(
            (
              receitas -
              despesas
            ) * 100
          ) / 100
      };
    });
}

function escreverCardDashboardV2_(
  sheet,
  colInicio,
  titulo,
  valor,
  numberFormat,
  detalhe
) {
  const labelRange =
    sheet.getRange(
      5,
      colInicio,
      1,
      2
    );

  const valueRange =
    sheet.getRange(
      6,
      colInicio,
      2,
      2
    );

  labelRange.merge();
  valueRange.merge();

  labelRange
    .setValue(
      titulo
    )
    .setBackground(
      '#E8EEF7'
    )
    .setFontColor(
      '#334155'
    )
    .setFontWeight(
      'bold'
    )
    .setHorizontalAlignment(
      'center'
    );

  valueRange
    .setValue(
      valor
    )
    .setBackground(
      '#FFFFFF'
    )
    .setFontColor(
      '#0F172A'
    )
    .setFontWeight(
      'bold'
    )
    .setFontSize(
      15
    )
    .setHorizontalAlignment(
      'center'
    )
    .setVerticalAlignment(
      'middle'
    );

  if (numberFormat) {
    valueRange.setNumberFormat(
      numberFormat
    );
  }

  labelRange
    .setBorder(
      true,
      true,
      false,
      true,
      false,
      false,
      '#CBD5E1',
      SpreadsheetApp.BorderStyle.SOLID
    );

  valueRange
    .setBorder(
      false,
      true,
      true,
      true,
      false,
      false,
      '#CBD5E1',
      SpreadsheetApp.BorderStyle.SOLID
    );

  if (detalhe) {
    valueRange.setNote(
      detalhe
    );
  }
}


// ===================================================================
// FINANCE AI LITE v1.2 - FASE 2.3
// Filtros, navegacao e detalhamento do Dashboard
// ===================================================================

function normalizarFiltrosDashboardV23_(
  filtros
) {
  const raw =
    filtros || {};

  function valorFiltro_(
    value,
    todos
  ) {
    const texto =
      String(
        value || ''
      ).trim();

    const normalizado =
      normalizarTexto_(
        texto
      );

    if (
      !texto ||
      normalizado ===
        normalizarTexto_(
          todos
        ) ||
      normalizado ===
        'todos' ||
      normalizado ===
        'todas'
    ) {
      return '';
    }

    return texto;
  }

  return {
    conta:
      valorFiltro_(
        raw.conta,
        'Todos'
      ),
    cartao:
      valorFiltro_(
        raw.cartao,
        'Todos'
      ),
    categoria:
      valorFiltro_(
        raw.categoria,
        'Todas'
      )
  };
}

function aplicarFiltrosTransacoesDashboardV23_(
  transacoes,
  filtros
) {
  const f =
    normalizarFiltrosDashboardV23_(
      filtros
    );

  return (
    Array.isArray(
      transacoes
    )
      ? transacoes
      : []
  ).filter(tx => {
    if (
      f.conta &&
      normalizarTexto_(
        tx.conta
      ) !==
      normalizarTexto_(
        f.conta
      )
    ) {
      return false;
    }

    if (
      f.cartao &&
      normalizarTexto_(
        tx.cartao
      ) !==
      normalizarTexto_(
        f.cartao
      )
    ) {
      return false;
    }

    if (
      f.categoria &&
      normalizarTexto_(
        tx.categoria
      ) !==
      normalizarTexto_(
        f.categoria
      )
    ) {
      return false;
    }

    return true;
  });
}

function opcoesFiltrosDashboardV23_() {
  const contexto =
    getFinanceContext_();

  const contas =
    [
      'Todos'
    ].concat(
      (
        contexto.accounts ||
        []
      )
        .map(
          value =>
            String(
              value || ''
            ).trim()
        )
        .filter(
          Boolean
        )
    );

  const cartoes =
    [
      'Todos'
    ].concat(
      (
        contexto.cards ||
        []
      )
        .map(
          item =>
            String(
              item.nome || ''
            ).trim()
        )
        .filter(
          Boolean
        )
    );

  const categorias =
    [
      'Todas'
    ].concat(
      (
        contexto.categories ||
        []
      )
        .map(
          value =>
            String(
              value || ''
            ).trim()
        )
        .filter(
          Boolean
        )
    );

  return {
    contas:
      Array.from(
        new Set(
          contas
        )
      ),
    cartoes:
      Array.from(
        new Set(
          cartoes
        )
      ),
    categorias:
      Array.from(
        new Set(
          categorias
        )
      )
  };
}

function selecionarOpcaoValidaDashboardV23_(
  atual,
  opcoes,
  padrao
) {
  const normalized =
    normalizarTexto_(
      atual
    );

  const encontrado =
    (
      opcoes || []
    ).find(
      item =>
        normalizarTexto_(
          item
        ) ===
        normalized
    );

  return encontrado ||
    padrao;
}

function lerFiltrosDashboardV23_(
  sheet
) {
  if (!sheet) {
    return {
      conta: '',
      cartao: '',
      categoria: ''
    };
  }

  const titulo =
    normalizarTexto_(
      sheet
        .getRange(
          'A1'
        )
        .getDisplayValue()
    );

  if (
    !titulo.includes(
      'dashboard v2'
    )
  ) {
    return {
      conta: '',
      cartao: '',
      categoria: ''
    };
  }

  return normalizarFiltrosDashboardV23_({
    conta:
      sheet
        .getRange(
          'D3'
        )
        .getDisplayValue(),
    cartao:
      sheet
        .getRange(
          'F3'
        )
        .getDisplayValue(),
    categoria:
      sheet
        .getRange(
          'H3'
        )
        .getDisplayValue()
  });
}

function configurarValidacoesDashboardV23_(
  sheet,
  filtrosPreservados
) {
  const opcoes =
    opcoesFiltrosDashboardV23_();

  const filtros =
    normalizarFiltrosDashboardV23_(
      filtrosPreservados
    );

  const conta =
    selecionarOpcaoValidaDashboardV23_(
      filtros.conta,
      opcoes.contas,
      'Todos'
    );

  const cartao =
    selecionarOpcaoValidaDashboardV23_(
      filtros.cartao,
      opcoes.cartoes,
      'Todos'
    );

  const categoria =
    selecionarOpcaoValidaDashboardV23_(
      filtros.categoria,
      opcoes.categorias,
      'Todas'
    );

  const contaRule =
    SpreadsheetApp
      .newDataValidation()
      .requireValueInList(
        opcoes.contas,
        true
      )
      .setAllowInvalid(
        false
      )
      .build();

  const cartaoRule =
    SpreadsheetApp
      .newDataValidation()
      .requireValueInList(
        opcoes.cartoes,
        true
      )
      .setAllowInvalid(
        false
      )
      .build();

  const categoriaRule =
    SpreadsheetApp
      .newDataValidation()
      .requireValueInList(
        opcoes.categorias,
        true
      )
      .setAllowInvalid(
        false
      )
      .build();

  sheet
    .getRange(
      'D3'
    )
    .setDataValidation(
      contaRule
    )
    .setValue(
      conta
    );

  sheet
    .getRange(
      'F3'
    )
    .setDataValidation(
      cartaoRule
    )
    .setValue(
      cartao
    );

  sheet
    .getRange(
      'H3'
    )
    .setDataValidation(
      categoriaRule
    )
    .setValue(
      categoria
    );

  return normalizarFiltrosDashboardV23_({
    conta:
      conta,
    cartao:
      cartao,
    categoria:
      categoria
  });
}

function criarLinkInternoDashboardV23_(
  sheet,
  rangeA1,
  rotulo,
  targetSheetName
) {
  const ss =
    getFinanceSpreadsheet_();

  const target =
    ss.getSheetByName(
      targetSheetName
    );

  const range =
    sheet.getRange(
      rangeA1
    );

  range
    .merge()
    .setBackground(
      '#F8FAFC'
    )
    .setFontWeight(
      'bold'
    )
    .setHorizontalAlignment(
      'center'
    )
    .setBorder(
      true,
      true,
      true,
      true,
      false,
      false,
      '#CBD5E1',
      SpreadsheetApp.BorderStyle.SOLID
    );

  if (!target) {
    range
      .setValue(
        rotulo
      )
      .setFontColor(
        '#64748B'
      );

    return false;
  }

  const url =
    ss.getUrl() +
    '#gid=' +
    target.getSheetId();

  const rich =
    SpreadsheetApp
      .newRichTextValue()
      .setText(
        rotulo
      )
      .setLinkUrl(
        url
      )
      .build();

  range
    .setRichTextValue(
      rich
    )
    .setFontColor(
      '#2563EB'
    );

  return true;
}

function configurarNavegacaoDashboardV23_(
  sheet
) {
  const links = [
    {
      range:
        'A4:B4',
      label:
        'Transacoes',
      sheet:
        FINANCE_AI.SHEETS.TRANSACTIONS
    },
    {
      range:
        'C4:D4',
      label:
        'Contas',
      sheet:
        FINANCE_AI.SHEETS.ACCOUNTS
    },
    {
      range:
        'E4:F4',
      label:
        'Cartoes',
      sheet:
        FINANCE_AI.SHEETS.CARDS
    },
    {
      range:
        'G4:H4',
      label:
        'Orcamentos',
      sheet:
        FINANCE_AI.SHEETS.BUDGETS
    },
    {
      range:
        'I4:J4',
      label:
        'Metas',
      sheet:
        FINANCE_AI.SHEETS.GOALS
    },
    {
      range:
        'K4:L4',
      label:
        'Faturas',
      sheet:
        FINANCE_AI.SHEETS.INVOICES
    }
  ];

  return links.map(
    item =>
      criarLinkInternoDashboardV23_(
        sheet,
        item.range,
        item.label,
        item.sheet
      )
  );
}

function resumoFiltrosDashboardV23_(
  filtros
) {
  const f =
    normalizarFiltrosDashboardV23_(
      filtros
    );

  const partes = [];

  if (f.conta) {
    partes.push(
      'Conta: ' +
      f.conta
    );
  }

  if (f.cartao) {
    partes.push(
      'Cartao: ' +
      f.cartao
    );
  }

  if (f.categoria) {
    partes.push(
      'Categoria: ' +
      f.categoria
    );
  }

  return partes.length
    ? partes.join(
        ' • '
      )
    : 'Sem filtros adicionais';
}

function escreverDetalhamentoDashboardV23_(
  sheet,
  metricas
) {
  const transacoes =
    (
      metricas &&
      Array.isArray(
        metricas.transacoes
      )
        ? metricas.transacoes
        : []
    ).slice(
      0,
      12
    );

  const filtros =
    metricas &&
    metricas.filtros
      ? metricas.filtros
      : {};

  sheet
    .getRange(
      'A25:L25'
    )
    .merge()
    .setValue(
      'Detalhamento • ' +
      (
        metricas.transacoes
          ? metricas
              .transacoes
              .length
          : 0
      ) +
      ' lancamento(s) • ' +
      resumoFiltrosDashboardV23_(
        filtros
      ) +
      ' • exibindo ate 12 mais recentes'
    )
    .setBackground(
      '#E2E8F0'
    )
    .setFontColor(
      '#334155'
    )
    .setFontWeight(
      'bold'
    );

  const headers = [
    'Data',
    'Tipo',
    'Descricao',
    'Categoria',
    'Conta',
    'Meio',
    'Cartao',
    'Valor',
    'ID',
    'Parcelas',
    'Observacao',
    'Data compra'
  ];

  sheet
    .getRange(
      26,
      1,
      1,
      headers.length
    )
    .setValues([
      headers
    ]);

  formatHeader_(
    sheet.getRange(
      26,
      1,
      1,
      headers.length
    )
  );

  const rows =
    transacoes.map(tx => [
      tx.data || '',
      tx.tipo || '',
      tx.descricao || '',
      tx.categoria || '',
      tx.conta || '',
      tx.meioPagamento || '',
      tx.cartao || '',
      Number(
        tx.valor || 0
      ),
      tx.id || '',
      Number(
        tx.parcelas || 1
      ),
      tx.observacao || '',
      tx.dataCompra || ''
    ]);

  while (
    rows.length < 12
  ) {
    rows.push(
      new Array(
        12
      ).fill('')
    );
  }

  sheet
    .getRange(
      27,
      1,
      12,
      12
    )
    .setValues(
      rows
    );

  sheet
    .getRange(
      27,
      1,
      12,
      1
    )
    .setNumberFormat(
      'dd/MM/yyyy'
    );

  sheet
    .getRange(
      27,
      8,
      12,
      1
    )
    .setNumberFormat(
      'R$ #,##0.00'
    );

  sheet
    .getRange(
      27,
      12,
      12,
      1
    )
    .setNumberFormat(
      'dd/MM/yyyy'
    );

  rows.forEach(
    (
      row,
      index
    ) => {
      const tipo =
        normalizarTexto_(
          row[1]
        );

      if (
        tipo ===
        'receita'
      ) {
        sheet
          .getRange(
            27 + index,
            2
          )
          .setBackground(
            '#DCFCE7'
          )
          .setFontColor(
            '#166534'
          )
          .setFontWeight(
            'bold'
          );
      } else if (
        tipo ===
        'despesa'
      ) {
        sheet
          .getRange(
            27 + index,
            2
          )
          .setBackground(
            '#FEE2E2'
          )
          .setFontColor(
            '#991B1B'
          )
          .setFontWeight(
            'bold'
          );
      }
    }
  );
}

function mudarMesDashboardV23_(
  delta
) {
  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.DASHBOARD
    );

  const atual =
    mesReferenciaDashboardV2_(
      sheet
    );

  const novo =
    new Date(
      atual.getFullYear(),
      atual.getMonth() +
        Number(
          delta || 0
        ),
      1,
      12,
      0,
      0
    );

  sheet
    .getRange(
      'B3'
    )
    .setValue(
      novo
    );

  return atualizarDashboardV2_();
}

function dashboardMesAnteriorV23() {
  return mudarMesDashboardV23_(
    -1
  );
}

function dashboardMesSeguinteV23() {
  return mudarMesDashboardV23_(
    1
  );
}

function limparFiltrosDashboardV23_(
  sheet
) {
  if (!sheet) {
    return;
  }

  sheet
    .getRange(
      'D3'
    )
    .setValue(
      'Todos'
    );

  sheet
    .getRange(
      'F3'
    )
    .setValue(
      'Todos'
    );

  sheet
    .getRange(
      'H3'
    )
    .setValue(
      'Todas'
    );
}

function limparFiltrosDashboardV23() {
  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    getOrCreateSheet_(
      ss,
      FINANCE_AI.SHEETS.DASHBOARD
    );

  limparFiltrosDashboardV23_(
    sheet
  );

  const result =
    atualizarDashboardV2_();

  SpreadsheetApp
    .getUi()
    .alert(
      'Finance AI Lite v1.2 - Dashboard',
      'Filtros limpos e Dashboard atualizado.',
      SpreadsheetApp
        .getUi()
        .ButtonSet
        .OK
    );

  return result;
}


function configurarDashboardV2_(
  sheet,
  mesPreservado,
  filtrosPreservados
) {
  const mes =
    inicioMesDashboardV2_(
      mesPreservado
    );

  // Os graficos sao gerenciados exclusivamente por
  // criarGraficosDashboardV2_. Evita duas remocoes consecutivas
  // em cada refresh do Dashboard, o que pode causar leitura
  // transitoria de quantidade durante regressoes rapidas.
  sheet.clear();

  sheet
    .getRange(
      1,
      1,
      sheet.getMaxRows(),
      sheet.getMaxColumns()
    )
    .breakApart();

  sheet.setHiddenGridlines(
    true
  );

  sheet
    .getRange('A1:L1')
    .merge()
    .setValue(
      'Finance AI Lite - Dashboard v2'
    )
    .setBackground(
      '#0F172A'
    )
    .setFontColor(
      '#FFFFFF'
    )
    .setFontWeight(
      'bold'
    )
    .setFontSize(
      16
    )
    .setHorizontalAlignment(
      'center'
    );

  sheet
    .getRange('A2:L2')
    .merge()
    .setValue(
      'Visao financeira • KPIs • Tendencias • Planejamento'
    )
    .setBackground(
      '#E2E8F0'
    )
    .setFontColor(
      '#475569'
    )
    .setFontStyle(
      'italic'
    )
    .setHorizontalAlignment(
      'center'
    );

  sheet
    .getRange(
      'A3:H3'
    )
    .breakApart();

  sheet
    .getRange('A3')
    .setValue(
      'Competencia'
    )
    .setFontWeight(
      'bold'
    );

  sheet
    .getRange('B3')
    .setValue(
      mes
    )
    .setNumberFormat(
      'mmmm/yyyy'
    )
    .setBackground(
      '#FFF7ED'
    );

  sheet
    .getRange('C3')
    .setValue(
      'Conta'
    )
    .setFontWeight(
      'bold'
    );

  sheet
    .getRange('E3')
    .setValue(
      'Cartao'
    )
    .setFontWeight(
      'bold'
    );

  sheet
    .getRange('G3')
    .setValue(
      'Categoria'
    )
    .setFontWeight(
      'bold'
    );

  configurarValidacoesDashboardV23_(
    sheet,
    filtrosPreservados
  );

  sheet
    .getRange(
      'D3'
    )
    .setBackground(
      '#FFF7ED'
    );

  sheet
    .getRange(
      'F3'
    )
    .setBackground(
      '#FFF7ED'
    );

  sheet
    .getRange(
      'H3'
    )
    .setBackground(
      '#FFF7ED'
    );

  sheet
    .getRange('I3:J3')
    .merge()
    .setValue(
      'Altere os filtros e use "Atualizar Dashboard v2".'
    )
    .setFontColor(
      '#64748B'
    )
    .setFontStyle(
      'italic'
    )
    .setFontSize(
      9
    );

  sheet
    .getRange('K3:L3')
    .merge()
    .setValue(
      'v1.2 • Fase 2.3'
    )
    .setHorizontalAlignment(
      'right'
    )
    .setFontColor(
      '#64748B'
    );

  configurarNavegacaoDashboardV23_(
    sheet
  );

  sheet.setFrozenRows(
    4
  );

  for (
    let col = 1;
    col <= 12;
    col++
  ) {
    sheet.setColumnWidth(
      col,
      105
    );
  }

  sheet.setColumnWidth(
    1,
    150
  );

  sheet.setColumnWidth(
    5,
    145
  );

  sheet.setColumnWidth(
    9,
    145
  );

  // Helper data para graficos.
  for (
    let col = 14;
    col <= 18;
    col++
  ) {
    sheet.setColumnWidth(
      col,
      115
    );
  }

  sheet.hideColumns(
    14,
    5
  );
}


// ===================================================================
// FINANCE AI LITE v1.2 - FASE 2.2
// Tendencias, comparativos e indicadores visuais avancados
// ===================================================================

function mesmoMesDashboardV22_(
  a,
  b
) {
  return (
    a instanceof Date &&
    b instanceof Date &&
    a.getFullYear() ===
      b.getFullYear() &&
    a.getMonth() ===
      b.getMonth()
  );
}

function variacaoDashboardV22_(
  atual,
  anterior,
  sentidoFavoravel
) {
  const atualNum =
    Number(
      atual || 0
    );

  const anteriorNum =
    Number(
      anterior || 0
    );

  const delta =
    atualNum -
    anteriorNum;

  let percentual =
    null;

  if (
    Math.abs(
      anteriorNum
    ) > 0.000001
  ) {
    percentual =
      delta /
      Math.abs(
        anteriorNum
      );
  }

  let direcao =
    'neutro';

  if (
    delta >
    0.000001
  ) {
    direcao =
      'alta';
  } else if (
    delta <
    -0.000001
  ) {
    direcao =
      'baixa';
  }

  let favoravel =
    null;

  if (
    direcao !==
      'neutro'
  ) {
    if (
      sentidoFavoravel ===
        'alta'
    ) {
      favoravel =
        direcao ===
        'alta';
    } else if (
      sentidoFavoravel ===
        'baixa'
    ) {
      favoravel =
        direcao ===
        'baixa';
    }
  }

  const seta =
    direcao ===
      'alta'
      ? '▲'
      : (
          direcao ===
            'baixa'
            ? '▼'
            : '•'
        );

  let texto =
    'Sem variacao';

  if (
    percentual ===
      null
  ) {
    texto =
      Math.abs(
        atualNum
      ) < 0.000001
        ? 'Sem base anterior'
        : 'Sem base anterior';
  } else {
    texto =
      seta +
      ' ' +
      Math.abs(
        percentual * 100
      ).toFixed(
        1
      ) +
      '% vs mes anterior';
  }

  return {
    atual:
      atualNum,
    anterior:
      anteriorNum,
    delta:
      delta,
    percentual:
      percentual,
    direcao:
      direcao,
    favoravel:
      favoravel,
    seta:
      seta,
    texto:
      texto
  };
}

function variacaoPontosPercentuaisDashboardV22_(
  atual,
  anterior
) {
  const atualNum =
    Number(
      atual || 0
    );

  const anteriorNum =
    Number(
      anterior || 0
    );

  const delta =
    atualNum -
    anteriorNum;

  const direcao =
    delta >
      0.000001
      ? 'alta'
      : (
          delta <
            -0.000001
            ? 'baixa'
            : 'neutro'
        );

  const seta =
    direcao ===
      'alta'
      ? '▲'
      : (
          direcao ===
            'baixa'
            ? '▼'
            : '•'
        );

  return {
    atual:
      atualNum,
    anterior:
      anteriorNum,
    delta:
      delta,
    direcao:
      direcao,
    favoravel:
      direcao ===
        'neutro'
        ? null
        : direcao ===
          'alta',
    seta:
      seta,
    texto:
      seta +
      ' ' +
      Math.abs(
        delta * 100
      ).toFixed(
        1
      ) +
      ' p.p. vs mes anterior'
  };
}

function obterOrcamentosDashboardV22_(
  metricas
) {
  const ss =
    getFinanceSpreadsheet_();

  const sheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.BUDGETS
    );

  if (
    !sheet ||
    sheet.getLastRow() < 2
  ) {
    return [];
  }

  const gastos = {};

  (
    metricas &&
    Array.isArray(
      metricas.categorias
    )
      ? metricas.categorias
      : []
  ).forEach(item => {
    gastos[
      normalizarTexto_(
        item.categoria
      )
    ] =
      Number(
        item.valor || 0
      );
  });

  return sheet
    .getRange(
      2,
      1,
      sheet.getLastRow() - 1,
      3
    )
    .getValues()
    .map(row => {
      const categoria =
        String(
          row[0] || ''
        ).trim();

      const limite =
        Number(
          row[1] || 0
        );

      const ativo =
        normalizarTexto_(
          row[2]
        );

      if (
        !categoria ||
        ativo ===
          'nao' ||
        !Number.isFinite(
          limite
        ) ||
        limite <= 0
      ) {
        return null;
      }

      const gasto =
        Number(
          gastos[
            normalizarTexto_(
              categoria
            )
          ] || 0
        );

      const uso =
        limite > 0
          ? gasto /
            limite
          : 0;

      let status =
        'Dentro do limite';

      if (
        uso > 1
      ) {
        status =
          'Acima do limite';
      } else if (
        uso >= 0.9
      ) {
        status =
          'Atencao';
      }

      return {
        categoria:
          categoria,
        orcamento:
          Math.round(
            limite * 100
          ) / 100,
        gasto:
          Math.round(
            gasto * 100
          ) / 100,
        restante:
          Math.round(
            (
              limite -
              gasto
            ) * 100
          ) / 100,
        usoPercentual:
          uso * 100,
        status:
          status
      };
    })
    .filter(
      Boolean
    );
}

function comparativoDashboardV22_(
  mesReferencia,
  filtros
) {
  const atualMes =
    inicioMesDashboardV2_(
      mesReferencia
    );

  const anteriorMes =
    new Date(
      atualMes.getFullYear(),
      atualMes.getMonth() - 1,
      1,
      12,
      0,
      0
    );

  const atual =
    metricasDashboardV2_(
      atualMes,
      filtros
    );

  const anterior =
    metricasDashboardV2_(
      anteriorMes,
      filtros
    );

  const hoje =
    new Date();

  const diasNoMes =
    fimMesDashboardV2_(
      atualMes
    ).getDate();

  let diasConsiderados =
    diasNoMes;

  if (
    mesmoMesDashboardV22_(
      atualMes,
      hoje
    )
  ) {
    diasConsiderados =
      Math.max(
        1,
        Math.min(
          hoje.getDate(),
          diasNoMes
        )
      );
  }

  const ritmoDiario =
    atual.despesas /
    Math.max(
      1,
      diasConsiderados
    );

  const projecaoDespesas =
    mesmoMesDashboardV22_(
      atualMes,
      hoje
    )
      ? ritmoDiario *
        diasNoMes
      : atual.despesas;

  const orcamentos =
    obterOrcamentosDashboardV22_(
      atual
    );

  const orcamentosAtencao =
    orcamentos.filter(
      item =>
        Number(
          item.usoPercentual || 0
        ) >= 90
    ).length;

  const orcamentosAcima =
    orcamentos.filter(
      item =>
        Number(
          item.usoPercentual || 0
        ) > 100
    ).length;

  const maiorCategoria =
    atual.categorias.length
      ? atual.categorias[0]
      : null;

  const participacaoMaiorCategoria =
    (
      maiorCategoria &&
      atual.despesas > 0
    )
      ? maiorCategoria.valor /
        atual.despesas
      : 0;

  const comparacoes = {
    receitas:
      variacaoDashboardV22_(
        atual.receitas,
        anterior.receitas,
        'alta'
      ),
    despesas:
      variacaoDashboardV22_(
        atual.despesas,
        anterior.despesas,
        'baixa'
      ),
    resultado:
      variacaoDashboardV22_(
        atual.resultado,
        anterior.resultado,
        'alta'
      ),
    taxaPoupanca:
      variacaoPontosPercentuaisDashboardV22_(
        atual.taxaPoupanca,
        anterior.taxaPoupanca
      )
  };

  let statusFinanceiro =
    'Estavel';

  if (
    atual.resultado < 0 ||
    orcamentosAcima > 0
  ) {
    statusFinanceiro =
      'Pressao';
  } else if (
    atual.taxaPoupanca >= 0.2 &&
    orcamentosAtencao === 0 &&
    (
      anterior.despesas <= 0 ||
      projecaoDespesas <=
        anterior.despesas *
        1.05
    )
  ) {
    statusFinanceiro =
      'Saudavel';
  } else if (
    orcamentosAtencao > 0 ||
    (
      anterior.despesas > 0 &&
      projecaoDespesas >
        anterior.despesas *
        1.10
    )
  ) {
    statusFinanceiro =
      'Atencao';
  }

  return {
    mesAtual:
      atualMes,
    mesAnterior:
      anteriorMes,
    atual:
      atual,
    anterior:
      anterior,
    comparacoes:
      comparacoes,
    diasConsiderados:
      diasConsiderados,
    diasNoMes:
      diasNoMes,
    ritmoDiario:
      Math.round(
        ritmoDiario * 100
      ) / 100,
    projecaoDespesas:
      Math.round(
        projecaoDespesas * 100
      ) / 100,
    orcamentos:
      orcamentos,
    orcamentosAtencao:
      orcamentosAtencao,
    orcamentosAcima:
      orcamentosAcima,
    maiorCategoria:
      maiorCategoria,
    participacaoMaiorCategoria:
      participacaoMaiorCategoria,
    statusFinanceiro:
      statusFinanceiro
  };
}

function estiloIndicadorDashboardV22_(
  indicador
) {
  if (
    indicador &&
    indicador.favoravel ===
      true
  ) {
    return {
      fundo:
        '#DCFCE7',
      fonte:
        '#166534'
    };
  }

  if (
    indicador &&
    indicador.favoravel ===
      false
  ) {
    return {
      fundo:
        '#FEE2E2',
      fonte:
        '#991B1B'
    };
  }

  return {
    fundo:
      '#F1F5F9',
    fonte:
      '#475569'
  };
}

function escreverIndicadorCardDashboardV22_(
  sheet,
  colInicio,
  indicador,
  textoAlternativo
) {
  const range =
    sheet.getRange(
      8,
      colInicio,
      1,
      2
    );

  range.merge();

  const estilo =
    estiloIndicadorDashboardV22_(
      indicador
    );

  range
    .setValue(
      textoAlternativo ||
      (
        indicador
          ? indicador.texto
          : 'Sem comparativo'
      )
    )
    .setBackground(
      estilo.fundo
    )
    .setFontColor(
      estilo.fonte
    )
    .setFontWeight(
      'bold'
    )
    .setFontSize(
      9
    )
    .setHorizontalAlignment(
      'center'
    )
    .setVerticalAlignment(
      'middle'
    )
    .setBorder(
      true,
      true,
      true,
      true,
      false,
      false,
      '#CBD5E1',
      SpreadsheetApp.BorderStyle.SOLID
    );
}

function aplicarEstiloStatusDashboardV22_(
  range,
  status
) {
  const normalized =
    normalizarTexto_(
      status
    );

  let fundo =
    '#F1F5F9';

  let fonte =
    '#475569';

  if (
    normalized ===
      'saudavel' ||
    normalized ===
      'dentro do limite'
  ) {
    fundo =
      '#DCFCE7';

    fonte =
      '#166534';
  } else if (
    normalized ===
      'atencao'
  ) {
    fundo =
      '#FEF3C7';

    fonte =
      '#92400E';
  } else if (
    normalized ===
      'pressao' ||
    normalized ===
      'acima do limite'
  ) {
    fundo =
      '#FEE2E2';

    fonte =
      '#991B1B';
  }

  range
    .setBackground(
      fundo
    )
    .setFontColor(
      fonte
    )
    .setFontWeight(
      'bold'
    );
}

function escreverComparativosDashboardV22_(
  sheet,
  comparativo
) {
  const c =
    comparativo.comparacoes;

  escreverIndicadorCardDashboardV22_(
    sheet,
    1,
    c.receitas
  );

  escreverIndicadorCardDashboardV22_(
    sheet,
    3,
    c.despesas
  );

  escreverIndicadorCardDashboardV22_(
    sheet,
    5,
    c.resultado
  );

  escreverIndicadorCardDashboardV22_(
    sheet,
    7,
    c.taxaPoupanca
  );

  escreverIndicadorCardDashboardV22_(
    sheet,
    9,
    null,
    'Posicao atual das contas'
  );

  const proxima =
    comparativo.atual
      .proximaFatura;

  escreverIndicadorCardDashboardV22_(
    sheet,
    11,
    null,
    proxima
      ? (
          proxima.cartao +
          ' • ' +
          proxima.vencimento
        )
      : 'Sem fatura futura pendente'
  );

  // Comparativo mensal.
  sheet
    .getRange(
      'A19:D19'
    )
    .setValues([
      [
        'Comparativo mensal',
        'Mes selecionado',
        'Mes anterior',
        'Variacao'
      ]
    ]);

  formatHeader_(
    sheet.getRange(
      'A19:D19'
    )
  );

  sheet
    .getRange(
      'A20:D23'
    )
    .setValues([
      [
        'Receitas',
        comparativo
          .atual
          .receitas,
        comparativo
          .anterior
          .receitas,
        c.receitas.texto
      ],
      [
        'Despesas',
        comparativo
          .atual
          .despesas,
        comparativo
          .anterior
          .despesas,
        c.despesas.texto
      ],
      [
        'Resultado',
        comparativo
          .atual
          .resultado,
        comparativo
          .anterior
          .resultado,
        c.resultado.texto
      ],
      [
        'Taxa de poupanca',
        comparativo
          .atual
          .taxaPoupanca,
        comparativo
          .anterior
          .taxaPoupanca,
        c.taxaPoupanca.texto
      ]
    ]);

  sheet
    .getRange(
      'B20:C22'
    )
    .setNumberFormat(
      'R$ #,##0.00'
    );

  sheet
    .getRange(
      'B23:C23'
    )
    .setNumberFormat(
      '0.0%'
    );

  [
    c.receitas,
    c.despesas,
    c.resultado,
    c.taxaPoupanca
  ].forEach(
    (
      indicador,
      index
    ) => {
      const cell =
        sheet.getRange(
          20 + index,
          4
        );

      const estilo =
        estiloIndicadorDashboardV22_(
          indicador
        );

      cell
        .setBackground(
          estilo.fundo
        )
        .setFontColor(
          estilo.fonte
        )
        .setFontWeight(
          'bold'
        );
    }
  );

  // Indicadores de ritmo e pressao.
  sheet
    .getRange(
      'J19:L19'
    )
    .setValues([
      [
        'Indicadores do mes',
        'Valor',
        'Leitura'
      ]
    ]);

  formatHeader_(
    sheet.getRange(
      'J19:L19'
    )
  );

  const leituraRitmo =
    comparativo
      .anterior
      .despesas > 0
      ? (
          comparativo
            .projecaoDespesas >
          comparativo
            .anterior
            .despesas *
            1.10
            ? 'Acima do mes anterior'
            : 'Controlado'
        )
      : 'Sem base anterior';

  sheet
    .getRange(
      'J20:L24'
    )
    .setValues([
      [
        'Ritmo diario de gastos',
        comparativo
          .ritmoDiario,
        leituraRitmo
      ],
      [
        'Projecao de despesas',
        comparativo
          .projecaoDespesas,
        leituraRitmo
      ],
      [
        'Orcamentos >= 90%',
        comparativo
          .orcamentosAtencao,
        comparativo
          .orcamentosAcima > 0
          ? 'Acima do limite'
          : (
              comparativo
                .orcamentosAtencao > 0
                ? 'Atencao'
                : 'Dentro do limite'
            )
      ],
      [
        'Maior categoria',
        comparativo
          .participacaoMaiorCategoria,
        comparativo
          .maiorCategoria
          ? comparativo
              .maiorCategoria
              .categoria
          : 'Sem dados'
      ],
      [
        'Status financeiro',
        comparativo
          .statusFinanceiro,
        comparativo
          .statusFinanceiro
      ]
    ]);

  sheet
    .getRange(
      'K20:K21'
    )
    .setNumberFormat(
      'R$ #,##0.00'
    );

  sheet
    .getRange(
      'K23'
    )
    .setNumberFormat(
      '0.0%'
    );

  aplicarEstiloStatusDashboardV22_(
    sheet.getRange(
      'L22'
    ),
    sheet
      .getRange(
        'L22'
      )
      .getDisplayValue()
  );

  aplicarEstiloStatusDashboardV22_(
    sheet.getRange(
      'K24:L24'
    ),
    comparativo
      .statusFinanceiro
  );
}

function escreverDashboardV2_(
  sheet,
  metricas,
  filtros
) {
  const mes =
    metricas.mesReferencia;

  const proxima =
    metricas.proximaFatura;

  escreverCardDashboardV2_(
    sheet,
    1,
    'Receitas',
    metricas.receitas,
    'R$ #,##0.00',
    'Receitas registradas na competencia selecionada.'
  );

  escreverCardDashboardV2_(
    sheet,
    3,
    'Despesas',
    metricas.despesas,
    'R$ #,##0.00',
    'Despesas registradas na competencia selecionada.'
  );

  escreverCardDashboardV2_(
    sheet,
    5,
    'Resultado',
    metricas.resultado,
    'R$ #,##0.00',
    'Receitas menos despesas da competencia.'
  );

  escreverCardDashboardV2_(
    sheet,
    7,
    'Taxa de poupanca',
    metricas.taxaPoupanca,
    '0.0%',
    'Resultado dividido pelas receitas. Pode ser negativo.'
  );

  escreverCardDashboardV2_(
    sheet,
    9,
    'Saldo total',
    metricas.saldoTotal,
    'R$ #,##0.00',
    'Soma dos saldos calculados das contas.'
  );

  escreverCardDashboardV2_(
    sheet,
    11,
    'Proxima fatura',
    proxima
      ? Number(
          proxima.saldo || 0
        )
      : 0,
    'R$ #,##0.00',
    proxima
      ? (
          proxima.cartao +
          ' • vence em ' +
          proxima.vencimento
        )
      : 'Nenhuma fatura futura com saldo pendente.'
  );

  // -------------------------------
  // Despesas por categoria
  // -------------------------------
  sheet
    .getRange('A10:C10')
    .setValues([
      [
        'Despesas por categoria',
        'Valor',
        '% despesas'
      ]
    ]);

  formatHeader_(
    sheet.getRange(
      'A10:C10'
    )
  );

  const categorias =
    metricas.categorias
      .slice(
        0,
        8
      );

  const categoriaRows =
    [];

  for (
    let i = 0;
    i < 8;
    i++
  ) {
    const item =
      categorias[i];

    if (item) {
      categoriaRows.push([
        item.categoria,
        item.valor,
        metricas.despesas > 0
          ? item.valor /
            metricas.despesas
          : 0
      ]);
    } else {
      categoriaRows.push([
        '',
        '',
        ''
      ]);
    }
  }

  sheet
    .getRange(
      11,
      1,
      8,
      3
    )
    .setValues(
      categoriaRows
    );

  sheet
    .getRange(
      11,
      2,
      8,
      1
    )
    .setNumberFormat(
      'R$ #,##0.00'
    );

  sheet
    .getRange(
      11,
      3,
      8,
      1
    )
    .setNumberFormat(
      '0.0%'
    );

  // -------------------------------
  // Orcamentos
  // -------------------------------
  sheet
    .getRange('E10:H10')
    .setValues([
      [
        'Orcamentos prioritarios',
        'Gasto',
        'Limite',
        'Uso'
      ]
    ]);

  formatHeader_(
    sheet.getRange(
      'E10:H10'
    )
  );

  const budgets =
    obterOrcamentosDashboardV22_(
      metricas
    )
      .filter(item =>
        Number(
          item.orcamento ||
          0
        ) > 0
      )
      .sort(
        (a, b) =>
          Number(
            b.usoPercentual ||
            0
          ) -
          Number(
            a.usoPercentual ||
            0
          )
      )
      .slice(
        0,
        6
      );

  const budgetRows = [];

  for (
    let i = 0;
    i < 6;
    i++
  ) {
    const item =
      budgets[i];

    if (item) {
      budgetRows.push([
        item.categoria,
        item.gasto,
        item.orcamento,
        Number(
          item.usoPercentual ||
          0
        ) / 100
      ]);
    } else {
      budgetRows.push([
        '',
        '',
        '',
        ''
      ]);
    }
  }

  sheet
    .getRange(
      11,
      5,
      6,
      4
    )
    .setValues(
      budgetRows
    );

  sheet
    .getRange(
      11,
      6,
      6,
      2
    )
    .setNumberFormat(
      'R$ #,##0.00'
    );

  sheet
    .getRange(
      11,
      8,
      6,
      1
    )
    .setNumberFormat(
      '0.0%'
    );


  budgets.forEach(
    (
      item,
      index
    ) => {
      aplicarEstiloStatusDashboardV22_(
        sheet.getRange(
          11 + index,
          8
        ),
        item.status
      );
    }
  );

  // -------------------------------
  // Metas
  // -------------------------------
  sheet
    .getRange('I10:L10')
    .setValues([
      [
        'Metas financeiras',
        'Alvo',
        'Acumulado',
        'Progresso'
      ]
    ]);

  formatHeader_(
    sheet.getRange(
      'I10:L10'
    )
  );

  const ss =
    getFinanceSpreadsheet_();

  const goalSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.GOAL_SUMMARY
    );

  let goalRows = [];

  if (
    goalSheet &&
    goalSheet.getLastRow() >= 11
  ) {
    goalRows =
      goalSheet
        .getRange(
          11,
          1,
          Math.min(
            5,
            goalSheet.getLastRow() -
              10
          ),
          5
        )
        .getValues()
        .filter(row =>
          String(
            row[0] || ''
          ).trim()
        )
        .map(row => [
          row[0],
          Number(
            row[1] || 0
          ),
          Number(
            row[2] || 0
          ),
          Number(
            row[4] || 0
          )
        ]);
  }

  while (
    goalRows.length <
    5
  ) {
    goalRows.push([
      '',
      '',
      '',
      ''
    ]);
  }

  sheet
    .getRange(
      11,
      9,
      5,
      4
    )
    .setValues(
      goalRows.slice(
        0,
        5
      )
    );

  sheet
    .getRange(
      11,
      10,
      5,
      2
    )
    .setNumberFormat(
      'R$ #,##0.00'
    );

  sheet
    .getRange(
      11,
      12,
      5,
      1
    )
    .setNumberFormat(
      '0.0%'
    );

  // -------------------------------
  // Forecast
  // -------------------------------
  sheet
    .getRange('E19:I19')
    .setValues([
      [
        'Forecast',
        'Despesa estimada',
        'Resultado',
        'Faturas',
        'Saldo apos compromissos'
      ]
    ]);

  formatHeader_(
    sheet.getRange(
      'E19:I19'
    )
  );

  const forecastSheet =
    ss.getSheetByName(
      FINANCE_AI.SHEETS.FORECASTS
    );

  let forecastRows = [];

  if (
    forecastSheet &&
    forecastSheet.getLastRow() >= 13
  ) {
    forecastRows =
      forecastSheet
        .getRange(
          13,
          1,
          Math.min(
            3,
            forecastSheet.getLastRow() -
              12
          ),
          9
        )
        .getValues()
        .filter(row =>
          row[0] instanceof Date ||
          String(
            row[0] || ''
          ).trim()
        )
        .map(row => [
          row[0],
          Number(
            row[5] || 0
          ),
          Number(
            row[6] || 0
          ),
          Number(
            row[7] || 0
          ),
          Number(
            row[8] || 0
          )
        ]);
  }

  while (
    forecastRows.length <
    3
  ) {
    forecastRows.push([
      '',
      '',
      '',
      '',
      ''
    ]);
  }

  sheet
    .getRange(
      20,
      5,
      3,
      5
    )
    .setValues(
      forecastRows.slice(
        0,
        3
      )
    );

  sheet
    .getRange(
      20,
      5,
      3,
      1
    )
    .setNumberFormat(
      'mmmm/yyyy'
    );

  sheet
    .getRange(
      20,
      6,
      3,
      4
    )
    .setNumberFormat(
      'R$ #,##0.00'
    );

  // -------------------------------
  // Helper 6 meses
  // -------------------------------
  const historico =
    historicoMensalDashboardV2_(
      mes,
      6,
      filtros
    );

  sheet
    .getRange(
      'N1:Q1'
    )
    .setValues([
      [
        'Competencia',
        'Receitas',
        'Despesas',
        'Resultado'
      ]
    ]);

  const historicoRows =
    historico.map(item => [
      item.competencia,
      item.receitas,
      item.despesas,
      item.resultado
    ]);

  sheet
    .getRange(
      2,
      14,
      historicoRows.length,
      4
    )
    .setValues(
      historicoRows
    );

  sheet
    .getRange(
      2,
      14,
      historicoRows.length,
      1
    )
    .setNumberFormat(
      'mmm/yy'
    );

  sheet
    .getRange(
      2,
      15,
      historicoRows.length,
      3
    )
    .setNumberFormat(
      'R$ #,##0.00'
    );

  const comparativo =
    comparativoDashboardV22_(
      mes,
      filtros
    );

  escreverComparativosDashboardV22_(
    sheet,
    comparativo
  );

  escreverDetalhamentoDashboardV23_(
    sheet,
    metricas
  );
}

function criarGraficosDashboardV2_(
  sheet,
  tentativa
) {
  sheet
    .getCharts()
    .forEach(chart =>
      sheet.removeChart(
        chart
      )
    );

  const categoriaChart =
    sheet
      .newChart()
      .setChartType(
        Charts.ChartType.PIE
      )
      .addRange(
        sheet.getRange(
          'A10:B18'
        )
      )
      .setPosition(
        47,
        1,
        0,
        0
      )
      .setOption(
        'title',
        'Despesas por categoria'
      )
      .setOption(
        'pieHole',
        0.45
      )
      .setOption(
        'legend',
        {
          position:
            'right',
          textStyle:
            {
              color:
                '#475569',
              fontSize:
                10
            }
        }
      )
      .setOption(
        'backgroundColor',
        '#FFFFFF'
      )
      .setOption(
        'titleTextStyle',
        {
          color:
            '#0F172A',
          fontSize:
            14,
          bold:
            true
        }
      )
      .build();

  sheet.insertChart(
    categoriaChart
  );

  const historicoChart =
    sheet
      .newChart()
      .setChartType(
        Charts.ChartType.LINE
      )
      .addRange(
        sheet.getRange(
          'N1:Q7'
        )
      )
      .setPosition(
        47,
        7,
        0,
        0
      )
      .setOption(
        'title',
        'Receitas x Despesas x Resultado - 6 meses'
      )
      .setOption(
        'legend',
        {
          position:
            'bottom',
          textStyle:
            {
              color:
                '#475569',
              fontSize:
                10
            }
        }
      )
      .setOption(
        'curveType',
        'function'
      )
      .setOption(
        'backgroundColor',
        '#FFFFFF'
      )
      .setOption(
        'titleTextStyle',
        {
          color:
            '#0F172A',
          fontSize:
            14,
          bold:
            true
        }
      )
      .build();

  sheet.insertChart(
    historicoChart
  );

  const budgetChart =
    sheet
      .newChart()
      .setChartType(
        Charts.ChartType.COLUMN
      )
      .addRange(
        sheet.getRange(
          'E10:G16'
        )
      )
      .setPosition(
        64,
        1,
        0,
        0
      )
      .setOption(
        'title',
        'Gasto x Orcamento'
      )
      .setOption(
        'legend',
        {
          position:
            'bottom',
          textStyle:
            {
              color:
                '#475569',
              fontSize:
                10
            }
        }
      )
      .setOption(
        'backgroundColor',
        '#FFFFFF'
      )
      .setOption(
        'titleTextStyle',
        {
          color:
            '#0F172A',
          fontSize:
            14,
          bold:
            true
        }
      )
      .build();

  sheet.insertChart(
    budgetChart
  );

  const comparisonChart =
    sheet
      .newChart()
      .setChartType(
        Charts.ChartType.COLUMN
      )
      .addRange(
        sheet.getRange(
          'A19:C22'
        )
      )
      .setPosition(
        64,
        7,
        0,
        0
      )
      .setOption(
        'title',
        'Mes selecionado x mes anterior'
      )
      .setOption(
        'legend',
        {
          position:
            'bottom',
          textStyle:
            {
              color:
                '#475569',
              fontSize:
                10
            }
        }
      )
      .setOption(
        'backgroundColor',
        '#FFFFFF'
      )
      .setOption(
        'titleTextStyle',
        {
          color:
            '#0F172A',
          fontSize:
            14,
          bold:
            true
        }
      )
      .build();

  sheet.insertChart(
    comparisonChart
  );

  SpreadsheetApp.flush();

  let quantidade =
    sheet
      .getCharts()
      .length;

  if (
    quantidade !== 4 &&
    !tentativa
  ) {
    // Em execucoes de regressao com varios refreshes consecutivos,
    // o Apps Script pode refletir a colecao de EmbeddedCharts com atraso.
    // Um retry unico evita falso negativo sem mascarar falha persistente.
    Utilities.sleep(
      350
    );

    SpreadsheetApp.flush();

    return criarGraficosDashboardV2_(
      sheet,
      true
    );
  }

  return quantidade;
}


function quantidadeGraficosDashboardV2_(
  sheet
) {
  SpreadsheetApp.flush();

  let quantidade =
    sheet
      .getCharts()
      .length;

  if (
    quantidade !== 4
  ) {
    Utilities.sleep(
      250
    );

    SpreadsheetApp.flush();

    quantidade =
      sheet
        .getCharts()
        .length;
  }

  return quantidade;
}


// ===================================================================
// FINANCE AI LITE v1.2 - FASE 2.4
// Acabamento visual e UX do Dashboard
// Sem alteracao da logica financeira.
// ===================================================================

function temaDashboardV24_() {
  return {
    ink:
      '#0F172A',
    text:
      '#334155',
    muted:
      '#64748B',
    line:
      '#CBD5E1',
    surface:
      '#FFFFFF',
    surfaceSoft:
      '#F8FAFC',
    surfaceAlt:
      '#F1F5F9',
    blueSoft:
      '#DBEAFE',
    blueText:
      '#1D4ED8',
    greenSoft:
      '#DCFCE7',
    greenSurface:
      '#F0FDF4',
    greenText:
      '#166534',
    redSoft:
      '#FEE2E2',
    redSurface:
      '#FEF2F2',
    redText:
      '#991B1B',
    amberSoft:
      '#FEF3C7',
    amberSurface:
      '#FFFBEB',
    amberText:
      '#92400E',
    violetSoft:
      '#EDE9FE',
    violetText:
      '#6D28D9'
  };
}

function estiloKpiDashboardV24_(
  tipo,
  valor
) {
  const t =
    temaDashboardV24_();

  const normalized =
    normalizarTexto_(
      tipo
    );

  if (
    normalized ===
      'receitas'
  ) {
    return {
      header:
        t.greenSoft,
      surface:
        t.greenSurface,
      text:
        t.greenText
    };
  }

  if (
    normalized ===
      'despesas'
  ) {
    return {
      header:
        t.redSoft,
      surface:
        t.redSurface,
      text:
        t.redText
    };
  }

  if (
    normalized ===
      'resultado'
  ) {
    if (
      Number(
        valor || 0
      ) < 0
    ) {
      return {
        header:
          t.redSoft,
        surface:
          t.redSurface,
        text:
          t.redText
      };
    }

    return {
      header:
        t.greenSoft,
      surface:
        t.greenSurface,
      text:
        t.greenText
    };
  }

  if (
    normalized ===
      'taxa de poupanca'
  ) {
    const taxa =
      Number(
        valor || 0
      );

    if (
      taxa < 0
    ) {
      return {
        header:
          t.redSoft,
        surface:
          t.redSurface,
        text:
          t.redText
      };
    }

    if (
      taxa < 0.1
    ) {
      return {
        header:
          t.amberSoft,
        surface:
          t.amberSurface,
        text:
          t.amberText
      };
    }

    return {
      header:
        t.greenSoft,
      surface:
        t.greenSurface,
      text:
        t.greenText
    };
  }

  if (
    normalized ===
      'saldo total'
  ) {
    return {
      header:
        t.blueSoft,
      surface:
        '#EFF6FF',
      text:
        t.blueText
    };
  }

  if (
    normalized ===
      'proxima fatura'
  ) {
    return {
      header:
        t.amberSoft,
      surface:
        t.amberSurface,
      text:
        t.amberText
    };
  }

  return {
    header:
      t.surfaceAlt,
    surface:
      t.surface,
    text:
      t.ink
  };
}

function aplicarEstiloKpiDashboardV24_(
  sheet,
  colInicio,
  titulo,
  valor
) {
  const tema =
    temaDashboardV24_();

  const estilo =
    estiloKpiDashboardV24_(
      titulo,
      valor
    );

  const labelRange =
    sheet.getRange(
      5,
      colInicio,
      1,
      2
    );

  const valueRange =
    sheet.getRange(
      6,
      colInicio,
      2,
      2
    );

  labelRange
    .setBackground(
      estilo.header
    )
    .setFontColor(
      estilo.text
    )
    .setFontWeight(
      'bold'
    )
    .setFontSize(
      10
    )
    .setHorizontalAlignment(
      'left'
    )
    .setVerticalAlignment(
      'middle'
    );

  valueRange
    .setBackground(
      estilo.surface
    )
    .setFontColor(
      estilo.text
    )
    .setFontWeight(
      'bold'
    )
    .setFontSize(
      16
    )
    .setHorizontalAlignment(
      'left'
    )
    .setVerticalAlignment(
      'middle'
    );

  labelRange
    .setBorder(
      true,
      true,
      false,
      true,
      false,
      false,
      tema.line,
      SpreadsheetApp
        .BorderStyle
        .SOLID
    );

  valueRange
    .setBorder(
      false,
      true,
      true,
      true,
      false,
      false,
      tema.line,
      SpreadsheetApp
        .BorderStyle
        .SOLID
    );
}

function aplicarZebraDashboardV24_(
  sheet,
  startRow,
  numRows,
  startCol,
  numCols
) {
  const tema =
    temaDashboardV24_();

  for (
    let i = 0;
    i < numRows;
    i++
  ) {
    sheet
      .getRange(
        startRow + i,
        startCol,
        1,
        numCols
      )
      .setBackground(
        i % 2 === 0
          ? tema.surface
          : tema.surfaceSoft
      );
  }
}

function estilizarTabelaDashboardV24_(
  sheet,
  rangeA1
) {
  const tema =
    temaDashboardV24_();

  sheet
    .getRange(
      rangeA1
    )
    .setFontColor(
      tema.text
    )
    .setVerticalAlignment(
      'middle'
    )
    .setWrap(
      false
    )
    .setBorder(
      true,
      true,
      true,
      true,
      true,
      true,
      '#E2E8F0',
      SpreadsheetApp
        .BorderStyle
        .SOLID
    );
}

function estilizarFiltrosDashboardV24_(
  sheet
) {
  const tema =
    temaDashboardV24_();

  [
    'A3',
    'C3',
    'E3',
    'G3'
  ].forEach(a1 => {
    sheet
      .getRange(
        a1
      )
      .setFontColor(
        tema.muted
      )
      .setFontSize(
        9
      )
      .setFontWeight(
        'bold'
      )
      .setVerticalAlignment(
        'middle'
      );
  });

  [
    'B3',
    'D3',
    'F3',
    'H3'
  ].forEach(a1 => {
    sheet
      .getRange(
        a1
      )
      .setBackground(
        '#FFFDF5'
      )
      .setFontColor(
        tema.ink
      )
      .setFontSize(
        10
      )
      .setFontWeight(
        'bold'
      )
      .setHorizontalAlignment(
        'left'
      )
      .setVerticalAlignment(
        'middle'
      )
      .setBorder(
        true,
        true,
        true,
        true,
        false,
        false,
        '#F59E0B',
        SpreadsheetApp
          .BorderStyle
          .SOLID
      );
  });

  sheet
    .getRange(
      'B3'
    )
    .setNote(
      'Competencia usada nos KPIs, comparativos, graficos e detalhamento.'
    );

  sheet
    .getRange(
      'D3'
    )
    .setNote(
      'Filtra o Dashboard por conta. Use "Todos" para remover o filtro.'
    );

  sheet
    .getRange(
      'F3'
    )
    .setNote(
      'Filtra o Dashboard por cartao. Use "Todos" para remover o filtro.'
    );

  sheet
    .getRange(
      'H3'
    )
    .setNote(
      'Filtra o Dashboard por categoria. Use "Todas" para remover o filtro.'
    );
}

function estilizarNavegacaoDashboardV24_(
  sheet
) {
  const tema =
    temaDashboardV24_();

  [
    'A4:B4',
    'C4:D4',
    'E4:F4',
    'G4:H4',
    'I4:J4',
    'K4:L4'
  ].forEach(rangeA1 => {
    sheet
      .getRange(
        rangeA1
      )
      .setBackground(
        tema.surfaceSoft
      )
      .setFontColor(
        tema.blueText
      )
      .setFontSize(
        9
      )
      .setFontWeight(
        'bold'
      )
      .setHorizontalAlignment(
        'center'
      )
      .setVerticalAlignment(
        'middle'
      )
      .setBorder(
        true,
        true,
        true,
        true,
        false,
        false,
        '#E2E8F0',
        SpreadsheetApp
          .BorderStyle
          .SOLID
      );
  });
}

function criarFaixaStatusDashboardV24_(
  sheet,
  filtros
) {
  const tema =
    temaDashboardV24_();

  const status =
    String(
      sheet
        .getRange(
          'K24'
        )
        .getDisplayValue() ||
      sheet
        .getRange(
          'L24'
        )
        .getDisplayValue() ||
      'Estavel'
    );

  const range =
    sheet.getRange(
      'A9:L9'
    );

  range
    .breakApart()
    .merge();

  range
    .setValue(
      'Status do mes: ' +
      status +
      '  •  ' +
      resumoFiltrosDashboardV23_(
        filtros
      ) +
      '  •  Atualizado em ' +
      Utilities.formatDate(
        new Date(),
        FINANCE_AI.TIMEZONE,
        'dd/MM/yyyy HH:mm'
      )
    )
    .setFontWeight(
      'bold'
    )
    .setFontSize(
      10
    )
    .setHorizontalAlignment(
      'left'
    )
    .setVerticalAlignment(
      'middle'
    )
    .setBorder(
      true,
      true,
      true,
      true,
      false,
      false,
      tema.line,
      SpreadsheetApp
        .BorderStyle
        .SOLID
    );

  aplicarEstiloStatusDashboardV22_(
    range,
    status
  );
}


// ===================================================================
// FINANCE AI LITE v1.2 - FASE 3.3
// Insights proativos e priorizacao pratica
// ===================================================================

function urgenciaInsightV33_(
  insight
) {
  if (!insight) {
    return 'Acompanhar';
  }

  const prioridade =
    normalizarPrioridadeInsightV31_(
      insight.prioridade
    );

  const tipo =
    String(
      insight.tipo || ''
    );

  const score =
    Number(
      insight.score || 0
    );

  if (
    prioridade ===
      'Alta' &&
    (
      score >= 340 ||
      [
        'Resultado',
        'Orcamento',
        'Anomalia',
        'Ritmo',
        'Cartao'
      ].includes(
        tipo
      )
    )
  ) {
    return 'Agora';
  }

  if (
    prioridade ===
      'Alta' ||
    prioridade ===
      'Media'
  ) {
    return 'Esta semana';
  }

  return 'Acompanhar';
}

function impactoInsightV33_(
  insight
) {
  const prioridade =
    normalizarPrioridadeInsightV31_(
      insight &&
      insight.prioridade
    );

  if (
    prioridade ===
      'Alta'
  ) {
    return 'Alto';
  }

  if (
    prioridade ===
      'Media'
  ) {
    return 'Medio';
  }

  return 'Informativo';
}

function comandoInsightV33_(
  insight
) {
  const tipo =
    String(
      insight &&
      insight.tipo ||
      ''
    );

  if (
    tipo ===
      'Positivo'
  ) {
    return 'O que esta indo bem nas minhas financas?';
  }

  if (
    [
      'Anomalia',
      'Ritmo',
      'Categoria',
      'Concentracao'
    ].includes(
      tipo
    )
  ) {
    return 'Onde estou gastando mais que o normal?';
  }

  if (
    [
      'Orcamento',
      'Resultado',
      'Poupanca',
      'Cartao'
    ].includes(
      tipo
    )
  ) {
    return 'Onde posso economizar?';
  }

  return 'Qual e meu maior alerta financeiro agora?';
}

function acaoCurtaInsightV33_(
  insight
) {
  const texto =
    String(
      insight &&
      insight.recomendacao ||
      ''
    ).trim();

  if (!texto) {
    return 'Acompanhe este ponto antes de assumir novos compromissos.';
  }

  if (
    texto.length <=
      180
  ) {
    return texto;
  }

  return (
    texto.slice(
      0,
      177
    ).trim() +
    '...'
  );
}

function enriquecerInsightProativoV33_(
  insight,
  posicao
) {
  return {
    posicao:
      Number(
        posicao || 0
      ),
    id:
      insight.id,
    prioridade:
      insight.prioridade,
    score:
      Number(
        insight.score || 0
      ),
    urgencia:
      urgenciaInsightV33_(
        insight
      ),
    impacto:
      impactoInsightV33_(
        insight
      ),
    tipo:
      insight.tipo,
    titulo:
      insight.titulo,
    resumo:
      insight.insight,
    evidencia:
      insight.evidencia,
    acao:
      acaoCurtaInsightV33_(
        insight
      ),
    fonte:
      insight.fonte,
    referencia:
      insight.referencia,
    comando:
      comandoInsightV33_(
        insight
      )
  };
}

function priorizarInsightsProativosV33_(
  insights,
  limite
) {
  const max =
    Math.max(
      1,
      Math.min(
        5,
        Number(
          limite || 3
        )
      )
    );

  const source =
    (
      Array.isArray(
        insights
      )
        ? insights
        : []
    )
      .slice()
      .sort(
        (
          a,
          b
        ) =>
          Number(
            b.score || 0
          ) -
          Number(
            a.score || 0
          )
      );

  const negativos =
    source.filter(
      item =>
        item.tipo !==
          'Positivo' &&
        item.tipo !==
          'Geral'
    );

  const base =
    negativos.length
      ? negativos
      : source;

  const selecionados = [];
  const porTipo = {};

  base.forEach(item => {
    if (
      selecionados.length >=
        max
    ) {
      return;
    }

    const tipo =
      String(
        item.tipo ||
        'Geral'
      );

    const quantidadeTipo =
      Number(
        porTipo[
          tipo
        ] || 0
      );

    // Evita que o Top 3 seja dominado por um unico tipo de alerta.
    if (
      quantidadeTipo >= 2
    ) {
      return;
    }

    selecionados.push(
      item
    );

    porTipo[
      tipo
    ] =
      quantidadeTipo +
      1;
  });

  // Completa o limite se a regra de diversidade deixou vagas.
  if (
    selecionados.length <
    max
  ) {
    base.forEach(item => {
      if (
        selecionados.length >=
          max
      ) {
        return;
      }

      if (
        !selecionados.some(
          selected =>
            selected.id ===
            item.id
        )
      ) {
        selecionados.push(
          item
        );
      }
    });
  }

  return selecionados.map(
    (
      item,
      index
    ) =>
      enriquecerInsightProativoV33_(
        item,
        index + 1
      )
  );
}

function obterInsightsProativosV33_() {
  const contexto =
    montarContextoInsightsV31_();

  const insights =
    gerarInsightsDeterministicosV31_(
      contexto
    );

  const top3 =
    priorizarInsightsProativosV33_(
      insights,
      3
    );

  return {
    ok: true,
    geradoEm:
      new Date(),
    competencia:
      contexto.mesReferencia,
    totalInsights:
      insights.length,
    totalPrioridades:
      top3.length,
    statusFinanceiro:
      String(
        contexto
          .comparativo
          .statusFinanceiro ||
        ''
      ),
    top3:
      top3
  };
}

function obterInsightsProativosWebV33() {
  const result =
    obterInsightsProativosV33_();

  return {
    ok: true,
    geradoEm:
      Utilities.formatDate(
        result.geradoEm,
        FINANCE_AI.TIMEZONE,
        'dd/MM/yyyy HH:mm'
      ),
    competencia:
      result.competencia instanceof
        Date
        ? Utilities.formatDate(
            result.competencia,
            FINANCE_AI.TIMEZONE,
            'MMMM/yyyy'
          )
        : '',
    totalInsights:
      result.totalInsights,
    statusFinanceiro:
      result.statusFinanceiro,
    top3:
      result.top3
  };
}

function corUrgenciaInsightV33_(
  urgencia
) {
  const normalized =
    normalizarTexto_(
      urgencia
    );

  if (
    normalized ===
      'agora'
  ) {
    return {
      fundo:
        '#FEE2E2',
      fonte:
        '#991B1B'
    };
  }

  if (
    normalized ===
      'esta semana'
  ) {
    return {
      fundo:
        '#FEF3C7',
      fonte:
        '#92400E'
    };
  }

  return {
    fundo:
      '#DBEAFE',
    fonte:
      '#1D4ED8'
  };
}

function escreverInsightsProativosDashboardV33_(
  sheet
) {
  const result =
    obterInsightsProativosV33_();

  sheet
    .getRange(
      'A40:L45'
    )
    .breakApart()
    .clearContent()
    .clearFormat();

  sheet
    .getRange(
      'A40:L40'
    )
    .merge()
    .setValue(
      'Top 3 prioridades financeiras'
    )
    .setBackground(
      '#0F172A'
    )
    .setFontColor(
      '#FFFFFF'
    )
    .setFontWeight(
      'bold'
    )
    .setFontSize(
      11
    )
    .setHorizontalAlignment(
      'left'
    )
    .setVerticalAlignment(
      'middle'
    );

  const groups = [
    {
      start:
        1,
      end:
        4
    },
    {
      start:
        5,
      end:
        8
    },
    {
      start:
        9,
      end:
        12
    }
  ];

  groups.forEach(
    (
      group,
      index
    ) => {
      const item =
        result.top3[
          index
        ];

      const urgencyRange =
        sheet.getRange(
          41,
          group.start,
          1,
          group.end -
            group.start +
            1
        );

      const titleRange =
        sheet.getRange(
          42,
          group.start,
          1,
          group.end -
            group.start +
            1
        );

      const evidenceRange =
        sheet.getRange(
          43,
          group.start,
          1,
          group.end -
            group.start +
            1
        );

      const actionRange =
        sheet.getRange(
          44,
          group.start,
          2,
          group.end -
            group.start +
            1
        );

      urgencyRange.merge();
      titleRange.merge();
      evidenceRange.merge();
      actionRange.merge();

      if (!item) {
        urgencyRange
          .setValue(
            'Sem prioridade adicional'
          )
          .setBackground(
            '#F1F5F9'
          )
          .setFontColor(
            '#64748B'
          );

        titleRange
          .setValue(
            'Nenhum insight adicional'
          )
          .setBackground(
            '#FFFFFF'
          );

        evidenceRange
          .setValue(
            'Os criterios atuais nao geraram outro ponto prioritario.'
          );

        actionRange
          .setValue(
            'Continue registrando as movimentacoes e acompanhe os proximos ciclos.'
          );

        return;
      }

      const cor =
        corUrgenciaInsightV33_(
          item.urgencia
        );

      urgencyRange
        .setValue(
          '#' +
          item.posicao +
          ' • ' +
          item.urgencia +
          ' • ' +
          item.impacto
        )
        .setBackground(
          cor.fundo
        )
        .setFontColor(
          cor.fonte
        )
        .setFontWeight(
          'bold'
        )
        .setHorizontalAlignment(
          'left'
        );

      titleRange
        .setValue(
          item.titulo
        )
        .setBackground(
          '#FFFFFF'
        )
        .setFontColor(
          '#0F172A'
        )
        .setFontWeight(
          'bold'
        )
        .setFontSize(
          10
        );

      evidenceRange
        .setValue(
          item.evidencia
        )
        .setBackground(
          '#F8FAFC'
        )
        .setFontColor(
          '#475569'
        )
        .setFontSize(
          9
        );

      actionRange
        .setValue(
          'Acao: ' +
          item.acao
        )
        .setBackground(
          '#FFFFFF'
        )
        .setFontColor(
          '#334155'
        )
        .setFontSize(
          9
        )
        .setFontStyle(
          'italic'
        );

      [
        urgencyRange,
        titleRange,
        evidenceRange,
        actionRange
      ].forEach(range => {
        range
          .setWrap(
            true
          )
          .setVerticalAlignment(
            'middle'
          )
          .setBorder(
            true,
            true,
            true,
            true,
            false,
            false,
            '#CBD5E1',
            SpreadsheetApp
              .BorderStyle
              .SOLID
          );
      });
    }
  );

  sheet.setRowHeight(
    40,
    28
  );

  sheet.setRowHeight(
    41,
    25
  );

  sheet.setRowHeight(
    42,
    36
  );

  sheet.setRowHeight(
    43,
    42
  );

  sheet.setRowHeight(
    44,
    28
  );

  sheet.setRowHeight(
    45,
    28
  );

  return result;
}


function criarFaixaGraficosDashboardV24_(
  sheet
) {
  const tema =
    temaDashboardV24_();

  const range =
    sheet.getRange(
      'A46:L46'
    );

  range
    .breakApart()
    .merge()
    .setValue(
      'Graficos e tendencias'
    )
    .setBackground(
      tema.surfaceAlt
    )
    .setFontColor(
      tema.ink
    )
    .setFontWeight(
      'bold'
    )
    .setFontSize(
      11
    )
    .setHorizontalAlignment(
      'left'
    )
    .setVerticalAlignment(
      'middle'
    );
}

function aplicarHierarquiaDashboardV24_(
  sheet
) {
  const tema =
    temaDashboardV24_();

  sheet
    .getRange(
      'A1:L90'
    )
    .setFontFamily(
      'Roboto'
    )
    .setFontColor(
      tema.text
    )
    .setVerticalAlignment(
      'middle'
    );

  sheet
    .getRange(
      'A1:L1'
    )
    .setFontColor(
      '#FFFFFF'
    )
    .setFontSize(
      18
    )
    .setFontWeight(
      'bold'
    );

  sheet
    .getRange(
      'A2:L2'
    )
    .setFontSize(
      10
    );

  const rowHeights = {
    1: 38,
    2: 25,
    3: 34,
    4: 28,
    5: 24,
    6: 29,
    7: 29,
    8: 23,
    9: 28,
    10: 28,
    19: 28,
    25: 30,
    26: 28,
    46: 28
  };

  Object.keys(
    rowHeights
  ).forEach(key => {
    sheet.setRowHeight(
      Number(
        key
      ),
      rowHeights[key]
    );
  });

  for (
    let row = 11;
    row <= 18;
    row++
  ) {
    sheet.setRowHeight(
      row,
      24
    );
  }

  for (
    let row = 20;
    row <= 24;
    row++
  ) {
    sheet.setRowHeight(
      row,
      24
    );
  }

  for (
    let row = 27;
    row <= 38;
    row++
  ) {
    sheet.setRowHeight(
      row,
      24
    );
  }

  const widths = [
    145,
    105,
    150,
    110,
    155,
    110,
    150,
    110,
    155,
    110,
    155,
    115
  ];

  widths.forEach(
    (
      width,
      index
    ) => {
      sheet.setColumnWidth(
        index + 1,
        width
      );
    }
  );

  sheet
    .getRange(
      'A10:L24'
    )
    .setFontSize(
      9
    );

  sheet
    .getRange(
      'A26:L38'
    )
    .setFontSize(
      9
    );

  sheet
    .getRange(
      'A25:L25'
    )
    .setFontSize(
      10
    )
    .setHorizontalAlignment(
      'left'
    );
}

function aplicarTabelasDashboardV24_(
  sheet
) {
  aplicarZebraDashboardV24_(
    sheet,
    11,
    8,
    1,
    3
  );

  aplicarZebraDashboardV24_(
    sheet,
    11,
    6,
    5,
    3
  );

  aplicarZebraDashboardV24_(
    sheet,
    11,
    5,
    9,
    4
  );

  aplicarZebraDashboardV24_(
    sheet,
    20,
    4,
    1,
    3
  );

  aplicarZebraDashboardV24_(
    sheet,
    20,
    3,
    5,
    5
  );

  aplicarZebraDashboardV24_(
    sheet,
    20,
    4,
    10,
    2
  );

  // Drill-down: preserva a coluna Tipo, que ja possui cores por Receita/Despesa.
  aplicarZebraDashboardV24_(
    sheet,
    27,
    12,
    1,
    1
  );

  aplicarZebraDashboardV24_(
    sheet,
    27,
    12,
    3,
    10
  );

  [
    'A10:C18',
    'E10:H16',
    'I10:L15',
    'A19:D23',
    'E19:I22',
    'J19:L24',
    'A26:L38'
  ].forEach(rangeA1 => {
    estilizarTabelaDashboardV24_(
      sheet,
      rangeA1
    );
  });

  sheet
    .getRange(
      'B11:B18'
    )
    .setHorizontalAlignment(
      'right'
    );

  sheet
    .getRange(
      'C11:C18'
    )
    .setHorizontalAlignment(
      'right'
    );

  sheet
    .getRange(
      'F11:H16'
    )
    .setHorizontalAlignment(
      'right'
    );

  sheet
    .getRange(
      'J11:L15'
    )
    .setHorizontalAlignment(
      'right'
    );

  sheet
    .getRange(
      'B20:C23'
    )
    .setHorizontalAlignment(
      'right'
    );

  sheet
    .getRange(
      'F20:I22'
    )
    .setHorizontalAlignment(
      'right'
    );

  sheet
    .getRange(
      'H27:H38'
    )
    .setHorizontalAlignment(
      'right'
    );

  sheet
    .getRange(
      'J27:J38'
    )
    .setHorizontalAlignment(
      'center'
    );

  sheet
    .getRange(
      'C27:G38'
    )
    .setWrap(
      true
    );

  sheet
    .getRange(
      'K27:K38'
    )
    .setWrap(
      true
    );
}

function reaplicarDestaquesSemanticosDashboardV24_(
  sheet,
  metricas
) {
  const proxima =
    metricas.proximaFatura;

  const cards = [
    {
      col:
        1,
      titulo:
        'Receitas',
      valor:
        metricas.receitas
    },
    {
      col:
        3,
      titulo:
        'Despesas',
      valor:
        metricas.despesas
    },
    {
      col:
        5,
      titulo:
        'Resultado',
      valor:
        metricas.resultado
    },
    {
      col:
        7,
      titulo:
        'Taxa de poupanca',
      valor:
        metricas.taxaPoupanca
    },
    {
      col:
        9,
      titulo:
        'Saldo total',
      valor:
        metricas.saldoTotal
    },
    {
      col:
        11,
      titulo:
        'Proxima fatura',
      valor:
        proxima
          ? Number(
              proxima.saldo || 0
            )
          : 0
    }
  ];

  cards.forEach(item => {
    aplicarEstiloKpiDashboardV24_(
      sheet,
      item.col,
      item.titulo,
      item.valor
    );
  });

  // Reaplica status de orcamento apos o zebra.
  const budgets =
    obterOrcamentosDashboardV22_(
      metricas
    )
      .filter(item =>
        Number(
          item.orcamento || 0
        ) > 0
      )
      .sort(
        (a, b) =>
          Number(
            b.usoPercentual || 0
          ) -
          Number(
            a.usoPercentual || 0
          )
      )
      .slice(
        0,
        6
      );

  budgets.forEach(
    (
      item,
      index
    ) => {
      aplicarEstiloStatusDashboardV22_(
        sheet.getRange(
          11 + index,
          8
        ),
        item.status
      );
    }
  );

  // Reaplica as cores de tendencia do comparativo.
  const comparativo =
    comparativoDashboardV22_(
      metricas.mesReferencia,
      metricas.filtros
    );

  [
    comparativo
      .comparacoes
      .receitas,
    comparativo
      .comparacoes
      .despesas,
    comparativo
      .comparacoes
      .resultado,
    comparativo
      .comparacoes
      .taxaPoupanca
  ].forEach(
    (
      indicador,
      index
    ) => {
      const estilo =
        estiloIndicadorDashboardV22_(
          indicador
        );

      sheet
        .getRange(
          20 + index,
          4
        )
        .setBackground(
          estilo.fundo
        )
        .setFontColor(
          estilo.fonte
        )
        .setFontWeight(
          'bold'
        );
    }
  );

  const statusFinanceiro =
    comparativo.statusFinanceiro;

  aplicarEstiloStatusDashboardV22_(
    sheet.getRange(
      'K24:L24'
    ),
    statusFinanceiro
  );

  // Reaplica cores de Tipo no drill-down.
  for (
    let row = 27;
    row <= 38;
    row++
  ) {
    const tipo =
      normalizarTexto_(
        sheet
          .getRange(
            row,
            2
          )
          .getDisplayValue()
      );

    if (
      tipo ===
        'receita'
    ) {
      sheet
        .getRange(
          row,
          2
        )
        .setBackground(
          '#DCFCE7'
        )
        .setFontColor(
          '#166534'
        )
        .setFontWeight(
          'bold'
        );
    } else if (
      tipo ===
        'despesa'
    ) {
      sheet
        .getRange(
          row,
          2
        )
        .setBackground(
          '#FEE2E2'
        )
        .setFontColor(
          '#991B1B'
        )
        .setFontWeight(
          'bold'
        );
    }
  }
}

function aplicarAcabamentoVisualDashboardV24_(
  sheet,
  metricas,
  filtros
) {
  aplicarHierarquiaDashboardV24_(
    sheet
  );

  estilizarFiltrosDashboardV24_(
    sheet
  );

  estilizarNavegacaoDashboardV24_(
    sheet
  );

  aplicarTabelasDashboardV24_(
    sheet
  );

  reaplicarDestaquesSemanticosDashboardV24_(
    sheet,
    metricas
  );

  criarFaixaStatusDashboardV24_(
    sheet,
    filtros
  );

  criarFaixaGraficosDashboardV24_(
    sheet
  );

  sheet
    .getRange(
      'K3:L3'
    )
    .setValue(
      'v1.2 • Fase 2.4'
    );

  sheet
    .getRange(
      'I3:J3'
    )
    .setValue(
      'Filtros: selecione e atualize o Dashboard.'
    )
    .setFontColor(
      '#64748B'
    )
    .setFontStyle(
      'italic'
    )
    .setFontSize(
      9
    );

  return true;
}


